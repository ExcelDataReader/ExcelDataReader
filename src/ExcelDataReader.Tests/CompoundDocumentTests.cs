using System.Text;
using ExcelDataReader.Core.CompoundFormat;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Tests;

public class CompoundDocumentTests
{
    [TestCase(1, 0)]
    [TestCase(2, 0)]
    [TestCase(31, 0)]
    [TestCase(32, 7)]
    [TestCase(33, 32)]
    [TestCase(64, 7)]
    public void SectorChainRejectsCycles(int length, int cycleStart)
    {
        var sectorTable = Enumerable.Range(1, length).Select(i => (uint)i).ToList();
        sectorTable[length - 1] = (uint)cycleStart;
        Assert.Throws<CompoundDocumentException>(() =>
            CompoundDocument.GetSectorChain(0, sectorTable));
    }

    [Test]
    public void SectorChainPreservesOrderAndEndMarkerBehavior()
    {
        const uint end = (uint)FATMARKERS.FAT_EndOfChain;
        const uint free = (uint)FATMARKERS.FAT_FreeSpace;
        List<uint> sectorTable = [3, end, 0, end, free];

        Assert.That(CompoundDocument.GetSectorChain(2, sectorTable), Is.EqualTo(new uint[] { 2, 0, 3 }));
        Assert.That(CompoundDocument.GetSectorChain(end, sectorTable), Is.Empty);
        Assert.That(CompoundDocument.GetSectorChain(free, sectorTable), Is.Empty);
        Assert.That(CompoundDocument.GetSectorChain(4, sectorTable), Is.EqualTo(new uint[] { 4 }));
        Assert.That(CompoundDocument.GetSectorChain(42, sectorTable), Is.EqualTo(new uint[] { 42 }));
    }

    [Test]
    public void Version3IgnoresUninitializedHighStreamSize()
    {
        using var source = Configuration.GetTestWorkbook("10x10.xls");
        var original = new CompoundDocument(source);
        ulong expected = original.FindEntry("Workbook")!.StreamSize;
        using var modified = ChangeDirectorySize(source, original, "Workbook", (uint.MaxValue * 0x100000000UL) | expected);

        var document = new CompoundDocument(modified);
        Assert.That(document.FindEntry("Workbook")!.StreamSize, Is.EqualTo(expected));
        modified.Position = 0;
        using var reader = ExcelReaderFactory.CreateReader(modified);
        Assert.That(reader.Read(), Is.True);
    }

    [TestCase(0x100000003UL)]
    [TestCase(ulong.MaxValue)]
    public void Version4ReadsFullStreamSize(ulong size)
    {
        using var stream = CreateVersion4Workbook(size);
        var document = new CompoundDocument(stream);
        var workbook = document.FindEntry("Workbook")!;
        Assert.That(workbook.StreamSize, Is.EqualTo(size));
        Assert.That(workbook.IsEntryMiniStream, Is.False);
        Assert.That(document.GetSectorOffset(0), Is.EqualTo(4096));
        stream.Position = 0;
        var error = Assert.Throws<CompoundDocumentException>(() => ExcelReaderFactory.CreateReader(stream));
        Assert.That(error!.Message, Is.EqualTo(Errors.ErrorCompoundStreamTooLarge));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Version4WorkbookIsReadable(bool singlePass)
    {
        using var stream = CreateVersion4Workbook();
        using var reader = ExcelReaderFactory.CreateReader(stream, new ExcelReaderConfiguration { SinglePassMode = singlePass });
        Assert.That(reader.Read(), Is.True);
    }

    [Test]
    public void Version4MiniStreamIsReadable()
    {
        using var stream = CreateVersion4Workbook();
        var document = new CompoundDocument(stream);
        var entry = document.FindEntry("Small")!;
        Assert.That(entry.IsEntryMiniStream, Is.True);
        var bytes = document.ReadStream(stream, entry.StreamFirstSector, (int)entry.StreamSize, true);
        Assert.That(Encoding.ASCII.GetString(bytes), Is.EqualTo("mini stream"));
    }

    [TestCase("Workbook")]
    [TestCase("Small")]
    public void DisposedCompoundStreamRejectsSectorReads(string entryName)
    {
        var source = CreateVersion4Workbook();
        var document = new CompoundDocument(source);
        var entry = document.FindEntry(entryName)!;
        var stream = new CompoundStream(document, source, entry.StreamFirstSector, (int)entry.StreamSize, entry.IsEntryMiniStream, false);
        stream.Dispose();

        Assert.Throws<ObjectDisposedException>(() => stream.Seek(0, SeekOrigin.Begin));
    }

    [TestCase("Workbook")]
    [TestCase("Small")]
    public void CompoundStreamValidatesReadBufferArguments(string entryName)
    {
        using var source = CreateVersion4Workbook();
        var document = new CompoundDocument(source);
        var entry = document.FindEntry(entryName)!;
        using var stream = new CompoundStream(document, source, entry.StreamFirstSector, (int)entry.StreamSize, entry.IsEntryMiniStream, true);
        var buffer = new byte[4];

        Assert.That(Assert.Throws<ArgumentNullException>(() => _ = stream.Read(null!, 0, 0))!.ParamName, Is.EqualTo("buffer"));
        (int Offset, int Count, string ParamName)[] invalidRanges =
        [
            (-1, 0, "offset"),
            (int.MinValue, -1, "offset"),
            (0, -1, "count"),
            (3, 2, "count"),
            (5, 0, "count"),
            (int.MaxValue, 0, "count"),
            (1, int.MaxValue, "count"),
        ];
        foreach (var range in invalidRanges)
        {
            var exception = Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.Read(buffer, range.Offset, range.Count));
            Assert.That(exception!.ParamName, Is.EqualTo(range.ParamName));
        }

        Assert.That(stream.Position, Is.Zero);
        Assert.That(stream.Read(buffer, buffer.Length, 0), Is.Zero);
        Assert.That(stream.Read(buffer, 1, 2), Is.EqualTo(2));
        Assert.That(stream.Position, Is.EqualTo(2));
        stream.CopyTo(Stream.Null);
        Assert.That(Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.Read(buffer, 0, -1))!.ParamName, Is.EqualTo("count"));
        Assert.That(stream.Read(buffer, 0, buffer.Length), Is.Zero);
    }

    [TestCase("Workbook")]
    [TestCase("Small")]
    public void TruncatedCompoundSectorThrows(string entryName)
    {
        using var source = CreateVersion4Workbook();
        var document = new CompoundDocument(source);
        var entry = document.FindEntry(entryName)!;
        long sectorOffset = entry.IsEntryMiniStream
            ? document.GetSectorOffset(document.RootEntry.StreamFirstSector)
            : document.GetSectorOffset(entry.StreamFirstSector);
        source.SetLength(sectorOffset + 5);

        var error = Assert.Throws<CompoundDocumentException>(() =>
            new CompoundStream(document, source, entry.StreamFirstSector, (int)entry.StreamSize, entry.IsEntryMiniStream, true));
        Assert.That(error!.Message, Is.EqualTo(Errors.ErrorEndOfFile));
    }

    [Test]
    public void MissingRootMiniSectorThrows()
    {
        using var source = CreateVersion4Workbook();
        var document = new CompoundDocument(source);
        var error = Assert.Throws<CompoundDocumentException>(() =>
            new CompoundStream(document, source, 64, 11, true, true));
        Assert.That(error!.Message, Is.EqualTo(Errors.ErrorEndOfFile));
    }

    [TestCase("10x10.xls", "Workbook")]
    [TestCase("standard_AES256_SHA1_ECB_pwd_password.xlsx", "EncryptionInfo")]
    [TestCase("standard_AES256_SHA1_ECB_pwd_password.xlsx", "EncryptedPackage")]
    public void OversizedRequiredStreamsAreRejected(string file, string entryName)
    {
        using var source = Configuration.GetTestWorkbook(file);
        var original = new CompoundDocument(source);
        using var modified = ChangeDirectorySize(source, original, entryName, (ulong)int.MaxValue + 1);
        var error = Assert.Throws<CompoundDocumentException>(() =>
            ExcelReaderFactory.CreateReader(modified, new ExcelReaderConfiguration { Password = "password" }));
        Assert.That(error!.Message, Is.EqualTo(Errors.ErrorCompoundStreamTooLarge));
    }

    private static MemoryStream ChangeDirectorySize(Stream source, CompoundDocument document, string entryName, ulong size)
    {
        var entry = document.FindEntry(entryName)!;
        int index = document.Entries.IndexOf(entry);
        var chain = CompoundDocument.GetSectorChain(document.Header.RootDirectoryEntryStart, document.SectorTable);
        int offset = index * 128;
        long position = document.GetSectorOffset(chain[offset / document.Header.SectorSize]) + (offset % document.Header.SectorSize) + 120;
        source.Position = 0;
        var result = new MemoryStream();
        source.CopyTo(result);
        result.Position = position;
        using (var writer = new BinaryWriter(result, Encoding.UTF8, leaveOpen: true))
            writer.Write(size);
        result.Position = 0;
        return result;
    }

    private static MemoryStream CreateVersion4Workbook(ulong? declaredSize = null)
    {
        const int sectorSize = 4096;
        const uint end = (uint)FATMARKERS.FAT_EndOfChain;
        const uint free = (uint)FATMARKERS.FAT_FreeSpace;
        using var source = Configuration.GetTestWorkbook("10x10.xls");
        var original = new CompoundDocument(source);
        var workbook = original.FindEntry("Workbook")!;
        using var workbookStream = new CompoundStream(original, source, workbook.StreamFirstSector, (int)workbook.StreamSize, workbook.IsEntryMiniStream, true);
        using var workbookBytes = new MemoryStream();
        workbookStream.CopyTo(workbookBytes);
        int sectors = (int)((workbookBytes.Length + sectorSize - 1) / sectorSize);

        var result = new MemoryStream(new byte[(5 + sectors) * sectorSize], writable: true);
        using (var writer = new BinaryWriter(result, Encoding.UTF8, leaveOpen: true))
        {
            writer.Write(0xE11AB1A1E011CFD0UL);
            writer.Write(new byte[16]);
            writer.Write((ushort)0x3E);
            writer.Write((ushort)4);
            writer.Write((ushort)0xFFFE);
            writer.Write((ushort)12);
            writer.Write((ushort)6);
            writer.Write(new byte[6]);
            writer.Write(1);
            writer.Write(1);
            writer.Write(1U);
            writer.Write(0U);
            writer.Write(4096U);
            writer.Write(2U);
            writer.Write(1);
            writer.Write(end);
            writer.Write(0);
            writer.Write(0U);
            for (int i = 1; i < 109; i++)
                writer.Write(free);

            result.Position = sectorSize;
            writer.Write(0xFFFFFFFDU);
            writer.Write(end);
            writer.Write(end);
            writer.Write(end);
            for (uint i = 0; i < sectors; i++)
                writer.Write(i + 1 == sectors ? end : i + 5);
            for (int i = sectors + 4; i < sectorSize / 4; i++)
                writer.Write(free);

            result.Position = 2 * sectorSize;
            WriteDirectoryEntry(writer, "Root Entry", 5, 3, 64, 1);
            WriteDirectoryEntry(writer, "Workbook", 2, 4, declaredSize ?? (ulong)workbookBytes.Length, free, 2);
            WriteDirectoryEntry(writer, "Small", 2, 0, 11, free, color: 0);
            result.Position = 3 * sectorSize;
            writer.Write(end);
            for (int i = 1; i < sectorSize / 4; i++)
                writer.Write(free);
            result.Position = 4 * sectorSize;
            writer.Write(Encoding.ASCII.GetBytes("mini stream"));
            result.Position = 5 * sectorSize;
            workbookBytes.Position = 0;
            workbookBytes.CopyTo(result);
        }

        result.Position = 0;
        return result;
    }

    private static void WriteDirectoryEntry(BinaryWriter writer, string name, byte type, uint firstSector, ulong size, uint child, uint left = uint.MaxValue, byte color = 1)
    {
        long start = writer.BaseStream.Position;
        var nameBytes = Encoding.Unicode.GetBytes(name + '\0');
        writer.Write(nameBytes);
        writer.BaseStream.Position = start + 64;
        writer.Write((ushort)nameBytes.Length);
        writer.Write(type);
        writer.Write(color);
        writer.Write(left);
        writer.Write(uint.MaxValue);
        writer.Write(child);
        writer.BaseStream.Position = start + 116;
        writer.Write(firstSector);
        writer.Write(size);
    }
}
