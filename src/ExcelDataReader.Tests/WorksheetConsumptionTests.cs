using System.IO.Compression;
using System.Text;
using System.Xml;
using ExcelDataReader.Core;
using ExcelDataReader.Core.BinaryFormat;
using ExcelDataReader.Core.OpenXmlFormat;
using ExcelDataReader.Core.OpenXmlFormat.BinaryFormat;
using ExcelDataReader.Core.OpenXmlFormat.Records;
using ExcelDataReader.Core.OpenXmlFormat.XmlFormat;
using ExcelDataReader.Exceptions;
using ExcelDataReader.TestFixtures;

namespace ExcelDataReader.Tests;

public class WorksheetConsumptionTests
{
    [TestCase("Issue242_StdRc4PwdPassword.xls", false)]
    [TestCase("Issue242_XorPwdPassword.xls", true)]
    [TestCase("agile_AES128_SHA1_CBC_pwd_password.xlsx", false)]
    public void ResetWorksheetPreservesEncryptedTransport(string fixture, bool singlePass)
    {
        using var source = Configuration.GetTestWorkbook(fixture);
        var configuration = new ExcelReaderConfiguration { SinglePassMode = singlePass, LeaveOpen = true, Password = "password" };
        using var reader = ExcelReaderFactory.CreateReader(source, configuration);
        using var baseline = ExcelReaderFactory.CreateReader(Configuration.GetTestWorkbook(fixture), configuration);
        ExcelTestBase.AssertResetWorksheetReplaysCurrentResult(reader, baseline, source);
    }

    [TestCase("xml")]
    [TestCase("xml-preparing")]
    [TestCase("xlsb")]
    [TestCase("xlsb-preparing")]
    public void WorksheetCallbacksPauseAndResumeEveryEventExactlyOnce(string format)
    {
        List<string> events;
        switch (format)
        {
            case "xml":
                events = ReadCallbacks(CreateXmlCallbackReader(preparing: false));
                Assert.That(
                    events,
                    Is.EqualTo(new[]
                {
                    "code", "height", "dimension", "column", "merge", "header", "begin",
                    "row:0", "cell:0:0", "cell:0:1", "row:2", "cell:2:1",
                }),
                    string.Join(", ", events));
                break;
            case "xml-preparing":
                events = ReadCallbacks(CreateXmlCallbackReader(preparing: true));
                Assert.That(events, Is.EqualTo(new[]
                {
                    "code", "height", "dimension", "column", "merge", "header", "begin", "row:0", "row:2", "scan",
                }));
                break;
            case "xlsb":
                events = ReadCallbacks(CreateXlsbCallbackReader(preparing: false));
                Assert.That(events, Is.EqualTo(new[]
                {
                    "dimension", "column", "merge", "begin",
                    "row:0", "cell:0:0", "cell:0:1", "row:2", "cell:2:1",
                }));
                break;
            case "xlsb-preparing":
                events = ReadCallbacks(CreateXlsbCallbackReader(preparing: true));
                Assert.That(events, Is.EqualTo(new[]
                {
                    "dimension", "column", "merge", "begin", "row:0", "row:2", "scan",
                }));
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(format));
        }
    }

    [TestCase(true)]
    [TestCase(false)]
    public void XlsWorksheetReturnsCompletedRowsInOrder(bool singlePass)
    {
        using var workbook = new XlsWorkbook(new MemoryStream(XlsWorkbook(overlapping: !singlePass)), new ExcelReaderConfiguration());
        workbook.SinglePassMode = singlePass;
        var events = ReadCallbacks(workbook.ReadWorksheets().Single().OpenReader());
        var rowIndexes = events.Where(e => e.StartsWith("row:", StringComparison.Ordinal)).Select(e => int.Parse(e.Substring(4), System.Globalization.CultureInfo.InvariantCulture));
        int cells = events.Count(e => e.StartsWith("cell:", StringComparison.Ordinal));
        Assert.That(rowIndexes, Is.EqualTo(Enumerable.Range(0, 40)));
        Assert.That(cells, Is.EqualTo(41));
    }

    [TestCase((ushort)0, false)]
    [TestCase((ushort)0, true)]
    [TestCase((ushort)9999, false)]
    [TestCase((ushort)9999, true)]
    [TestCase((ushort)50930, false)]
    [TestCase((ushort)50930, true)]
    public void Biff2RejectsUnsupportedDeclaredCodePage(ushort codePage, bool singlePass)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x09, data =>
            {
                data.Write((ushort)2);
                data.Write((ushort)0x10);
            });
            XlsRecord(writer, (ushort)BIFFRECORDTYPE.CODEPAGE, data => data.Write(codePage));
            XlsRecord(writer, 0x0A, _ => { });
        }

        buffer.Position = 0;
        Assert.Throws<NotSupportedException>(() =>
        {
            using var reader = ExcelReaderFactory.CreateBinaryReader(buffer, new ExcelReaderConfiguration
            {
                SinglePassMode = singlePass,
                FallbackEncoding = Encoding.UTF8,
            });
            reader.Read();
        });
    }

    [TestCase((ushort)0)]
    [TestCase((ushort)9999)]
    [TestCase((ushort)50930)]
    public void XlsWorkbookGlobalsRejectUnsupportedDeclaredCodePage(ushort codePage)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)0x600);
                data.Write((ushort)0x05);
                data.Write(new byte[12]);
            });
            XlsRecord(writer, (ushort)BIFFRECORDTYPE.CODEPAGE, data => data.Write(codePage));
            XlsRecord(writer, 0x0A, _ => { });
        }

        buffer.Position = 0;
        Assert.Throws<NotSupportedException>(() =>
        {
            using var workbook = new XlsWorkbook(buffer, new ExcelReaderConfiguration { FallbackEncoding = Encoding.UTF8 });
        });
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Biff2ColumnWidthsPreserveRangesAndFractionalWidths(bool singlePass)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x09, data =>
            {
                data.Write((ushort)2);
                data.Write((ushort)0x10);
            });
            foreach (var (first, last, width) in new[] { (1, 2, 6528), (3, 3, 0), (255, 255, 10816) })
            {
                XlsRecord(writer, 0x24, data =>
                {
                    data.Write((byte)first);
                    data.Write((byte)last);
                    data.Write((ushort)width);
                });
            }

            XlsRecord(writer, 0x02, data =>
            {
                data.Write((ushort)0);
                data.Write((ushort)255);
                data.Write(new byte[3]);
                data.Write((ushort)42);
            });
            XlsRecord(writer, 0x0A, _ => { });
        }

        buffer.Position = 0;
        using var reader = ExcelReaderFactory.CreateBinaryReader(buffer, new ExcelReaderConfiguration { SinglePassMode = singlePass });
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.FieldCount, Is.EqualTo(256));
        Assert.That(reader.GetColumnWidth(0), Is.EqualTo(8.43));
        Assert.That(reader.GetColumnWidth(1), Is.EqualTo(25.5));
        Assert.That(reader.GetColumnWidth(2), Is.EqualTo(25.5));
        Assert.That(reader.GetColumnWidth(3), Is.Zero);
        Assert.That(reader.GetColumnWidth(4), Is.EqualTo(8.43));
        Assert.That(reader.GetColumnWidth(254), Is.EqualTo(8.43));
        Assert.That(reader.GetColumnWidth(255), Is.EqualTo(42.25));
        Assert.That(reader.GetValue(255), Is.EqualTo(42));
        Assert.That(reader.Read(), Is.False);
    }

    [Test]
    public void XlsTransportFramesPreserveGenericRecordsAndTheirPayloads()
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)0x600);
                data.Write((ushort)0x10);
                data.Write(new byte[12]);
            });
            XlsRecord(writer, 0x00F0, data => data.Write((ushort)123));
            XlsRecord(writer, 0x003D, data =>
            {
                data.Write(new byte[10]);
                data.Write((ushort)1);
            });
            XlsRecord(writer, (ushort)BIFFRECORDTYPE.IXFE, data => data.Write((ushort)7));
            XlsRecord(writer, 0x00F1, data => data.Write((ushort)456));
        }

        using var biffStream = new XlsBiffStream(new MemoryStream(buffer.ToArray()));
        List<BIFFRECORDTYPE> ids = [];
        List<ushort> values = [];
        while (biffStream.ReadFrame(out var frame))
        {
            ids.Add(frame.XlsId);
            values.Add(frame.ReadUInt16(frame.XlsId == BIFFRECORDTYPE.WINDOW1 ? 10 : 0));
        }

        Assert.That(ids, Is.EqualTo(new BIFFRECORDTYPE[] { BIFFRECORDTYPE.BOF, (BIFFRECORDTYPE)0x00F0, BIFFRECORDTYPE.WINDOW1, BIFFRECORDTYPE.IXFE, (BIFFRECORDTYPE)0x00F1 }));
        Assert.That(values, Is.EqualTo(new ushort[] { 0x600, 123, 1, 7, 456 }));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XlsMetadataOwnsStringsUntilTheLaterCodePageAndNextSheetReads(bool singlePass)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            WriteBof(5);
            long sheetRecord = buffer.Position;
            XlsRecord(writer, 0x85, data =>
            {
                data.Write(0);
                data.Write((ushort)0);
                data.Write((byte)1);
                data.Write((byte)0xe9);
            });
            XlsRecord(writer, 0x41e, data =>
            {
                data.Write((ushort)164);
                data.Write((byte)1);
                data.Write((byte)0xe9);
            });
            XlsRecord(writer, 0x31, data =>
            {
                data.Write(new byte[12]);
                data.Write((byte)204);
                data.Write((byte)0);
                data.Write((byte)1);
                data.Write((byte)0xe9);
            });
            XlsRecord(writer, 0xe0, data =>
            {
                data.Write((ushort)0);
                data.Write((ushort)164);
                data.Write(new byte[16]);
            });
            XlsRecord(writer, 0x42, data => data.Write((ushort)1251));
            XlsRecord(writer, 0x3d, data =>
            {
                data.Write(new byte[10]);
                data.Write((ushort)2);
            });
            XlsRecord(writer, 0xa, _ => { });
            long sheetStart = buffer.Position;
            buffer.Position = sheetRecord + 4;
            writer.Write((uint)sheetStart);
            buffer.Position = sheetStart;
            WriteBof(0x10);
            foreach (ushort id in new ushort[] { 0x14, 0x15 })
            {
                XlsRecord(writer, id, data =>
                {
                    data.Write((byte)1);
                    data.Write((byte)0xe8);
                });
            }

            XlsRecord(writer, 0x42, data => data.Write((ushort)1251));
            XlsRecord(writer, 0xf0, data => data.Write(new byte[48]));
            XlsRecord(writer, 0x204, data =>
            {
                data.Write((ushort)0);
                data.Write((ushort)0);
                data.Write((ushort)0);
                data.Write((ushort)1);
                data.Write((byte)0xe9);
            });
            XlsRecord(writer, 0xa, _ => { });

            void WriteBof(ushort type) => XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)0x500);
                data.Write(type);
                data.Write(new byte[12]);
            });
        }

        using var reader = ExcelReaderFactory.CreateBinaryReader(new MemoryStream(buffer.ToArray()), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Name, Is.EqualTo("\u0439"));
            Assert.That(reader.ActiveSheet, Is.EqualTo(2));
            Assert.That(reader.HeaderFooter.OddHeader, Is.EqualTo("\u0438"));
            Assert.That(reader.HeaderFooter.OddFooter, Is.EqualTo("\u0438"));
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetString(0), Is.EqualTo("\u0439"));
            Assert.That(reader.GetNumberFormatString(0), Is.EqualTo("\u0439"));
            Assert.That(reader.Read(), Is.False);
            Assert.That(reader.Name, Is.EqualTo("\u0439"));
            Assert.That(reader.HeaderFooter.OddHeader, Is.EqualTo("\u0438"));
            reader.Reset();
        }
    }

    [TestCase(1)]
    [TestCase(2)]
    [TestCase(3)]
    [TestCase(4)]
    [TestCase(5)]
    [TestCase(6)]
    [TestCase(8)]
    public void XlsSstContinuesSplitHeadersCharactersAndRichTextTailsWithoutRetainingFrames(int headerSplit)
    {
        byte[] header = [3, 0, 0x0c, 2, 0, 3, 0, 0, 0];
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)0x600);
                data.Write((ushort)0x10);
                data.Write(new byte[12]);
            });
            XlsRecord(writer, 0xfc, data =>
            {
                data.Write(2U);
                data.Write(2U);
                data.Write(header, 0, headerSplit);
            });
            XlsRecord(writer, 0x3c, data =>
            {
                data.Write(header, headerSplit, header.Length - headerSplit);
                data.Write((byte)'A');
            });
            XlsRecord(writer, 0x3c, data =>
            {
                data.Write((byte)1);
                data.Write((ushort)'\u03bb');
                data.Write((ushort)'B');
                data.Write(new byte[1]);
            });
            XlsRecord(writer, 0x3c, data =>
            {
                data.Write(new byte[10]);
                data.Write((ushort)4);
                data.Write((byte)0);
                data.Write(Encoding.ASCII.GetBytes("tail"));
            });
            XlsRecord(writer, 0xf0, data => data.Write(new byte[48]));
        }

        var strings = new SharedStringTable();
        var parser = new XlsSSTReader();
        using var transport = new XlsBiffStream(new MemoryStream(buffer.ToArray()));
        while (transport.ReadFrame(out var frame))
        {
            if (frame.XlsId == BIFFRECORDTYPE.SST)
                parser.ReadStrings(frame, 8, false, strings, 2);
            else if (frame.XlsId == BIFFRECORDTYPE.CONTINUE)
                parser.ReadStrings(frame, 0, true, strings, 2 - strings.Count);
        }

        parser.Flush(strings);
        Assert.That(strings, Is.EqualTo(new[] { "A\u03bbB", "tail" }));
    }

    [TestCase(2, false)]
    [TestCase(3, false)]
    [TestCase(5, true)]
    public void XlsLegacyFormulaStringContinuesRawCharacterBytesAndPreservesLookahead(int version, bool unicode)
    {
        Encoding encoding = unicode ? Encoding.Unicode : Encoding.GetEncoding(1251);
        byte[] characters = encoding.GetBytes("A\u0439BC");
        int split = characters.Length / 2 - 1;
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)(version == 5 ? 0x500 : version * 0x100));
                data.Write((ushort)0x10);
                data.Write(new byte[12]);
            });
            XlsRecord(writer, version == 2 ? (ushort)7 : (ushort)0x207, data =>
            {
                if (version == 2)
                    data.Write((byte)4);
                else
                    data.Write((ushort)4);
                data.Write(characters, 0, split);
            });
            XlsRecord(writer, 0x3c, data => data.Write(characters, split, characters.Length - split));
            XlsRecord(writer, 0xf0, data => data.Write((ushort)123));
        }

        using var transport = new XlsBiffStream(new MemoryStream(buffer.ToArray()));
        Assert.That(transport.ReadFrame(out _), Is.True);
        string value = XlsFormulaStringReader.ReadLegacy(transport, version, encoding);
        Assert.That(transport.ReadFrame(out var next), Is.True);
        Assert.That(next.XlsId, Is.EqualTo((BIFFRECORDTYPE)0xf0));
        Assert.That(next.ReadUInt16(0), Is.EqualTo(123));
        Assert.That(value, Is.EqualTo("A\u0439BC"));
    }

    [Test]
    public void XlsFramesRetainIdAndPayloadBoundsAcrossBufferReuse()
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0xF0, data => data.Write(new byte[16]));
            XlsRecord(writer, 0xF1, data => data.Write((ushort)0x1234));
            XlsRecord(writer, 0xF2, data => data.Write((byte)0));
        }

        using var transport = new XlsBiffStream(new MemoryStream(buffer.ToArray()));
        Assert.That(default(BiffFrame).IsValid, Is.False);
        Assert.That(transport.ReadFrame(out var first), Is.True);
        byte[] reused = first.Bytes;
        Assert.That(first.XlsId, Is.EqualTo((BIFFRECORDTYPE)0xF0));
        Assert.That(first.Length, Is.EqualTo(16));
        Assert.That(transport.ReadFrame(out var second), Is.True);
        Assert.That(second.Bytes, Is.SameAs(reused));
        Assert.That(first.XlsId, Is.EqualTo((BIFFRECORDTYPE)0xF0));
        Assert.That(first.Length, Is.EqualTo(16));
        Assert.That(second.XlsId, Is.EqualTo((BIFFRECORDTYPE)0xF1));
        Assert.That(second.Length, Is.EqualTo(2));
        Assert.That(second.ReadUInt16(0), Is.EqualTo(0x1234));
        Assert.That(second.ReadByte(1), Is.EqualTo(0x12));
        Assert.Throws<IndexOutOfRangeException>(() => second.ReadByte(2));
        Assert.Throws<ArgumentOutOfRangeException>(() => second.ReadUInt16(1));
    }

    [TestCase(2, false)]
    [TestCase(2, true)]
    [TestCase(5, false)]
    [TestCase(5, true)]
    [TestCase(8, false)]
    [TestCase(8, true)]
    public void XlsInterruptedFormulaStringRejectsTruncationAndPreservesLookahead(int version, bool unexpectedRecord)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, version == 2 ? (ushort)7 : (ushort)0x207, data =>
            {
                if (version == 2)
                    data.Write((byte)4);
                else
                    data.Write((ushort)4);
                if (version == 8)
                    data.Write((byte)0);
                data.Write((byte)'A');
            });
            XlsRecord(writer, 0x3c, data =>
            {
                if (version == 8)
                    data.Write((byte)0);
                data.Write((byte)'B');
            });
            if (unexpectedRecord)
                XlsRecord(writer, 0xf0, data => data.Write((ushort)123));
        }

        buffer.Position = 0;
        using var transport = new XlsBiffStream(buffer);
        var exception = Assert.Throws<ExcelReaderException>(() =>
        {
            if (version == 8)
                XlsFormulaStringReader.ReadBiff8(transport);
            else
                XlsFormulaStringReader.ReadLegacy(transport, version, Encoding.ASCII);
        });
        Assert.That(exception.Message, Is.EqualTo(version == 8 ? Errors.ErrorBiffStringSize : Errors.ErrorBiffRecordSize));
        if (unexpectedRecord)
        {
            Assert.That(transport.ReadFrame(out var next), Is.True);
            Assert.That(next.XlsId, Is.EqualTo((BIFFRECORDTYPE)0xf0));
            Assert.That(next.ReadUInt16(0), Is.EqualTo(123));
        }
        else
        {
            Assert.That(transport.ReadFrame(out _), Is.False);
        }
    }

    [TestCase((ushort)0x221)]
    [TestCase((ushort)0x236)]
    public void XlsFormulaStringFollowsArrayOrTableRecord(ushort record)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)0x600);
                data.Write((ushort)0x10);
                data.Write(new byte[12]);
            });
            XlsRecord(writer, 6, data =>
            {
                data.Write(new byte[12]);
                data.Write((ushort)0xffff);
                data.Write(new byte[8]);
            });
            XlsRecord(writer, record, data => data.Write(new byte[16]));
            XlsRecord(writer, 0x207, data =>
            {
                data.Write((ushort)4);
                data.Write((byte)0);
                data.Write(Encoding.ASCII.GetBytes("Pear"));
            });
            XlsRecord(writer, 0xa, _ => { });
        }

        buffer.Position = 0;
        using var reader = ExcelReaderFactory.CreateBinaryReader(buffer);
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetValue(0), Is.EqualTo("Pear"));
    }

    [Test]
    public void ArrayFormulasReturnText(
        [Values("ArrayFormulaText.xls", "ArrayFormulaText.xlsx")] string file,
        [Values(false, true)] bool singlePass)
    {
        // C1:C3 has {=UPPER(A1:A3)}, and B4 has {=INDEX(A1:A3,MATCH(MAX(B1:B3),B1:B3,0))}.
        object[][] expected =
        [
            ["Apple", 1.2, "APPLE"],
            ["Pear", 2.5, "PEAR"],
            ["Plum", 1.9, "PLUM"],
            ["Most expensive", "Pear", "end"],
        ];
        using var reader = ExcelReaderFactory.CreateReader(Configuration.GetTestWorkbook(file), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        foreach (var row in expected)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(new[] { reader.GetValue(0), reader.GetValue(1), reader.GetValue(2) }, Is.EqualTo(row));
        }

        Assert.That(reader.Read(), Is.False);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XlsDataTablesReturnText(bool singlePass)
    {
        // B1 has =IF(A1>5,"large","small"), and B2:B4 is a data table with A1 as its input cell.
        object[][] expected = [[1D, "small"], [4D, "small"], [7D, "large"], [9D, "large"]];
        using var reader = ExcelReaderFactory.CreateReader(Configuration.GetTestWorkbook("DataTableText.xls"), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        foreach (var row in expected)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(new[] { reader.GetValue(0), reader.GetValue(1) }, Is.EqualTo(row));
        }

        Assert.That(reader.Read(), Is.False);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XlsFormulaStringContinuesWithEncodingChangesAndLeavesTheNextCellReadable(bool singlePass)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)0x600);
                data.Write((ushort)0x10);
                data.Write(new byte[12]);
            });
            XlsRecord(writer, 6, data =>
            {
                data.Write(new byte[12]);
                data.Write((ushort)0xffff);
                data.Write(new byte[8]);
            });
            XlsRecord(writer, 0x4bc, data => data.Write(new byte[10]));
            XlsRecord(writer, 0x207, data =>
            {
                data.Write((ushort)4);
                data.Write((byte)0);
                data.Write((byte)'A');
            });
            XlsRecord(writer, 0x3c, data =>
            {
                data.Write((byte)1);
                data.Write((ushort)'\u03bb');
            });
            XlsRecord(writer, 0x3c, data =>
            {
                data.Write((byte)0);
                data.Write((byte)'B');
                data.Write((byte)'C');
            });
            XlsRecord(writer, 0x203, data =>
            {
                data.Write((ushort)1);
                data.Write((ushort)0);
                data.Write((ushort)0);
                data.Write(7.0);
            });
            XlsRecord(writer, 0xa, _ => { });
        }

        using var reader = ExcelReaderFactory.CreateBinaryReader(new MemoryStream(buffer.ToArray()), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            string value = reader.GetString(0);
            Assert.That(value, Is.EqualTo("A\u03bbBC"));
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetDouble(0), Is.EqualTo(7));
            Assert.That(value, Is.EqualTo("A\u03bbBC"));
            Assert.That(reader.Read(), Is.False);
            reader.Reset();
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XlsMalformedStringsReportContentErrorsAndCanBeReset(bool legacyFormula)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)(legacyFormula ? 0x500 : 0x600));
                data.Write((ushort)0x10);
                data.Write(new byte[12]);
            });
            XlsRecord(writer, 0x203, data =>
            {
                data.Write(new byte[6]);
                data.Write(42.0);
            });
            XlsRecord(writer, legacyFormula ? (ushort)6 : (ushort)0x204, data =>
            {
                data.Write((ushort)1);
                data.Write(new byte[4]);
                if (legacyFormula)
                {
                    data.Write(new byte[6]);
                    data.Write((ushort)0xffff);
                    data.Write(new byte[8]);
                }
                else
                {
                    data.Write((ushort)1);
                }
            });
            if (legacyFormula)
            {
                XlsRecord(writer, 0x207, data =>
                {
                    data.Write((ushort)4);
                    data.Write((byte)'A');
                });
                XlsRecord(writer, 0x3c, data => data.Write((byte)'B'));
            }

            XlsRecord(writer, 0xa, _ => { });
        }

        using var source = new MemoryStream(buffer.ToArray());
        using (var reader = ExcelReaderFactory.CreateBinaryReader(source, new ExcelReaderConfiguration { SinglePassMode = true, LeaveOpen = true }))
        {
            for (int attempt = 0; attempt < 2; attempt++)
            {
                Assert.That(reader.Read(), Is.True);
                Assert.That(reader.GetDouble(0), Is.EqualTo(42));
                Assert.Throws(legacyFormula ? typeof(ExcelReaderException) : typeof(IndexOutOfRangeException), () => reader.Read());
                reader.Reset();
            }
        }

        Assert.That(source.CanRead, Is.True);
    }

    [TestCase(2, false, false)]
    [TestCase(2, false, true)]
    [TestCase(2, true, false)]
    [TestCase(2, true, true)]
    [TestCase(5, false, false)]
    [TestCase(5, false, true)]
    [TestCase(5, true, false)]
    [TestCase(5, true, true)]
    public void XlsLegacyLabelStaysWithinItsFrame(int version, bool singlePass, bool truncated)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, version == 2 ? (ushort)9 : (ushort)0x809, data =>
            {
                data.Write((ushort)0x500);
                data.Write((ushort)0x10);
                data.Write(new byte[version == 2 ? 0 : 12]);
            });
            XlsRecord(writer, version == 2 ? (ushort)3 : (ushort)0x203, data =>
            {
                data.Write(new byte[version == 2 ? 7 : 6]);
                data.Write(42.0);
            });
            XlsRecord(writer, version == 2 ? (ushort)4 : (ushort)0x204, data =>
            {
                data.Write((ushort)1);
                data.Write(new byte[version == 2 ? 5 : 4]);
                if (version == 2)
                    data.Write((byte)(truncated ? 2 : 1));
                else
                    data.Write((ushort)(truncated ? 2 : 1));
                data.Write((byte)'A');
            });
            XlsRecord(writer, 0xa, _ => { });
        }

        using var reader = ExcelReaderFactory.CreateBinaryReader(
            new MemoryStream(buffer.ToArray()), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        if (truncated && !singlePass)
        {
            Assert.That(Assert.Throws<ExcelReaderException>(() => reader.Read())!.Message, Is.EqualTo(Errors.ErrorBiffStringSize));
            return;
        }

        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(42));
        if (truncated)
        {
            Assert.That(Assert.Throws<ExcelReaderException>(() => reader.Read())!.Message, Is.EqualTo(Errors.ErrorBiffStringSize));
        }
        else
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetString(0), Is.EqualTo("A"));
        }
    }

    [TestCase("xml")]
    [TestCase("xlsb")]
    public void WorksheetCallbackExceptionsPropagateAndReaderCanBeDisposed(string format)
    {
        using IWorksheetReader reader = format == "xml"
            ? CreateXmlCallbackReader(preparing: false)
            : CreateXlsbCallbackReader(preparing: false);
        var handler = default(ThrowingCallbackHandler);

        Assert.Throws<InvalidOperationException>(() => reader.Consume(ref handler));
        Assert.DoesNotThrow(reader.Dispose);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XlsWorksheetTransportBorrowsAllRecordsThroughOneFrame(bool malformedPackedRange)
    {
        byte[] bytes = XlsWorkbook(false);
        if (malformedPackedRange)
        {
            for (int offset = 0; offset < bytes.Length;)
            {
                ushort id = BitConverter.ToUInt16(bytes, offset);
                int size = BitConverter.ToUInt16(bytes, offset + 2);
                if (id == 0xbd)
                    bytes[offset + 4 + size - 2] = 42;
                offset += 4 + size;
            }
        }

        using var source = new MemoryStream(bytes);
        using var transport = new XlsBiffStream(source);
        byte[] borrowed = null;
        int cellRecords = 0;
        int packedRecords = 0;
        ushort packedLastColumn = 0;
        int recordCount = 0;
        while (transport.ReadFrame(out var frame))
        {
            recordCount++;
            var current = frame.Bytes;
            if (borrowed != null)
            {
                Assert.That(current, Is.SameAs(borrowed));
            }

            borrowed = current;
            if (frame.IsCell)
                cellRecords++;

            if (frame.XlsId == BIFFRECORDTYPE.MULRK)
            {
                packedRecords++;
                packedLastColumn = frame.LastColumnIndex;
            }
        }

        Assert.That(recordCount, Is.GreaterThan(cellRecords));
        Assert.That(cellRecords, Is.EqualTo(40));
        Assert.That(packedRecords, Is.EqualTo(1));
        Assert.That(packedLastColumn, Is.EqualTo(malformedPackedRange ? 42 : 1));
        Assert.That(transport.ReadFrame(out _), Is.False);
        Assert.That(source.CanRead, Is.True);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XlsTruncatedNextCellPreservesDecodeFailureAndLeaveOpen(bool shortPayload)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
        {
            XlsRecord(writer, 0x809, data =>
            {
                data.Write((ushort)0x600);
                data.Write((ushort)0x10);
                data.Write(new byte[12]);
            });
            for (int row = 0; row < 2; row++)
            {
                XlsRecord(writer, 0x208, data =>
                {
                    data.Write((ushort)row);
                    data.Write((ushort)0);
                    data.Write((ushort)1);
                    data.Write((ushort)255);
                    data.Write(0);
                    data.Write(0);
                });
            }

            for (int row = 0; row < 2; row++)
            {
                XlsRecord(writer, 0x203, data =>
                {
                    data.Write((ushort)row);
                    data.Write((ushort)0);
                    data.Write((ushort)0);
                    if (row == 1 && shortPayload)
                        data.Write(1);
                    else
                        data.Write(row + 0.25);
                });
            }

            XlsRecord(writer, 0xa, _ => { });
        }

        byte[] bytes = buffer.ToArray();
        if (!shortPayload)
            Array.Resize(ref bytes, bytes.Length - 10);
        using var source = new MemoryStream(bytes);
        using (var reader = ExcelReaderFactory.CreateReader(source, new ExcelReaderConfiguration { SinglePassMode = true, LeaveOpen = true }))
        {
            if (shortPayload)
            {
                Assert.That(reader.Read(), Is.True);
                Assert.That(reader.GetDouble(0), Is.EqualTo(0.25));
                Assert.Throws<ArgumentOutOfRangeException>(() => reader.Read());
                reader.Reset();
                Assert.That(reader.Read(), Is.True);
                Assert.That(reader.GetDouble(0), Is.EqualTo(0.25));
            }
            else
            {
                Assert.Throws<EndOfStreamException>(() => reader.Read());
            }
        }

        Assert.That(source.CanRead, Is.True);
    }

    [TestCase(false, false)]
    [TestCase(true, false)]
    [TestCase(false, true)]
    public void XlsCellConsumptionKeepsPackedCellsFormulaStringsErrorsAndOverlappingRows(bool singlePass, bool overlapping)
    {
        byte[] data = XlsWorkbook(overlapping);
        using var stream = new MemoryStream(data);
        using (var reader = ExcelReaderFactory.CreateReader(stream, new ExcelReaderConfiguration { SinglePassMode = singlePass, LeaveOpen = true }))
        {
            Assert.That(reader.Read(), Is.True);
            reader.Reset();
            for (int pass = 0; pass < 2; pass++)
            {
                string owned = null;
                for (int row = 0; row < 40; row++)
                {
                    Assert.That(reader.Read(), Is.True);
                    if (row == 1)
                    {
                        Assert.That(reader.GetDouble(0), Is.EqualTo(7));
                        Assert.That(reader.GetDouble(1), Is.EqualTo(8));
                        Assert.That(reader.RowHeight, Is.EqualTo(24));
                    }
                    else if (row == 2)
                    {
                        owned = reader.GetString(0);
                        Assert.That(owned, Is.EqualTo("cached \u03bb"));
                    }
                    else if (row == 10)
                    {
                        Assert.That(reader.IsDBNull(0), Is.True);
                        Assert.That(reader.GetCellError(0), Is.EqualTo(CellError.DIV0));
                    }
                    else
                    {
                        Assert.That(reader.GetDouble(0), Is.EqualTo(row + 0.25));
                    }
                }

                Assert.That(reader.Read(), Is.False);
                Assert.That(owned, Is.EqualTo("cached \u03bb"));
                reader.Reset();
            }
        }

        Assert.That(stream.CanRead, Is.True);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XmlRowHeightUsesHiddenHeightAndWorksheetDefaultNotCustomHeight(bool singlePass)
    {
        const string rows = """
            <row r="1" ht="24" customHeight="0"><c><v>1</v></c></row>
            <row r="2" hidden="1" ht="50"><c><v>2</v></c></row>
            <row r="3" ht="-7" customHeight="invalid"><c><v>3</v></c></row>
            <row r="5" customHeight="1"><c><v>5</v></c></row>
            <row r="6"/>
            """;
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(XmlWorkbook(rows, properties: "<sheetFormatPr defaultRowHeight=\"19\"/>")),
            new ExcelReaderConfiguration { SinglePassMode = singlePass });
        double[] heights = [24, 0, 7, 19, 19, 19];
        double?[] values = [1, 2, 3, null, 5, null];
        for (int pass = 0; pass < 2; pass++)
        {
            for (int row = 0; row < heights.Length; row++)
            {
                Assert.That(reader.Read(), Is.True);
                Assert.That(reader.RowHeight, Is.EqualTo(heights[row]));
                if (values[row] is { } value)
                    Assert.That(reader.GetDouble(0), Is.EqualTo(value));
                else
                    Assert.That(reader.IsDBNull(0), Is.True);
            }

            Assert.That(reader.Read(), Is.False);
            reader.Reset();
        }
    }

    [TestCase(false, false)]
    [TestCase(false, true)]
    [TestCase(true, false)]
    [TestCase(true, true)]
    public void XmlRowsResumeWithOwnedValuesAndUnchangedGaps(bool singlePass, bool strict)
    {
        string longText = new('\u03BB', 2000);
        string rows = """
            <row r="1" ht="-24">
              <c r="A1"><v>42</v></c>
              <c t="inlineStr"><is><r><t xml:space="preserve"> &amp; </t></r><r><t>_x0041_</t></r></is></c>
              <c t="inlineStr"><is><t>LONG</t></is></c>
              <c t="e"><v>#DIV/0!</v></c><c/>
              <c t="b"><v>1</v></c><c t="d"><v>2026-10-08</v></c>
              <c t="str"><f>ignored</f><v>cached_x0042_</v></c>
            </row>
            <row r="4" hidden="1"><c t="inlineStr"><is><t>later</t></is></c></row>
            <row/><row r="6"><c r="H6"><v>99</v></c></row>
            """;
        byte[] data = XmlWorkbook(rows.Replace("LONG", longText), strict);
        using var reader = ExcelReaderFactory.CreateReader(new MemoryStream(data), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.RowHeight, Is.EqualTo(24));
            Assert.That(reader.FieldCount, Is.EqualTo(8));
            Assert.That(reader.GetDouble(0), Is.EqualTo(42));
            Assert.That(reader.GetString(1), Is.EqualTo(" & A"));
            string owned = reader.GetString(2);
            Assert.That(owned, Is.EqualTo(longText));
            Assert.That(reader.GetCellError(3), Is.EqualTo(CellError.DIV0));
            Assert.That(reader.IsDBNull(3), Is.True);
            Assert.That(reader.IsDBNull(4), Is.True);
            Assert.That(reader.GetBoolean(5), Is.True);
            Assert.That(reader.GetDateTime(6), Is.EqualTo(new DateTime(2026, 10, 8)));
            Assert.That(reader.GetString(7), Is.EqualTo("cachedB"));
            for (int gap = 0; gap < 2; gap++)
            {
                Assert.That(reader.Read(), Is.True);
                Assert.That(reader.RowHeight, Is.EqualTo(15));
                Assert.That(reader.IsDBNull(0), Is.True);
            }

            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.RowHeight, Is.Zero);
            Assert.That(reader.GetString(0), Is.EqualTo("later"));
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.IsDBNull(0), Is.True);
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetDouble(7), Is.EqualTo(99));
            Assert.That(reader.Read(), Is.False);
            Assert.That(owned, Is.EqualTo(longText));
            reader.Reset();
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public void XmlOutOfOrderHeadersRequireIndexedReading(bool singlePass)
    {
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(XmlWorkbook("<row r=\"3\"><c><v>3</v></c></row><row r=\"1\"><c><v>1</v></c></row>")),
            new ExcelReaderConfiguration { SinglePassMode = singlePass });
        if (!singlePass)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetDouble(0), Is.EqualTo(1));
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.IsDBNull(0), Is.True);
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetDouble(0), Is.EqualTo(3));
            Assert.That(reader.Read(), Is.False);
            return;
        }

        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.RowHeight, Is.Zero);
        Assert.That(reader.FieldCount, Is.EqualTo(singlePass ? 0 : 1));
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.RowHeight, Is.EqualTo(15));
        Assert.That(reader.FieldCount, Is.EqualTo(singlePass ? 0 : 1));
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(3));
        Assert.That(
            Assert.Throws<SinglePassRowOrderException>(() => reader.Read())!.Message,
            Is.EqualTo("Worksheet rows are out of order. Use SinglePassMode = false to read non-sequential rows."));
    }

    [Test]
    public void XmlOrderingScanResolvesImplicitIndices()
    {
        const string rows = """
            <row r="3"><c><v>3</v></c></row>
            <row><c><v>4</v></c></row>
            <row r="1"><c><v>1</v></c></row>
            <row><c><v>2</v></c></row>
            """;
        using var reader = ExcelReaderFactory.CreateReader(new MemoryStream(XmlWorkbook(rows)));
        for (int index = 1; index <= 4; index++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetDouble(0), Is.EqualTo(index));
        }

        Assert.That(reader.Read(), Is.False);
    }

    [Test]
    public void ReorderedBinaryRowsRetainOwnedValuesAndErrors()
    {
        string text = new('\u03bb', 2000);
        using var reader = ExcelReaderFactory.CreateReader(new MemoryStream(BinaryWorkbook(text, "later", reverseRows: true)));
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetString(4), Is.EqualTo("later"));
        Assert.That(reader.RowHeight, Is.Zero);
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.IsDBNull(4), Is.True);
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(1), Is.EqualTo(42));
        Assert.That(reader.GetBoolean(2), Is.True);
        Assert.That(reader.GetDouble(3), Is.EqualTo(1.25));
        string owned = reader.GetString(4);
        Assert.That(owned, Is.EqualTo(text));
        Assert.That(reader.GetString(5), Is.EqualTo("shared"));
        Assert.That(reader.GetCellError(6), Is.EqualTo(CellError.DIV0));
        Assert.That(reader.IsDBNull(6), Is.True);
        Assert.That(reader.GetString(7), Is.EqualTo("cached"));
        Assert.That(reader.GetString(8), Is.EqualTo("rich"));
        Assert.That(reader.Read(), Is.False);
        reader.Reset();
        Assert.That(owned, Is.EqualTo(text));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void NextResultCanAbandonAnActiveXmlRowDriver(bool singlePass)
    {
        using var buffer = new MemoryStream();
        byte[] data = XmlWorkbook("<row><c><v>1</v></c></row><row><c><v>2</v></c></row>");
        buffer.Write(data, 0, data.Length);
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string workbook = """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="First" sheetId="1" r:id="sheet1"/><sheet name="Second" sheetId="2" r:id="sheet2"/></sheets>
                </workbook>
                """;
            const string relationships = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="sheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                  <Relationship Id="sheet2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """;
            archive.GetEntry("xl/workbook.xml")!.Delete();
            archive.GetEntry("xl/_rels/workbook.xml.rels")!.Delete();
            WriteEntry(archive, "xl/workbook.xml", workbook);
            WriteEntry(archive, "xl/_rels/workbook.xml.rels", relationships);
        }

        buffer.Position = 0;
        using var reader = ExcelReaderFactory.CreateReader(buffer, new ExcelReaderConfiguration { SinglePassMode = singlePass, LeaveOpen = true });
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(1));
        Assert.That(reader.NextResult(), Is.True);
        Assert.That(reader.Name, Is.EqualTo("Second"));
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(1));
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(2));
        reader.Reset();
        Assert.That(reader.Name, Is.EqualTo("First"));
        Assert.That(reader.Read(), Is.True);
    }

    [Test]
    public void SinglePassStopsBeforeMalformedNextRowAndResetReopens()
    {
        byte[] data = XmlWorkbook("<row r=\"1\"><c><v>1</v></c></row><row r=\"2\"><c><v>broken</c></row>");
        using var stream = new MemoryStream(data);
        using (var reader = ExcelReaderFactory.CreateReader(stream, new ExcelReaderConfiguration { SinglePassMode = true, LeaveOpen = true }))
        {
            for (int pass = 0; pass < 2; pass++)
            {
                Assert.That(reader.Read(), Is.True);
                Assert.That(reader.GetDouble(0), Is.EqualTo(1));
                reader.Reset();
            }

            Assert.That(reader.Read(), Is.True);
            Assert.Throws<XmlException>(() => reader.Read());
        }

        Assert.That(stream.CanRead, Is.True);
        stream.Position = 0;
        Assert.Throws<XmlException>(() => ExcelReaderFactory.CreateReader(stream, new ExcelReaderConfiguration { LeaveOpen = true }));
        Assert.That(stream.CanRead, Is.True);
    }

    [TestCase("<row r=\"1\"><c><v>1</v></c></row>")]
    [TestCase("<row r=\"1\"/>")]
    public void MalformedFollowingHeaderRetainsLogicalRowLookAhead(string firstRow)
    {
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(XmlWorkbook(firstRow + "<row r=\"2\" invalid=\"&bad;\"></row>")),
            new ExcelReaderConfiguration { SinglePassMode = true });
        Assert.Throws<XmlException>(() => reader.Read());
        reader.Reset();
        Assert.Throws<XmlException>(() => reader.Read());
    }

    [Test]
    public void LeadingGapsPauseBeforeDecodingThePendingXmlRow()
    {
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(XmlWorkbook("<row r=\"3\"><c><v>broken</c></row>")),
            new ExcelReaderConfiguration { SinglePassMode = true });
        for (int gap = 0; gap < 2; gap++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.RowHeight, Is.EqualTo(gap == 0 ? 0 : 15));
            Assert.That(reader.FieldCount, Is.Zero);
        }

        Assert.Throws<XmlException>(() => reader.Read());
    }

    [TestCase(false)]
    [TestCase(true)]
    public void ColumnBoundsFollowGrowingSinglePassRowsAndGaps(bool singlePass)
    {
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(XmlWorkbook("""<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="C3"><v>3</v></c></row>""")),
            new ExcelReaderConfiguration { SinglePassMode = singlePass });

        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.FieldCount, Is.EqualTo(singlePass ? 1 : 3));
            Assert.That(reader.GetDouble(0), Is.EqualTo(1));
            ExcelTestBase.AssertColumnAccessorsRejectInvalidIndex(reader);

            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.FieldCount, Is.EqualTo(singlePass ? 1 : 3));
            Assert.That(reader.IsDBNull(0), Is.True);
            ExcelTestBase.AssertColumnAccessorsRejectInvalidIndex(reader);

            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.FieldCount, Is.EqualTo(3));
            Assert.That(reader.GetDouble(2), Is.EqualTo(3));
            Assert.That(reader.GetColumnWidth(2), Is.EqualTo(8.43));
            ExcelTestBase.AssertColumnAccessorsRejectInvalidIndex(reader);
            Assert.That(reader.Read(), Is.False);
            Assert.That(reader.FieldCount, Is.EqualTo(3));
            Assert.That(reader.GetColumnWidth(2), Is.EqualTo(8.43));
            ExcelTestBase.AssertCellAccessorsRequireRow(reader);
            reader.Reset();
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public void ReusedCurrentRowClearsDenseValuesBeforeSparseAndMissingRows(bool singlePass)
    {
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(XmlWorkbook("""
                <row><c t="inlineStr"><is><t>owned</t></is></c><c><v>2</v></c><c><v>3</v></c></row>
                <row r="3"><c r="C3"><v>4</v></c></row><row/>
                """)),
            new ExcelReaderConfiguration { SinglePassMode = singlePass });
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            string owned = reader.GetString(0);
            var values = new object[3];
            Assert.That(reader.GetValues(values), Is.EqualTo(3));
            Assert.That(reader.Read(), Is.True);
            Assert.That(Enumerable.Range(0, 3).All(reader.IsDBNull), Is.True);
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.IsDBNull(0), Is.True);
            Assert.That(reader.IsDBNull(1), Is.True);
            Assert.That(reader.GetDouble(2), Is.EqualTo(4));
            Assert.That(reader.Read(), Is.True);
            Assert.That(Enumerable.Range(0, 3).All(reader.IsDBNull), Is.True);
            Assert.That(reader.Read(), Is.False);
            Assert.That(reader.Read(), Is.False);
            Assert.That(owned, Is.EqualTo("owned"));
            Assert.That(values, Is.EqualTo(new object[] { "owned", 2D, 3D }));
            reader.Reset();
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public void EmptyXmlSheetCompletesWithoutPhantomRows(bool singlePass)
    {
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(XmlWorkbook(string.Empty)),
            new ExcelReaderConfiguration { SinglePassMode = singlePass });
        Assert.That(reader.Read(), Is.False);
        Assert.That(reader.Read(), Is.False);
        reader.Reset();
        Assert.That(reader.Read(), Is.False);
    }

    [TestCase(false)]
    [TestCase(true)]
    public void BinaryCallbacksOwnLongStringsAndPreserveTypedCells(bool singlePass)
    {
        string first = new('\u03BB', 2000);
        string second = new('\u03A9', 2000);
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(BinaryWorkbook(first, second)),
            new ExcelReaderConfiguration { SinglePassMode = singlePass });
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.RowHeight, Is.EqualTo(24));
            Assert.That(reader.FieldCount, Is.EqualTo(9));
            Assert.That(reader.IsDBNull(0), Is.True);
            Assert.That(reader.GetDouble(1), Is.EqualTo(42));
            Assert.That(reader.GetBoolean(2), Is.True);
            Assert.That(reader.GetDouble(3), Is.EqualTo(1.25));
            string owned = reader.GetString(4);
            Assert.That(owned, Is.EqualTo(first));
            Assert.That(reader.GetString(5), Is.EqualTo("shared"));
            Assert.That(reader.IsDBNull(6), Is.True);
            Assert.That(reader.GetCellError(6), Is.EqualTo(CellError.DIV0));
            Assert.That(reader.GetString(7), Is.EqualTo("cached"));
            Assert.That(reader.GetString(8), Is.EqualTo("rich"));
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.IsDBNull(0), Is.True);
            Assert.That(reader.RowHeight, Is.EqualTo(15));
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.RowHeight, Is.Zero);
            Assert.That(reader.GetString(4), Is.EqualTo(second));
            Assert.That(reader.Read(), Is.False);
            Assert.That(owned, Is.EqualTo(first));
            reader.Reset();
        }
    }

    [Test]
    public void BinaryMalformedLongStringCanBeResetAfterDecodeFailure()
    {
        using var reader = ExcelReaderFactory.CreateReader(
            new MemoryStream(BinaryWorkbook(new string('a', 2000), new string('b', 2000), malformedSecond: true)),
            new ExcelReaderConfiguration { SinglePassMode = true });
        Assert.That(reader.Read(), Is.True);
        string owned = reader.GetString(4);
        Assert.That(reader.Read(), Is.True);
        Assert.Throws<ExcelReaderException>(() => reader.Read());
        reader.Reset();
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetString(4), Is.EqualTo(owned));
    }

    [Test]
    public void StrayMalformedBinaryCellsAreNotSilentlySkipped()
    {
        using var stream = new MemoryStream(BinaryWorkbook(
            new string('a', 2000), new string('b', 2000), malformedSecond: true, omitSheetDataBegin: true));
        Assert.Throws<ExcelReaderException>(() => ExcelReaderFactory.CreateReader(
            stream, new ExcelReaderConfiguration { SinglePassMode = true, LeaveOpen = true }));
        Assert.That(stream.CanRead, Is.True);
    }

    [TestCase(0x99, 0)]
    [TestCase(0x9C, 11)]
    [TestCase(0x9E, 27)]
    public void BinaryWorkbookRejectsShortRecordsAfterLongRecord(int id, int length)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, (uint)id, data => data.Write(new byte[length]));
        });
        using var reader = new BiffWorkbookReader(stream, new Dictionary<string, string>());
        Assert.Throws(id == 0x99 ? typeof(IndexOutOfRangeException) : typeof(ArgumentOutOfRangeException), () => reader.Load(new PartSink()));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void BinaryStylesRejectShortRecordAndOverflowingString(bool numberFormat)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, numberFormat ? 0x267u : 0x269u, _ => { });
            Record(writer, numberFormat ? 0x2Cu : 0x2Fu, data =>
            {
                if (numberFormat)
                {
                    data.Write((ushort)1);
                    data.Write(0x80000000u);
                }
                else
                {
                    data.Write(new byte[13]);
                }
            });
        });
        using var reader = new BiffStylesReader(stream);
        Assert.Throws(numberFormat ? typeof(ExcelReaderException) : typeof(IndexOutOfRangeException), () => reader.Load(new PartSink()));
    }

    [TestCase(false, 0x93, 22)]
    [TestCase(true, 0x93, 22)]
    [TestCase(false, 0x94, 15)]
    [TestCase(true, 0x94, 15)]
    [TestCase(false, 0x1E5, 8)]
    [TestCase(true, 0x1E5, 8)]
    [TestCase(false, 0x3C, 16)]
    [TestCase(true, 0x3C, 16)]
    [TestCase(false, 0x1DF, 1)]
    [TestCase(true, 0x1DF, 1)]
    [TestCase(false, 176, 15)]
    [TestCase(true, 176, 15)]
    [TestCase(false, 0, 11)]
    [TestCase(true, 0, 11)]
    public void BinaryWorksheetRejectsShortMetadataAndRows(bool scan, int id, int length)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            if (id == 0)
                Record(writer, 0x91, _ => { });
            Record(writer, (uint)id, data => data.Write(new byte[length]));
        });
        using var reader = new BiffWorksheetReader(stream, scan ? WorksheetReadMode.Scan : WorksheetReadMode.Materialize, new CommonWorkbook());
        var handler = new CallbackRecorder([]);
        Assert.Throws(id is 0x1E5 or 0x3C or 0 ? typeof(IndexOutOfRangeException) : typeof(ArgumentOutOfRangeException), () =>
        {
            while (reader.Consume(ref handler) == WorksheetReadStatus.Paused)
            {
            }
        });
    }

    [TestCase(1, 7)]
    [TestCase(2, 11)]
    [TestCase(3, 8)]
    [TestCase(4, 8)]
    [TestCase(5, 15)]
    [TestCase(6, 11)]
    [TestCase(7, 11)]
    [TestCase(8, 11)]
    [TestCase(9, 15)]
    [TestCase(10, 8)]
    [TestCase(11, 8)]
    [TestCase(0x3E, 12)]
    public void BinaryWorksheetRejectsShortCells(int id, int length)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, 0x91, _ => { });
            Record(writer, 0, data => RowHeader(data, 0, 0));
            Record(writer, (uint)id, data => data.Write(new byte[length]));
        });
        using var reader = new BiffWorksheetReader(stream, WorksheetReadMode.Materialize, new CommonWorkbook());
        var handler = new CallbackRecorder([]);
        Assert.Throws(id is 3 or 4 or 10 or 11 ? typeof(IndexOutOfRangeException) : typeof(ArgumentOutOfRangeException), () =>
        {
            while (reader.Consume(ref handler) == WorksheetReadStatus.Paused)
            {
            }
        });
    }

    [TestCase(2)]
    [TestCase(5)]
    [TestCase(6)]
    [TestCase(7)]
    [TestCase(0x3E)]
    public void BinaryWorksheetScanRejectsShortCellCoordinates(int id)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, 0x91, _ => { });
            Record(writer, (uint)id, data => data.Write(new byte[3]));
        });
        using var reader = new BiffWorksheetReader(stream, WorksheetReadMode.Scan, new CommonWorkbook());
        var handler = new CallbackRecorder([]);
        Assert.Throws<ArgumentOutOfRangeException>(() =>
        {
            while (reader.Consume(ref handler) == WorksheetReadStatus.Paused)
            {
            }
        });
    }

    [TestCase(false)]
    [TestCase(true)]
    public void BinaryWorksheetRetainsPendingRecordLengthAfterRowEndPause(bool scan)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x91, _ => { });
            Record(writer, 0, data => RowHeader(data, 0, 0));
            Record(writer, 0, data => data.Write(1));
        });
        using var reader = new BiffWorksheetReader(stream, scan ? WorksheetReadMode.Scan : WorksheetReadMode.Materialize, new CommonWorkbook());
        var handler = default(RowEndPauseHandler);
        Assert.That(reader.Consume(ref handler), Is.EqualTo(WorksheetReadStatus.Paused));
        Assert.Throws<IndexOutOfRangeException>(() => reader.Consume(ref handler));
    }

    [TestCase(0u)]
    [TestCase(0x80000000u)]
    [TestCase(uint.MaxValue)]
    public void BinaryWorksheetChecksStringLengthWithoutOverflow(uint count)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, 6, data =>
            {
                data.Write(0);
                data.Write(0);
                data.Write(count);
            });
        });
        using var reader = new BiffWorksheetReader(stream, WorksheetReadMode.Materialize, new CommonWorkbook());
        var handler = new CallbackRecorder([]);
        if (count == 0)
            Assert.That(reader.Consume(ref handler), Is.EqualTo(WorksheetReadStatus.EndOfInput));
        else
            Assert.Throws<ExcelReaderException>(() => reader.Consume(ref handler));
    }

    [TestCase(1, false)]
    [TestCase(2, true)]
    public void BinaryWorksheetStringRequiresAllUtf16Bytes(int byteCount, bool valid)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, 0x91, _ => { });
            Record(writer, 0, data => RowHeader(data, 0, 0));
            Cell(writer, 6, 0, data =>
            {
                data.Write(1);
                data.Write(new byte[byteCount]);
            });
        });
        using var reader = new BiffWorksheetReader(stream, WorksheetReadMode.Materialize, new CommonWorkbook());
        var handler = default(RowEndPauseHandler);
        if (valid)
            Assert.That(reader.Consume(ref handler), Is.EqualTo(WorksheetReadStatus.Paused));
        else
            Assert.Throws<ExcelReaderException>(() => reader.Consume(ref handler));
    }

    [TestCase(1u)]
    [TestCase(0x80000000u)]
    [TestCase(uint.MaxValue)]
    public void BinaryWorkbookRejectsSheetNameBeyondRecord(uint count)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, 0x9C, data =>
            {
                data.Write(0);
                data.Write(1);
                data.Write(uint.MaxValue);
                data.Write(count);
            });
        });
        using var reader = new BiffWorkbookReader(stream, new Dictionary<string, string>());
        Assert.Throws<ExcelReaderException>(() => reader.Load(new PartSink()));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void BinaryCommentAndHyperlinkStringsRejectOverflow(bool comment)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            if (comment)
            {
                Record(writer, 0x274, _ => { });
                Record(writer, 0x276, _ => { });
                Record(writer, 0x278, data => data.Write(0x80000000u));
            }
            else
            {
                Record(writer, 494, data =>
                {
                    data.Write(new byte[16]);
                    data.Write(uint.MaxValue);
                    data.Write(0x80000000u);
                });
            }
        });
        if (comment)
        {
            using var reader = new BiffCommentsReader(stream);
            Assert.That(Assert.Throws<ExcelReaderException>(() => reader.Load())!.Message, Is.EqualTo("Invalid binary comment record."));
        }
        else
        {
            using var reader = new BiffHyperlinksReader(stream, new Dictionary<string, string>());
            Assert.That(Assert.Throws<ExcelReaderException>(() => reader.Load())!.Message, Is.EqualTo("Invalid binary hyperlink record."));
        }
    }

    [TestCase(true, 0)]
    [TestCase(true, 3)]
    [TestCase(false, 0)]
    [TestCase(false, 3)]
    public void BinaryMetadataRejectsTruncatedStringLengths(bool comment, int byteCount)
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            if (comment)
            {
                Record(writer, 0x274, _ => { });
                Record(writer, 0x276, _ => { });
                Record(writer, 0x278, data => data.Write(new byte[byteCount]));
            }
            else
            {
                Record(writer, 494, data =>
                {
                    data.Write(new byte[16]);
                    data.Write(new byte[byteCount]);
                });
            }
        });

        if (comment)
        {
            using var reader = new BiffCommentsReader(stream);
            Assert.Throws<ArgumentOutOfRangeException>(() => reader.Load());
        }
        else
        {
            using var reader = new BiffHyperlinksReader(stream, new Dictionary<string, string>());
            Assert.Throws<ArgumentOutOfRangeException>(() => reader.Load());
        }
    }

    [Test]
    public void BinaryHyperlinkRejectsTruncatedRange()
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, 494, data => data.Write(new byte[15]));
        });
        using var reader = new BiffHyperlinksReader(stream, new Dictionary<string, string>());
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.Load());
    }

    [Test]
    public void BinaryCommentRejectsTruncatedRunCount()
    {
        using var stream = BinaryRecords(writer =>
        {
            Record(writer, 0x7F, data => data.Write(new byte[64]));
            Record(writer, 0x274, _ => { });
            Record(writer, 0x276, _ => { });
            Record(writer, 0x278, data => data.Write(0));
            Record(writer, 0x277, _ => { });
            Record(writer, 0x279, _ => { });
            Record(writer, 0x27B, data => data.Write(new byte[36]));
            Record(writer, 0x27D, data =>
            {
                data.Write((byte)1);
                data.Write(1);
                data.Write((ushort)'A');
                data.Write((ushort)0);
            });
        });
        using var reader = new BiffCommentsReader(stream);
        Assert.Throws<ArgumentOutOfRangeException>(() => reader.Load());
    }

    internal static byte[] OrderingWorkbook(string format, OrderingRow[] rows, bool strict = false)
    {
        if (format == "xlsx")
        {
            var xml = new StringBuilder();
            foreach (var row in rows)
            {
                xml.Append(FormattableString.Invariant($"<row r=\"{row.Index + 1}\" ht=\"{row.Height}\" hidden=\"{(row.Hidden ? 1 : 0)}\">"));
                if (row.Value is { } value)
                    xml.Append(FormattableString.Invariant($"<c r=\"{(char)('A' + row.Column)}{row.Index + 1}\"><v>{value}</v></c>"));
                xml.Append("</row>");
            }

            return XmlWorkbook(xml.ToString(), strict);
        }

        using var buffer = new MemoryStream();
        byte[] data = BinaryWorkbook("first", "second");
        buffer.Write(data, 0, data.Length);
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            archive.GetEntry("xl/worksheets/sheet1.bin")!.Delete();
            using var writer = new BinaryWriter(archive.CreateEntry("xl/worksheets/sheet1.bin").Open());
            Record(writer, 0x91, _ => { });
            foreach (var row in rows)
            {
                Record(writer, 0, header =>
                {
                    header.Write(row.Index);
                    header.Write(0);
                    header.Write((ushort)(row.Height * 20));
                    header.Write((byte)0);
                    header.Write((byte)(0b100000 | (row.Hidden ? 0b10000 : 0)));
                });
                if (row.Value is { } value)
                    Cell(writer, 5, row.Column, cell => cell.Write(value));
            }

            Record(writer, 0x92, _ => { });
        }

        return buffer.ToArray();
    }

    private static List<string> ReadCallbacks(IWorksheetReader reader)
    {
        using (reader)
        {
            List<string> events = [];
            var handler = new CallbackRecorder(events);
            int pauses = 0;
            WorksheetReadStatus status;
            do
            {
                status = reader.Consume(ref handler);
                if (status == WorksheetReadStatus.Paused)
                    pauses++;
            }
            while (status == WorksheetReadStatus.Paused);

            Assert.That(status, Is.EqualTo(WorksheetReadStatus.EndOfInput));
            Assert.That(reader.Consume(ref handler), Is.EqualTo(WorksheetReadStatus.EndOfInput));
            Assert.That(pauses, Is.EqualTo(events.Count));
            return events;
        }
    }

    private static IWorksheetReader CreateXmlCallbackReader(bool preparing)
    {
        const string xml = """
            <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
              <sheetPr codeName="Code"/>
              <sheetFormatPr defaultRowHeight="18"/>
              <dimension ref="A1:B3"/>
              <cols><col min="1" max="2" width="12" customWidth="1"/></cols>
              <mergeCells><mergeCell ref="A1:B1"/></mergeCells>
              <headerFooter><oddHeader>Header</oddHeader></headerFooter>
              <sheetData>
                <row r="1"><c><v>11</v></c><c><v>12</v></c></row>
                <row r="3"><c r="B3"><v>13</v></c></row>
              </sheetData>
            </worksheet>
            """;
        return new XmlWorksheetReader(XmlReader.Create(new StringReader(xml)), preparing ? WorksheetReadMode.Scan : WorksheetReadMode.Materialize, new CommonWorkbook());
    }

    private static IWorksheetReader CreateXlsbCallbackReader(bool preparing)
    {
        using var buffer = new MemoryStream();
        using (var writer = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true))
        {
            Record(writer, 0x94, data =>
            {
                data.Write(0);
                data.Write(3);
                data.Write(0);
                data.Write(2);
            });
            Record(writer, 0x3C, data =>
            {
                data.Write(0);
                data.Write(1);
                data.Write(12 * 256);
                data.Write(0);
                data.Write((byte)0);
            });
            Record(writer, 176, data =>
            {
                data.Write(0);
                data.Write(0);
                data.Write(0);
                data.Write(1);
            });
            Record(writer, 0x91, _ => { });
            Record(writer, 0, data => RowHeader(data, 0, 0));
            Cell(writer, 2, 0, data => data.Write(11.0));
            Cell(writer, 2, 1, data => data.Write(12.0));
            Record(writer, 0, data => RowHeader(data, 2, 0));
            Cell(writer, 2, 1, data => data.Write(13.0));
            Record(writer, 0x92, _ => { });
        }

        return new BiffWorksheetReader(new MemoryStream(buffer.ToArray()), preparing ? WorksheetReadMode.Scan : WorksheetReadMode.Materialize, new CommonWorkbook());
    }

    private static byte[] XmlWorkbook(string rows, bool strict = false, string properties = "")
    {
        using var buffer = new MemoryStream();
        byte[] data = AllocationTestWorkbook.CreateXlsx([], false);
        buffer.Write(data, 0, data.Length);
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true))
        {
            archive.GetEntry("xl/worksheets/sheet1.xml")!.Delete();
            string ns = strict ? "http://purl.oclc.org/ooxml/spreadsheetml/main" : "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            WriteEntry(archive, "xl/worksheets/sheet1.xml", "<worksheet xmlns=\"" + ns + "\">" + properties + "<sheetData>" + rows + "</sheetData></worksheet>");
        }

        return buffer.ToArray();
    }

    private static byte[] XlsWorkbook(bool overlapping)
    {
        using var buffer = new MemoryStream();
        using var writer = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true);
        XlsRecord(writer, 0x809, data =>
        {
            data.Write((ushort)0x600);
            data.Write((ushort)0x10);
            data.Write(new byte[12]);
        });
        for (int row = 0; row < 40; row++)
        {
            XlsRecord(writer, 0x208, data =>
            {
                data.Write((ushort)row);
                data.Write((ushort)0);
                data.Write((ushort)2);
                data.Write((ushort)(row == 1 ? 480 : 255));
                data.Write(0);
                data.Write(0);
            });
        }

        int[] order = overlapping ? [0, 33, .. Enumerable.Range(1, 32), .. Enumerable.Range(34, 6)] : [.. Enumerable.Range(0, 40)];
        foreach (int row in order)
        {
            if (row == 1)
            {
                XlsRecord(writer, 0xbd, data =>
                {
                    data.Write((ushort)row);
                    data.Write((ushort)0);
                    for (int number = 7; number <= 8; number++)
                    {
                        data.Write((ushort)0);
                        data.Write((number << 2) | 2);
                    }

                    data.Write((ushort)1);
                });
            }
            else
            {
                XlsRecord(writer, row == 2 ? (ushort)6 : row == 10 ? (ushort)0x205 : (ushort)0x203, data =>
                {
                    data.Write((ushort)row);
                    data.Write((ushort)0);
                    data.Write((ushort)0);
                    if (row == 2)
                        data.Write(new byte[] { 0, 0, 0, 0, 0, 0, 255, 255 });
                    else if (row == 10)
                        data.Write(new byte[] { (byte)CellError.DIV0, 1 });
                    else
                        data.Write(row + 0.25);
                });
                if (row == 2)
                {
                    XlsRecord(writer, 0x207, data =>
                    {
                        const string value = "cached \u03bb";
                        data.Write((ushort)value.Length);
                        data.Write((byte)1);
                        data.Write(Encoding.Unicode.GetBytes(value));
                    });
                }
            }
        }

        XlsRecord(writer, 0xa, _ => { });
        return buffer.ToArray();
    }

    private static void XlsRecord(BinaryWriter writer, ushort id, Action<BinaryWriter> value)
    {
        using var buffer = new MemoryStream();
        using (var data = new BinaryWriter(buffer, Encoding.Unicode, leaveOpen: true))
            value(data);
        writer.Write(id);
        writer.Write((ushort)buffer.Length);
        writer.Write(buffer.ToArray());
    }

    private static byte[] BinaryWorkbook(string first, string second, bool malformedSecond = false, bool omitSheetDataBegin = false, bool reverseRows = false)
    {
        using var buffer = new MemoryStream();
        using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            const string relationships = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="sheet1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.bin"/>
                  <Relationship Id="sst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.bin"/>
                </Relationships>
                """;
            WriteEntry(archive, "xl/_rels/workbook.bin.rels", relationships);
            using (var writer = new BinaryWriter(archive.CreateEntry("xl/workbook.bin").Open()))
            {
                Record(writer, 0x83, _ => { });
                Record(writer, 0x9C, data =>
                {
                    data.Write(0);
                    data.Write(1);
                    WideString(data, "sheet1");
                    WideString(data, "Sheet1");
                });
                Record(writer, 0x84, _ => { });
            }

            using (var writer = new BinaryWriter(archive.CreateEntry("xl/sharedStrings.bin").Open()))
            {
                Record(writer, 0x9F, data =>
                {
                    data.Write(1);
                    data.Write(1);
                });
                Record(writer, 0x13, data =>
                {
                    data.Write((byte)0);
                    WideString(data, "shared");
                });
                Record(writer, 0xA0, _ => { });
            }

            using (var writer = new BinaryWriter(archive.CreateEntry("xl/worksheets/sheet1.bin").Open()))
            {
                if (!omitSheetDataBegin)
                    Record(writer, 0x91, _ => { });
                Record(writer, 0, data => RowHeader(data, reverseRows ? 2 : 0, 0b100000));
                Cell(writer, 1, 0, _ => { });
                Cell(writer, 2, 1, data => data.Write((42 << 2) | 2));
                Cell(writer, 4, 2, data => data.Write((byte)1));
                Cell(writer, 5, 3, data => data.Write(1.25));
                Cell(writer, 6, 4, data => WideString(data, first));
                Cell(writer, 7, 5, data => data.Write(0));
                Cell(writer, 0x0B, 6, data => data.Write((byte)CellError.DIV0));
                Cell(writer, 8, 7, data => WideString(data, "cached"));
                Cell(writer, 0x3E, 8, data =>
                {
                    data.Write((byte)0);
                    WideString(data, "rich");
                });
                Record(writer, 0, data => RowHeader(data, reverseRows ? 0 : 2, 0b110000));
                Cell(writer, 6, 4, data =>
                {
                    data.Write(malformedSecond ? int.MaxValue : second.Length);
                    data.Write(Encoding.Unicode.GetBytes(second));
                });
                Record(writer, 0x92, _ => { });
            }
        }

        return buffer.ToArray();
    }

    private static void RowHeader(BinaryWriter writer, int index, byte flags)
    {
        writer.Write(index);
        writer.Write(0);
        writer.Write((ushort)480);
        writer.Write((byte)0);
        writer.Write(flags);
    }

    private static void WideString(BinaryWriter writer, string value)
    {
        writer.Write(value.Length);
        writer.Write(Encoding.Unicode.GetBytes(value));
    }

    private static void Cell(BinaryWriter writer, uint id, int column, Action<BinaryWriter> value) =>
        Record(writer, id, data =>
        {
            data.Write(column);
            data.Write(0);
            value(data);
        });

    private static void Record(BinaryWriter writer, uint id, Action<BinaryWriter> value)
    {
        using var buffer = new MemoryStream();
        using (var data = new BinaryWriter(buffer, Encoding.UTF8, leaveOpen: true))
            value(data);
        Variable(writer, id);
        Variable(writer, (uint)buffer.Length);
        writer.Write(buffer.ToArray());
    }

    private static void Variable(BinaryWriter writer, uint value)
    {
        while (value >= 128)
        {
            writer.Write((byte)((value & 127) | 128));
            value >>= 7;
        }

        writer.Write((byte)value);
    }

    private static void WriteEntry(ZipArchive archive, string name, string text)
    {
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(text);
    }

    private static MemoryStream BinaryRecords(Action<BinaryWriter> write)
    {
        using var output = new MemoryStream();
        using (var writer = new BinaryWriter(output, Encoding.UTF8, leaveOpen: true))
            write(writer);
        return new MemoryStream(output.ToArray());
    }

    internal readonly struct OrderingRow(int index, int column, double? value, double height, bool hidden)
    {
        public int Index { get; } = index;

        public int Column { get; } = column;

        public double? Value { get; } = value;

        public double Height { get; } = height;

        public bool Hidden { get; } = hidden;
    }

    private struct RowEndPauseHandler : IWorksheetHandler
    {
        public WorksheetReadControl OnDimension(CellRange range) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnCodeName(string codeName) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnDefaultRowHeight(double? height) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnColumn(Column column) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnMergeCell(CellRange range) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnHeaderFooter(HeaderFooter headerFooter) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnSheetDataBegin() => WorksheetReadControl.Continue;

        public WorksheetReadControl OnScanResult(int maxRowIndex, int maxColumnIndex) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnRow(int index, bool hidden, double? height) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnCell(in ExcelDataReader.Core.Cell cell) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnRowEnd() => WorksheetReadControl.Pause;
    }

    private struct CallbackRecorder(List<string> events) : IWorksheetHandler
    {
        private int _rowIndex;

        public WorksheetReadControl OnDimension(CellRange range) => Add("dimension");

        public WorksheetReadControl OnCodeName(string codeName) => Add("code");

        public WorksheetReadControl OnDefaultRowHeight(double? height) => Add("height");

        public WorksheetReadControl OnColumn(Column column) => Add("column");

        public WorksheetReadControl OnMergeCell(CellRange range) => Add("merge");

        public WorksheetReadControl OnHeaderFooter(HeaderFooter headerFooter) => Add("header");

        public WorksheetReadControl OnSheetDataBegin() => Add("begin");

        public WorksheetReadControl OnScanResult(int maxRowIndex, int maxColumnIndex) => Add("scan");

        public WorksheetReadControl OnRow(int index, bool hidden, double? height)
        {
            _rowIndex = index;
            return Add($"row:{index}");
        }

        public WorksheetReadControl OnCell(in ExcelDataReader.Core.Cell cell) =>
            Add($"cell:{_rowIndex}:{cell.ColumnIndex}");

        public WorksheetReadControl OnRowEnd() => WorksheetReadControl.Continue;

        private WorksheetReadControl Add(string value)
        {
            events.Add(value);
            return WorksheetReadControl.Pause;
        }
    }

    private struct ThrowingCallbackHandler : IWorksheetHandler
    {
        public WorksheetReadControl OnDimension(CellRange range) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnCodeName(string codeName) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnDefaultRowHeight(double? height) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnColumn(Column column) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnMergeCell(CellRange range) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnHeaderFooter(HeaderFooter headerFooter) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnSheetDataBegin() => WorksheetReadControl.Continue;

        public WorksheetReadControl OnScanResult(int maxRowIndex, int maxColumnIndex) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnRow(int index, bool hidden, double? height) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnCell(in ExcelDataReader.Core.Cell cell) =>
            throw new InvalidOperationException("Test callback failure.");

        public WorksheetReadControl OnRowEnd() => WorksheetReadControl.Continue;
    }

    private sealed class PartSink : IWorkbookPartSink, IStylesPartSink
    {
        public void SetDate1904(bool date1904)
        {
        }

        public void AddSheet(SheetRecord sheet)
        {
        }

        public void SetActiveSheet(int activeSheet)
        {
        }

        public void AddExtendedFormat(ExtendedFormat format)
        {
        }

        public void AddCellStyleExtendedFormat(ExtendedFormat format)
        {
        }

        public void AddNumberFormat(int formatIndexInFile, string formatString)
        {
        }
    }
}