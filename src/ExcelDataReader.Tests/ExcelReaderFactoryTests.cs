using System.Globalization;

namespace ExcelDataReader.Tests;

[TestFixture]
public class ExcelReaderFactoryTests
{
    [TestCase(false)]
    [TestCase(true)]
    public void ReadAtLeastAccumulatesShortReadsAndHandlesEof(bool throwOnEndOfStream)
    {
        using var stream = new ShortReadStream(new byte[] { 1, 2, 3 }, 1);
        var buffer = new byte[6];
        Assert.That(stream.ReadAtLeast(buffer, 1, 4, 2, throwOnEndOfStream), Is.EqualTo(2));
        Assert.That(buffer, Is.EqualTo(new byte[] { 0, 1, 2, 0, 0, 0 }));
        if (throwOnEndOfStream)
        {
            Assert.Throws<EndOfStreamException>(() => stream.ReadAtLeast(buffer, 1, 4, 2));
        }
        else
        {
            Assert.That(stream.ReadAtLeast(buffer, 1, 4, 2, throwOnEndOfStream: false), Is.EqualTo(1));
        }
    }

    [Test]
    public void ReadAtLeastValidatesMinimumAndDoesNotReadForZero()
    {
        using var stream = new ShortReadStream(new byte[] { 1, 2, 3 }, 1);
        var buffer = new byte[4];
        Assert.Throws<ArgumentOutOfRangeException>(() => stream.ReadAtLeast(buffer, 1, 2, -1));
        Assert.Throws<ArgumentOutOfRangeException>(() => stream.ReadAtLeast(buffer, 1, 2, 3));
        Assert.That(stream.ReadAtLeast(buffer, 1, 2, 0), Is.Zero);
        Assert.That(stream.Position, Is.Zero);
    }

    [Test]
    public void ReadAtLeastValidatesBufferRangeBeforeReading()
    {
        using var stream = new ShortReadStream([1, 2, 3], 1);
        var buffer = new byte[4];
        Assert.That(Assert.Throws<ArgumentNullException>(() => _ = stream.ReadAtLeast(null!, 0, 0, 0))!.ParamName, Is.EqualTo("buffer"));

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
            var exception = Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.ReadAtLeast(buffer, range.Offset, range.Count, 0));
            Assert.That(exception!.ParamName, Is.EqualTo(range.ParamName));
        }

        Assert.That(Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.ReadAtLeast(buffer, 0, 2, -1))!.ParamName, Is.EqualTo("minimumBytes"));
        Assert.That(Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.ReadAtLeast(buffer, 0, 2, 3))!.ParamName, Is.EqualTo("minimumBytes"));
        Assert.That(stream.ReadAtLeast(buffer, buffer.Length, 0, 0), Is.Zero);
        Assert.That(stream.Position, Is.Zero);
        Assert.That(stream.ReadAtLeast(buffer, 1, 2, 2), Is.EqualTo(2));
        Assert.That(buffer, Is.EqualTo(new byte[] { 0, 1, 2, 0 }));
    }

    [Test]
    public void ReadAtLeastUsesStandardMinimumBytesMessages()
    {
        var oldUiCulture = CultureInfo.CurrentUICulture;
        try
        {
            CultureInfo.CurrentUICulture = CultureInfo.GetCultureInfo("en-US");
            using var stream = new MemoryStream();
            var buffer = new byte[2];
            var negative = Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.ReadAtLeast(buffer, 0, 2, -1));
            var tooLarge = Assert.Throws<ArgumentOutOfRangeException>(() => _ = stream.ReadAtLeast(buffer, 0, 2, 3));
            Assert.That(negative!.Message, Does.StartWith("Non-negative number required."));
            Assert.That(tooLarge!.Message, Does.StartWith("Must not be greater than the length of the buffer."));
        }
        finally
        {
            CultureInfo.CurrentUICulture = oldUiCulture;
        }
    }

    [TestCase(1)]
    [TestCase(7)]
    public void RawXlsAcceptsShortReads(int chunkSize)
    {
        using var data = new MemoryStream();
        using (var writer = new BinaryWriter(data, System.Text.Encoding.Unicode, leaveOpen: true))
        {
            writer.Write((ushort)0x809);
            writer.Write((ushort)16);
            writer.Write((ushort)0x600);
            writer.Write((ushort)0x10);
            writer.Write(new byte[12]);
            writer.Write((ushort)0x203);
            writer.Write((ushort)14);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write((ushort)0);
            writer.Write(42.0);
            writer.Write((ushort)0xA);
            writer.Write((ushort)0);
        }

        using var stream = new ShortReadStream(data.ToArray(), chunkSize);
        using var reader = ExcelReaderFactory.CreateReader(stream);
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(42));
        Assert.That(reader.Read(), Is.False);
    }

    [Test]
    public void XlsTransportHandlesShortReadsAndRejectsTruncation(
        [Values(1, 7, 1024)] int chunkSize,
        [Values(20, 1024, 3000)] int payloadLength,
        [Values(false, true)] bool truncated)
    {
        using var data = new MemoryStream();
        byte[] payload = Enumerable.Range(0, payloadLength).Select(i => (byte)i).ToArray();
        using (var writer = new BinaryWriter(data, System.Text.Encoding.Unicode, leaveOpen: true))
        {
            writer.Write((ushort)0xFF);
            writer.Write((ushort)1018);
            writer.Write(new byte[1018]);
            writer.Write((ushort)0xFF);
            writer.Write((ushort)payloadLength);
            writer.Write(payload);
        }

        byte[] bytes = data.ToArray();
        if (truncated)
            Array.Resize(ref bytes, bytes.Length - 1);
        using var source = new ShortReadStream(bytes, chunkSize);
        using var transport = new Core.BinaryFormat.XlsBiffStream(source);
        Assert.That(transport.ReadFrame(out _), Is.True);
        if (truncated)
        {
            Assert.Throws<EndOfStreamException>(() => transport.ReadFrame(out _));
        }
        else
        {
            Assert.That(transport.ReadFrame(out var frame), Is.True);
            Assert.That(frame.Bytes.Skip(4).Take(payloadLength), Is.EqualTo(payload));
            Assert.That(transport.ReadFrame(out _), Is.False);
        }
    }

    [Test]
    public void FactoriesRejectNullStreams(
        [Values("auto", "binary", "openxml", "csv")] string format,
        [Values(false, true)] bool leaveOpen)
    {
        var configuration = new ExcelReaderConfiguration { LeaveOpen = leaveOpen };
        var error = Assert.Throws<ArgumentNullException>(() =>
        {
            using var reader = format switch
            {
                "binary" => ExcelReaderFactory.CreateBinaryReader(null, configuration),
                "openxml" => ExcelReaderFactory.CreateOpenXmlReader(null, configuration),
                "csv" => ExcelReaderFactory.CreateCsvReader(null, configuration),
                _ => ExcelReaderFactory.CreateReader(null, configuration),
            };
        });
        Assert.That(error.ParamName, Is.EqualTo("fileStream"));
    }

    [TestCase("auto")]
    [TestCase("binary")]
    [TestCase("openxml")]
    public void FactoriesRejectShortUnrecognizedProbes(string format)
    {
        for (int length = 0; length < 8; length++)
        {
            using var stream = new ShortReadStream(new byte[length], 1);
            Assert.Throws<Exceptions.HeaderException>(
                () =>
                {
                    using var reader = format switch
                    {
                        "binary" => ExcelReaderFactory.CreateBinaryReader(stream),
                        "openxml" => ExcelReaderFactory.CreateOpenXmlReader(stream),
                        _ => ExcelReaderFactory.CreateReader(stream),
                    };
                },
                $"Length {length}");
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public void TruncatedBiffProbePreservesZeroPadding(bool useBinaryFactory)
    {
        using var stream = new ShortReadStream([0x09, 0, 0x04, 0, 0, 0, 0x10], 1);
        Assert.Throws<EndOfStreamException>(() =>
        {
            using var reader = useBinaryFactory
                ? ExcelReaderFactory.CreateBinaryReader(stream)
                : ExcelReaderFactory.CreateReader(stream);
        });
    }

    [TestCase("auto", "10x10.xls")]
    [TestCase("binary", "10x10.xls")]
    [TestCase("auto", "10x10.xlsx")]
    [TestCase("openxml", "10x10.xlsx")]
    public void FactoriesRecognizeProbesReadInChunks(string format, string file)
    {
        using var source = Configuration.GetTestWorkbook(file);
        using var data = new MemoryStream();
        source.CopyTo(data);
        using var stream = new ShortReadStream(data.ToArray(), 1);
        using var reader = format switch
        {
            "binary" => ExcelReaderFactory.CreateBinaryReader(stream),
            "openxml" => ExcelReaderFactory.CreateOpenXmlReader(stream),
            _ => ExcelReaderFactory.CreateReader(stream),
        };
        Assert.That(reader.Read(), Is.True);
    }

    [Test]
    public void SpreadsheetXmlProbePreservesStreamFailure()
    {
        using var stream = new ProbeFailureStream();

        Assert.That(
            Assert.Throws<IOException>(() => ExcelReaderFactory.CreateReader(stream, new ExcelReaderConfiguration { LeaveOpen = true })),
            Is.SameAs(stream.Failure));
    }

    [TestCase("not a spreadsheet")]
    [TestCase("<Workbook invalid=\"&broken;\">")]
    public void UnrecognizedOrMalformedXmlStillReportsHeaderFailure(string text)
    {
        using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(text));

        Assert.Throws<Exceptions.HeaderException>(() => ExcelReaderFactory.CreateReader(stream));
    }

    [TestCase("10x10.xls")]
    [TestCase("UnicodeChars.xls")]
    [TestCase("biff3.xls")]
    [TestCase("as3xls_BIFF2.xls")]
    public void ProbeXls(string name)
    {
        using IExcelDataReader excelReader = ExcelReaderFactory.CreateReader(Configuration.GetTestWorkbook(name));
        Assert.That(excelReader.GetType().Name, Is.EqualTo("ExcelBinaryReader"));
    }

    [TestCase("10x10.xlsx")]
    [TestCase("Open.xlsx")]
    [TestCase("Open.xlsb")]
    public void ProbeOpenXml(string name)
    {
        using IExcelDataReader excelReader = ExcelReaderFactory.CreateReader(Configuration.GetTestWorkbook(name));
        Assert.That(excelReader.GetType().Name, Is.EqualTo("ExcelOpenXmlReader"));
    }

    [TestCase("SpreadsheetXml2003.xml")]
    [TestCase("SpreadsheetXml2003_LeadingWhitespace.xml")]
    public void ProbeSpreadsheetXml(string name)
    {
        using IExcelDataReader excelReader = ExcelReaderFactory.CreateReader(Configuration.GetTestWorkbook(name));
        Assert.That(excelReader.GetType().Name, Is.EqualTo("ExcelSpreadsheetXmlReader"));
    }

    [Test]
    public void CreateReader_NonSeekableBinaryStream_Succeeds()
    {
        using var stream = Configuration.GetTestWorkbook("10x10.xls");
        using var nonSeekableStream = SeekErrorMemoryStream.CreateFromStream(stream);
        using IExcelDataReader excelReader = ExcelReaderFactory.CreateReader(nonSeekableStream);

        Assert.That(excelReader.GetType().Name, Is.EqualTo("ExcelBinaryReader"));
        Assert.That(excelReader.Read(), Is.True);
    }

    [Test]
    public void CreateBinaryReader_NonSeekableStream_Succeeds()
    {
        using var stream = Configuration.GetTestWorkbook("10x10.xls");
        using var nonSeekableStream = SeekErrorMemoryStream.CreateFromStream(stream);
        using IExcelDataReader excelReader = ExcelReaderFactory.CreateBinaryReader(nonSeekableStream);

        Assert.That(excelReader.Read(), Is.True);
    }

    [Test]
    public void CreateOpenXmlReader_NonSeekableStream_Succeeds()
    {
        using var stream = Configuration.GetTestWorkbook("10x10.xlsx");
        using var nonSeekableStream = SeekErrorMemoryStream.CreateFromStream(stream);
        using IExcelDataReader excelReader = ExcelReaderFactory.CreateOpenXmlReader(nonSeekableStream);

        Assert.That(excelReader.GetType().Name, Is.EqualTo("ExcelOpenXmlReader"));
        Assert.That(excelReader.Read(), Is.True);
    }

    [Test]
    public void CreateCsvReader_NonSeekableStream_Succeeds()
    {
        using var stream = Configuration.GetTestWorkbook(Path.Combine("csv", "MOCK_DATA.csv"));
        using var nonSeekableStream = SeekErrorMemoryStream.CreateFromStream(stream);
        using IExcelDataReader excelReader = ExcelReaderFactory.CreateCsvReader(nonSeekableStream);

        Assert.That(excelReader.Read(), Is.True);
    }

    [Test]
    public void CreateReader_NonSeekableCopyFailure_DisposesSourceWhenLeaveOpenFalse()
    {
        var stream = new ThrowOnReadNonSeekableStream();

        Assert.Throws<IOException>(() => ExcelReaderFactory.CreateReader(stream));
        Assert.That(stream.IsDisposed, Is.True);
    }

    [Test]
    public void CreateReader_NonSeekableCopyFailure_DoesNotDisposeSourceWhenLeaveOpenTrue()
    {
        var stream = new ThrowOnReadNonSeekableStream();

        Assert.Throws<IOException>(() => ExcelReaderFactory.CreateReader(stream, new ExcelReaderConfiguration { LeaveOpen = true }));
        Assert.That(stream.IsDisposed, Is.False);
        stream.Dispose();
    }

    private sealed class ShortReadStream(byte[] bytes, int chunkSize) : MemoryStream(bytes)
    {
        public override int Read(byte[] buffer, int offset, int count) => base.Read(buffer, offset, Math.Min(count, chunkSize));

#if NET8_0_OR_GREATER
        public override int Read(Span<byte> buffer) => base.Read(buffer[..Math.Min(buffer.Length, chunkSize)]);
#endif
    }

    private sealed class ProbeFailureStream : MemoryStream
    {
        private bool _initialRead;

        public ProbeFailureStream()
            : base(System.Text.Encoding.UTF8.GetBytes("<Workbook xmlns=\"urn:schemas-microsoft-com:office:spreadsheet\"/>"))
        {
        }

        public IOException Failure { get; } = new("Input failed during format detection.");

        public override int Read(byte[] buffer, int offset, int count)
        {
            if (_initialRead)
                throw Failure;
            _initialRead = true;
            return base.Read(buffer, offset, count);
        }

#if NET8_0_OR_GREATER
        public override int Read(Span<byte> buffer)
        {
            var bytes = new byte[buffer.Length];
            int count = Read(bytes, 0, bytes.Length);
            bytes.AsSpan(0, count).CopyTo(buffer);
            return count;
        }
#endif

        public override int ReadByte() => throw Failure;
    }

    private sealed class ThrowOnReadNonSeekableStream : Stream
    {
        public bool IsDisposed { get; private set; }

        public override bool CanRead => true;

        public override bool CanSeek => false;

        public override bool CanWrite => false;

        public override long Length => throw new NotSupportedException();

        public override long Position
        {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush()
        {
        }

        public override int Read(byte[] buffer, int offset, int count) => throw new IOException("Simulated read failure");

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing)
        {
            IsDisposed = true;
            base.Dispose(disposing);
        }
    }
}