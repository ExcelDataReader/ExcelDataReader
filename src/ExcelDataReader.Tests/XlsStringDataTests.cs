using System.Text;
using ExcelDataReader.Core;
using ExcelDataReader.Core.BinaryFormat;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Tests;

public class XlsStringDataTests
{
    [TestCase(true)]
    [TestCase(false)]
    public void CompressedUnicodeOwnsDecodedCharacters(bool shortCount)
    {
        byte[] characters = [0, 65, 128, 233, 255];
        int offset = shortCount ? 6 : 7;
        var bytes = new byte[offset + characters.Length];
        bytes[2] = (byte)(bytes.Length - 4);
        bytes[4] = (byte)characters.Length;
        Array.Copy(characters, 0, bytes, offset, characters.Length);

        var value = XlsStringData.Read(new BiffFrame(bytes, 4, bytes.Length - 4, 0), 0, shortCount, true);
        Array.Clear(bytes, 0, bytes.Length);

        Assert.That(value.GetValue(Encoding.Unicode), Is.EqualTo("\0A\u0080\u00e9\u00ff"));
    }

    [Test]
    public void CompressedUnicodeRejectsTruncatedCharacters()
    {
        byte[] bytes = [0, 0, 3, 0, 2, 0, 65];
        var exception = Assert.Throws<ExcelReaderException>(() => XlsStringData.Read(new BiffFrame(bytes, 4, bytes.Length - 4, 0), 0, true, true));
        Assert.That(exception!.Message, Is.EqualTo(Errors.ErrorBiffStringSize));
    }

    [Test]
    public void FrameRangePreservesValidation()
    {
        var frame = new BiffFrame([0, 0, 3, 0, 1, 2, 3], 4, 3, 0);
        Assert.DoesNotThrow(() => frame.EnsureRange(0, 3));

        var negativeOffset = Assert.Throws<ArgumentException>(() => frame.EnsureRange(-1, 1));
        var negativeCount = Assert.Throws<ArgumentException>(() => frame.EnsureRange(0, -1));
        var truncated = Assert.Throws<ExcelReaderException>(() => frame.EnsureRange(1, 3));
        Assert.Throws<ExcelReaderException>(() => frame.EnsureRange(int.MaxValue, int.MaxValue));
        Assert.Throws<ArgumentException>(() => frame.ReadUInt32(-1));
        Assert.Throws<ExcelReaderException>(() => frame.ReadInt64(int.MaxValue));
        Assert.That(negativeOffset!.Message, Is.EqualTo(Errors.ErrorBiffRecordSize));
        Assert.That(negativeCount!.Message, Is.EqualTo(Errors.ErrorBiffRecordSize));
        Assert.That(truncated!.Message, Is.EqualTo(Errors.ErrorBiffRecordSize));
    }

    [TestCase(0)]
    [TestCase(4)]
    public void FrameBoundsAreRelativeToPayload(int start)
    {
        byte[] buffer = [0x11, 0x22, 0x33, 0x44, 0x55, 0x66, 0x77, 0x88];
        var frame = new BiffFrame(buffer, start, 2, 0x20001);

        Assert.That(frame.Id, Is.EqualTo(0x20001));
        Assert.That(frame.Length, Is.EqualTo(2));
        Assert.That(frame.ReadUInt16(0), Is.EqualTo(buffer[start] | (buffer[start + 1] << 8)));
        Assert.Throws<ExcelReaderException>(() => frame.ReadByte(2));
        Assert.Throws<ExcelReaderException>(() => frame.ReadUInt16(1));
    }
}