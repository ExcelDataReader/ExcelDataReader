using System.Text;

namespace ExcelDataReader.Core.BinaryFormat;

// Unicode is decoded immediately. Legacy character bytes are owned until a later
// CODEPAGE record supplies their encoding; no record header or borrowed data is retained.
internal sealed class XlsStringData
{
    private readonly byte[]? _characters;
    private readonly int _characterCount;

    public XlsStringData(string value) => DecodedValue = value;

    private XlsStringData(byte[] characters, int characterCount)
    {
        _characters = characters;
        _characterCount = characterCount;
    }

    public string? DecodedValue { get; }

    public static XlsStringData Read(BiffFrame frame, int offset, bool shortCount, bool unicode)
    {
        int count = shortCount ? frame.ReadByte(offset) : frame.ReadUInt16(offset);
        offset += shortCount ? 1 : 2;
        if (unicode)
        {
            if (count == 0)
                return new XlsStringData(string.Empty);

            bool multiByte = (frame.ReadByte(offset++) & 1) != 0;
            int byteCount = multiByte ? count * 2 : count;
            if (frame.Length - offset < byteCount)
                ThrowHelper.ThrowBiffStringSize();

            if (multiByte)
                return new XlsStringData(Encoding.Unicode.GetString(frame.Bytes, frame.Offset + offset, byteCount));

            return new XlsStringData(EncodingHelper.DecodeLatin1(frame.Bytes, frame.Offset + offset, count));
        }

        int available = Math.Min(count * 2, frame.Length - offset);
        var bytes = new byte[available];
        Buffer.BlockCopy(frame.Bytes, frame.Offset + offset, bytes, 0, available);
        return new XlsStringData(bytes, count);
    }

    public string GetValue(Encoding encoding) =>
        DecodedValue ?? encoding.GetString(_characters!, 0, _characterCount * (Helpers.IsSingleByteEncoding(encoding) ? 1 : 2));
}