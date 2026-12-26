using System.Text;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Core.BinaryFormat;

internal static class XlsFormulaStringReader
{
    public static string? ReadLegacy(XlsBiffStream stream, int version, Encoding encoding)
    {
        if (!TryReadStringFrame(stream, out var frame))
            return null;

        if (version is < 2 or > 5)
            throw new ArgumentException("Unexpected BIFF version " + version, nameof(version));
        return ReadLegacyString(stream, frame, version, encoding);
    }

    public static string? ReadBiff8(XlsBiffStream stream)
    {
        if (!TryReadStringFrame(stream, out var frame))
            return null;

        int characters = frame.ReadUInt16(0);
        if (characters == 0)
            return string.Empty;
        int byteCount = (frame.ReadByte(2) & 1) != 0 ? characters * 2 : characters;
        if (frame.Length >= 3 + byteCount)
            return XlsStringData.Read(frame, 0, false, true).DecodedValue!;

        var reader = new XlsSSTReader();
        var strings = new SharedStringTable();
        reader.ReadStrings(frame, 0, false, strings, 1);
        while (strings.Count == 0)
        {
            int position = stream.Position;
            if (!stream.ReadFrame(out frame))
                break;
            if (frame.XlsId != BIFFRECORDTYPE.CONTINUE)
            {
                stream.Position = position;
                break;
            }

            reader.ReadStrings(frame, 0, true, strings, 1);
        }

        reader.Flush(strings);
        if (strings.Count == 0)
            ThrowHelper.ThrowBiffStringSize();
        return strings[0];
    }

    private static bool TryReadStringFrame(XlsBiffStream stream, out BiffFrame frame)
    {
        if (!stream.ReadFrame(out frame))
            return false;

        // The first cell of an array formula, a data table or a shared formula has one more record before its text.
        if (frame.XlsId is BIFFRECORDTYPE.ARRAY or BIFFRECORDTYPE.TABLE or BIFFRECORDTYPE.SHAREDFMLA && !stream.ReadFrame(out frame))
            return false;
        return frame.XlsId is BIFFRECORDTYPE.STRING or BIFFRECORDTYPE.STRING_OLD;
    }

    private static string ReadLegacyString(XlsBiffStream stream, BiffFrame frame, int version, Encoding encoding)
    {
        int characters = version == 2 ? frame.ReadByte(0) : frame.ReadUInt16(0);
        int offset = version == 2 ? 1 : 2;
        int byteCount = characters * (Helpers.IsSingleByteEncoding(encoding) ? 1 : 2);
        int available = frame.Length - offset;
        if (available >= byteCount)
            return encoding.GetString(frame.Bytes, frame.Offset + offset, byteCount);

        var bytes = new byte[byteCount];
        Buffer.BlockCopy(frame.Bytes, frame.Offset + offset, bytes, 0, available);
        int copied = available;
        while (copied < byteCount)
        {
            int position = stream.Position;
            if (!stream.ReadFrame(out frame))
                break;
            if (frame.XlsId != BIFFRECORDTYPE.CONTINUE)
            {
                stream.Position = position;
                break;
            }

            int count = Math.Min(frame.Length, byteCount - copied);
            Buffer.BlockCopy(frame.Bytes, frame.Offset, bytes, copied, count);
            copied += count;
        }

        if (copied != byteCount)
            throw new ExcelReaderException(Errors.ErrorBiffRecordSize);
        return encoding.GetString(bytes, 0, byteCount);
    }
}