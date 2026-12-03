using System.Text;

namespace ExcelDataReader.Core.OpenXmlFormat.BinaryFormat;

internal abstract class BiffReader(Stream stream) : IDisposable
{
    private BiffFrameBuffer _frameBuffer = new(512);

    private Stream Stream { get; } = stream ?? throw new ArgumentNullException(nameof(stream));

    public virtual void Dispose()
    {
        _frameBuffer.Clear();
        Stream.Dispose();
    }

    protected static string GetString(BiffFrame frame, int offset, uint length)
    {
        if (offset < 0 || offset > frame.Length || length > (frame.Length - offset) / 2)
            ThrowHelper.ThrowBiffStringSize();
        int byteLength = (int)(length * 2);
#if NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER
        return Encoding.Unicode.GetString(frame.Bytes.AsSpan(frame.Offset + offset, byteLength));
#else
        return Encoding.Unicode.GetString(frame.Bytes, frame.Offset + offset, byteLength);
#endif
    }

    protected static string? GetNullableString(BiffFrame frame, ref int offset)
    {
        var length = frame.ReadUInt32(offset);
        offset += 4;
        if (length == uint.MaxValue)
            return null;
        string result = GetString(frame, offset, length);
        offset += (int)length * 2;
        return result;
    }

    protected static double GetRkNumber(BiffFrame frame, int offset)
    {
        double result;

        byte flags = frame[offset];

        if ((flags & 0x02) != 0)
        {
            result = frame.ReadInt32(offset) >> 2;
        }
        else
        {
            result = BitConverter.Int64BitsToDouble((frame.ReadUInt32(offset) & -4) << 32);
        }

        if ((flags & 0x01) != 0)
        {
            result /= 100;
        }

        return result;
    }

    // The returned frame borrows the reusable buffer until the next call.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    protected bool TryReadFrame(out BiffFrame frame)
    {
        frame = default;
        var buffer = _frameBuffer.GetBuffer(1);
        if (!TryReadVariableValue(buffer, out uint recordId))
            return false;
        if (!TryReadVariableValue(buffer, out uint recordLength))
            ThrowHelper.ThrowInvalidBiffRecordSize();

        int size = (int)recordLength;
        buffer = _frameBuffer.GetBuffer(size);
        if (Stream.ReadAtLeast(buffer, 0, size, size, throwOnEndOfStream: false) != size)
            ThrowHelper.ThrowInvalidBiffRecordSize();

        frame = new BiffFrame(buffer, 0, size, recordId);
        return true;
    }

    private bool TryReadVariableValue(byte[] buffer, out uint value)
    {
        value = 0;

        if (Stream.Read(buffer, 0, 1) == 0)
            return false;

        byte b1 = buffer[0];
        value = (uint)(b1 & 0x7F);

        if ((b1 & 0x80) == 0)
            return true;

        if (Stream.Read(buffer, 0, 1) == 0)
            ThrowHelper.ThrowInvalidBiffRecordSize();
        byte b2 = buffer[0];
        value = ((uint)(b2 & 0x7F) << 7) | value;

        if ((b2 & 0x80) == 0)
            return true;

        if (Stream.Read(buffer, 0, 1) == 0)
            ThrowHelper.ThrowInvalidBiffRecordSize();
        byte b3 = buffer[0];
        value = ((uint)(b3 & 0x7F) << 14) | value;

        if ((b3 & 0x80) == 0)
            return true;

        if (Stream.Read(buffer, 0, 1) == 0)
            ThrowHelper.ThrowInvalidBiffRecordSize();
        byte b4 = buffer[0];
        value = ((uint)(b4 & 0x7F) << 21) | value;

        if ((b4 & 0x80) != 0)
            ThrowHelper.ThrowInvalidBiffRecordSize();

        return true;
    }
}