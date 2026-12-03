using System.Buffers.Binary;
using System.Runtime.CompilerServices;

namespace ExcelDataReader.Core;

// The payload borrows the transport's reusable buffer until the next frame is read.
internal readonly struct BiffFrame(byte[] buffer, int offset, int length, uint id)
{
    public byte[] Bytes => buffer;

    public int Offset => offset;

    public uint Id => id;

    public int Length => length;

    public bool IsValid => buffer != null;

    public byte this[int index]
    {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        get
        {
            EnsureRange(index, 1);
            return buffer[offset + index];
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public void EnsureRange(int index, int count)
    {
        if (index < 0 || count < 0)
            ThrowHelper.ThrowBiffRecordSizeArgument();
        if (index > length || count > length - index)
            ThrowHelper.ThrowBiffRecordSize();
    }

    public byte ReadByte(int index) => this[index];

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public ushort ReadUInt16(int index)
    {
        EnsureRange(index, sizeof(ushort));
        return BinaryPrimitives.ReadUInt16LittleEndian(buffer.AsSpan(offset + index));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public short ReadInt16(int index)
    {
        EnsureRange(index, sizeof(short));
        return BinaryPrimitives.ReadInt16LittleEndian(buffer.AsSpan(offset + index));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public uint ReadUInt32(int index)
    {
        EnsureRange(index, sizeof(uint));
        return BinaryPrimitives.ReadUInt32LittleEndian(buffer.AsSpan(offset + index));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public int ReadInt32(int index)
    {
        EnsureRange(index, sizeof(int));
        return BinaryPrimitives.ReadInt32LittleEndian(buffer.AsSpan(offset + index));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public long ReadInt64(int index)
    {
        EnsureRange(index, sizeof(long));
        return BinaryPrimitives.ReadInt64LittleEndian(buffer.AsSpan(offset + index));
    }

    public double ReadDouble(int index) => BitConverter.Int64BitsToDouble(ReadInt64(index));
}
