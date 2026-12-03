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

    public ReadOnlySpan<byte> Payload => buffer.AsSpan(offset, length);

    public bool IsValid => buffer != null;

    public byte this[int index]
    {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        get => Payload[index];
    }

    public byte ReadByte(int index) => this[index];

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public ushort ReadUInt16(int index) => BinaryPrimitives.ReadUInt16LittleEndian(Payload.Slice(index));

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public short ReadInt16(int index) => BinaryPrimitives.ReadInt16LittleEndian(Payload.Slice(index));

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public uint ReadUInt32(int index) => BinaryPrimitives.ReadUInt32LittleEndian(Payload.Slice(index));

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public int ReadInt32(int index) => BinaryPrimitives.ReadInt32LittleEndian(Payload.Slice(index));

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public long ReadInt64(int index) => BinaryPrimitives.ReadInt64LittleEndian(Payload.Slice(index));

    public double ReadDouble(int index) => BitConverter.Int64BitsToDouble(ReadInt64(index));
}