using System.Runtime.CompilerServices;
using ExcelDataReader.Core;

namespace System.IO;

internal static class StreamExtensions
{
#if !NET8_0_OR_GREATER
    extension(Stream)
    {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static void ValidateBufferArguments(byte[] buffer, int offset, int count)
        {
            ValidateBufferRange(buffer, offset, count);
        }
    }
#endif

    extension(Stream stream)
    {
#if NETSTANDARD2_1_OR_GREATER && !NET8_0_OR_GREATER
        public int ReadAtLeast(Span<byte> buffer, int minimumBytes, bool throwOnEndOfStream = true)
        {
            ValidateMinimumBytes(minimumBytes, buffer.Length);

            int totalRead = 0;
            while (totalRead < minimumBytes)
            {
                int read = stream.Read(buffer[totalRead..]);
                if (read == 0)
                {
                    if (throwOnEndOfStream)
                        throw new EndOfStreamException();
                    break;
                }

                totalRead += read;
            }

            return totalRead;
        }
#endif

        public int ReadAtLeast(byte[] buffer, int offset, int count, int minimumBytes, bool throwOnEndOfStream = true)
        {
            ValidateBufferRange(buffer, offset, count);
#if NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER
            return stream.ReadAtLeast(buffer.AsSpan(offset, count), minimumBytes, throwOnEndOfStream);
#else
            ValidateMinimumBytes(minimumBytes, count);

            int totalRead = 0;
            while (totalRead < minimumBytes)
            {
                int read = stream.Read(buffer, offset + totalRead, count - totalRead);
                if (read == 0)
                {
                    if (throwOnEndOfStream)
                        throw new EndOfStreamException();
                    break;
                }

                totalRead += read;
            }

            return totalRead;
#endif
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void ValidateBufferRange(byte[] buffer, int offset, int count)
    {
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0)
            ThrowHelper.ThrowArgumentOutOfRange(nameof(offset), "Non-negative number required.");
        if (count < 0 || count > buffer.Length - offset)
            ThrowHelper.ThrowArgumentOutOfRange(nameof(count), "Offset and length were out of bounds for the array or count is greater than the number of elements from index to the end of the source collection.");
    }

#if !NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void ValidateMinimumBytes(int minimumBytes, int bufferLength)
    {
        if (minimumBytes < 0)
            ThrowHelper.ThrowArgumentOutOfRange(nameof(minimumBytes), "Non-negative number required.");
        if (minimumBytes > bufferLength)
            ThrowHelper.ThrowArgumentOutOfRange(nameof(minimumBytes), "Must not be greater than the length of the buffer.");
    }
#endif
}