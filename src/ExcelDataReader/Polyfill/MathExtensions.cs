#if !(NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER)
using System.Diagnostics.CodeAnalysis;
using System.Runtime.CompilerServices;

namespace System;

internal static class MathExtensions
{
    extension(Math)
    {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        public static long Clamp(long value, long min, long max)
        {
            if (min > max)
                ThrowMinMax(min, max);
            return Math.Min(max, Math.Max(min, value));
        }
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void ThrowMinMax(long min, long max)
    {
        throw new ArgumentException($"'{min}' cannot be greater than {max}.");
    }
}
#endif
