#if !(NETSTANDARD2_1_OR_GREATER || NET8_0_OR_GREATER)
namespace System;

internal static class StringExtensions
{
    extension(string value)
    {
        public bool StartsWith(char start) =>
            value.Length > 0 && value[0] == start;

        public bool Contains(char character) =>
            value.IndexOf(character) >= 0;
    }
}
#endif
