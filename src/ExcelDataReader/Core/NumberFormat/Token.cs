namespace ExcelDataReader.Core.NumberFormat;

internal readonly record struct Token(int Start, int Length)
{
    public bool IsCharacter(string source, char value) => Length == 1 && source[Start] == value;

    public bool IsExponent(string source) => EqualsIgnoreCase(source, "e+") || EqualsIgnoreCase(source, "e-");

    public bool IsNumberLiteral(string source)
    {
        char first = source[Start];
        if (first is '_' or '\\' or '"' or '*')
            return true;

        return Length == 1 && first is '0' or '#' or '?' or '.' or ',' or '!' or '&' or '%' or '+' or '-' or '$' or '\u20AC' or '\u00A3' or
            '1' or '2' or '3' or '4' or '5' or '6' or '7' or '8' or '9' or '{' or '}' or '(' or ')' or ' ';
    }

    public bool IsPlaceholder(string source) => Length == 1 && source[Start] is '0' or '#' or '?';

    public bool IsGeneral(string source) => EqualsIgnoreCase(source, "general");

    public bool IsDatePart(string source)
    {
        if (Length == 0)
            return false;

        return source[Start] switch
        {
            'y' or 'Y' or 'm' or 'M' or 'd' or 'D' or 's' or 'S' or 'h' or 'H' or 'b' or 'B' => true,
            'e' or 'E' => !IsExponent(source),
            'g' or 'G' => !IsGeneral(source),
            'a' or 'A' => EqualsIgnoreCase(source, "am/pm") || EqualsIgnoreCase(source, "a/p") || IsDayOfWeek(source),
            '[' => IsDurationPart(source),
            _ => false,
        };
    }

    public bool IsDurationPart(string source)
    {
        // Elapsed time repeats one letter: [h], [mm], [sss]. Other brackets such as [Magenta] are not durations.
        if (Length < 3 || source[Start] != '[' || source[Start + 1] is not ('h' or 'H' or 'm' or 'M' or 's' or 'S'))
            return false;

        for (int i = Start + 2; i < Start + Length - 1; i++)
        {
            if (!Helpers.EqualsAsciiIgnoreCase(source[i], source[Start + 1]))
                return false;
        }

        return true;
    }

    public bool IsDigit09(string source) => Length == 1 && char.IsAsciiDigit(source[Start]);

    public bool IsDigit19(string source) => Length == 1 && source[Start] is >= '1' and <= '9';

    private bool IsDayOfWeek(string source)
    {
        if (Length < 3)
            return false;
        for (int i = Start; i < Start + Length; i++)
        {
            if (source[i] is not ('a' or 'A'))
                return false;
        }

        return true;
    }

    private bool EqualsIgnoreCase(string source, string value) => Length == value.Length && StartsWithIgnoreCase(source, value);

    private bool StartsWithIgnoreCase(string source, string value)
    {
        if (Length < value.Length)
            return false;
        for (int i = 0; i < value.Length; i++)
        {
            if (!Helpers.EqualsAsciiIgnoreCase(source[Start + i], value[i]))
                return false;
        }

        return true;
    }
}