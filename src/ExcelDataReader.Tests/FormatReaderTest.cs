using System.Globalization;
using ExcelDataReader.Core;
using ExcelDataReader.Core.NumberFormat;

namespace ExcelDataReader.Tests;

public class FormatReaderTest
{
    [TestCase("gEnErAl", "General", true)]
    [TestCase("AM/pm", "am/pm", true)]
    [TestCase("E+", "e+", true)]
    [TestCase("\u017F", "s", false)]
    [TestCase("\u212A", "k", false)]
    [TestCase("{", "[", false)]
    public void TokenizerMatchesAsciiCaseOnly(string source, string keyword, bool expected)
    {
        var tokenizer = new Tokenizer(source);
        Assert.That(tokenizer.ReadString(keyword, true), Is.EqualTo(expected));
        Assert.That(tokenizer.Position, Is.EqualTo(expected ? keyword.Length : 0));
    }

    [TestCase("S", true)]
    [TestCase("s", true)]
    [TestCase("\u017F", false)]
    [TestCase("[S]", true)]
    [TestCase("[\u017F]", false)]
    [TestCase("", false)]
    [TestCase("gEnErAl", false)]
    [TestCase("gg", true)]
    [TestCase("AM/pm", true)]
    [TestCase("A/P", true)]
    [TestCase("am", false)]
    [TestCase("aaa", true)]
    [TestCase("AAAA", true)]
    [TestCase("aa", false)]
    [TestCase("bbbb", true)]
    [TestCase("BB", true)]
    [TestCase("[Hanything]", false)]
    [TestCase("[Hh]", true)]
    [TestCase("[sss]", true)]
    [TestCase("[Magenta]", false)]
    [TestCase("[Red]", false)]
    public void DateTokensMatchAsciiCaseOnly(string source, bool expected)
    {
        var token = new Token(0, source.Length);
        Assert.That(token.IsDatePart(source), Is.EqualTo(expected));
    }

    [TestCase(int.MinValue)]
    [TestCase(-1)]
    [TestCase(23)]
    [TestCase(26)]
    [TestCase(63)]
    [TestCase(66)]
    [TestCase(82)]
    [TestCase(164)]
    [TestCase(int.MaxValue)]
    public void MissingBuiltinFormatReturnsNull(int index)
    {
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(index), Is.Null);
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(index, CultureInfo.InvariantCulture), Is.Null);
    }

    [Test]
    public void LocalePatternsPreserveQuotedAndEscapedLiterals()
    {
        var format = (DateTimeFormatInfo)CultureInfo.InvariantCulture.DateTimeFormat.Clone();
        format.DateSeparator = "of";
        format.ShortDatePattern = @"yyyy 'year' MM\X dd";
        format.ShortTimePattern = @"HH\h mm 'min'";
        format.LongTimePattern = @"HH\h mm 'min' ss";

        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(14, format)!.FormatString, Is.EqualTo("yyyy \"year\" mm\"X\" dd"));
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(15, format)!.FormatString, Is.EqualTo("d\"of\"mmm\"of\"yy"));
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(20, format)!.FormatString, Is.EqualTo("hh\"h\" mm \"min\""));
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(21, format)!.FormatString, Is.EqualTo("hh\"h\" mm \"min\" ss"));
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(22, format)!.FormatString, Is.EqualTo("yyyy \"year\" mm\"X\" dd hh\"h\" mm \"min\""));
    }

    [Test]
    public void LocaleTimeFormatsWithAmPmFallBackToBuiltinPatterns()
    {
        var format = (DateTimeFormatInfo)CultureInfo.InvariantCulture.DateTimeFormat.Clone();
        format.ShortDatePattern = "MM/dd/yyyy";
        format.ShortTimePattern = "h:mm t";
        format.LongTimePattern = "h:mm:ss tt";
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(20, format)!.FormatString, Is.EqualTo(BuiltinNumberFormat.GetBuiltinNumberFormat(20)!.FormatString));
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(21, format)!.FormatString, Is.EqualTo(BuiltinNumberFormat.GetBuiltinNumberFormat(21)!.FormatString));
        Assert.That(BuiltinNumberFormat.GetBuiltinNumberFormat(22, format)!.FormatString, Is.EqualTo("mm/dd/yyyy h:mm A/P"));
    }

    [TestCase("", true, false, false)]
    [TestCase("0", true, false, false)]
    [TestCase("[>=100]0.00;[Blue][h]:mm:ss", true, false, true)]
    [TestCase("yyyy-mm-dd hh:mm:ss.000", true, true, false)]
    [TestCase("General", true, false, false)]
    [TestCase("\\A0", true, false, false)]
    [TestCase("\u03BB0", false, false, false)]
    [TestCase("0.00", true, false, false)]
    [TestCase("0.00E+00", true, false, false)]
    [TestCase("e", true, true, false)]
    [TestCase("EE", true, true, false)]
    [TestCase("[$-411]e", true, true, false)]
    [TestCase("[$-411]ggge", true, true, false)]
    [TestCase("0\\e", true, false, false)]
    [TestCase("0\"e\"", true, false, false)]
    [TestCase("0.00e-00", true, false, false)]
    [TestCase("E+00", false, false, false)]
    [TestCase("\"E+\"0.00", true, false, false)]
    [TestCase("# ?/?", true, false, false)]
    [TestCase("yyyy;[h]:mm", true, true, true)]
    [TestCase("yyyy;General@", false, false, false)]
    [TestCase("[h]:mm;General@", false, false, false)]
    [TestCase("[>=1.25e+2]0.00", true, false, false)]
    [TestCase("[<>-0.5]0.00", true, false, false)]
    [TestCase("[Red]0.00;[blue][h]:mm", true, false, true)]
    [TestCase("[]0.00", true, false, false)]
    [TestCase(";yyyy", true, false, false)]
    [TestCase("0;;yyyy", true, false, false)]
    [TestCase("0;[];yyyy", true, false, false)]
    [TestCase("0..0", true, false, false)]
    [TestCase("\"unterminated", true, true, false)]
    [TestCase("\\", true, false, false)]
    [TestCase("*", true, false, false)]
    [TestCase("_", true, false, false)]
    [TestCase("/0", true, false, false)]
    [TestCase("/2147483647", true, false, false)]
    [TestCase("0/12?0x", true, false, false)]
    [TestCase("0/1[Red]2", true, false, false)]
    [TestCase("0/2[>1]147483647", true, false, false)]
    [TestCase("0/1/2", true, false, false)]
    [TestCase("0/x", false, false, false)]
    [TestCase("0E+", true, false, false)]
    [TestCase("0E+x", true, false, false)]
    [TestCase("[>1e+]0", true, false, false)]
    [TestCase("[>1e+2junk]0", true, false, false)]
    [TestCase("[Redjunk]0", true, false, false)]
    [TestCase("\uD800", false, false, false)]
    [TestCase("\"\uD800\"", true, false, false)]
    [TestCase("aaa", true, true, false)]
    [TestCase("aaaa", true, true, false)]
    [TestCase("(aaa)", true, true, false)]
    [TestCase("[$-411]aaa", true, true, false)]
    [TestCase("aaaaa", true, true, false)]
    [TestCase("aa", false, false, false)]
    [TestCase("bbbb", true, true, false)]
    [TestCase("bb", true, true, false)]
    [TestCase("BBBB", true, true, false)]
    [TestCase("\"Year \"bbbb", true, true, false)]
    [TestCase("bbbb/mm/dd", true, true, false)]
    [TestCase("0\\b", true, false, false)]
    [TestCase("0\"b\"", true, false, false)]
    [TestCase("[Blue]0", true, false, false)]
    [TestCase("[Magenta]0.00", true, false, false)]
    [TestCase("[MAGENTA]#,##0", true, false, false)]
    [TestCase("0.00;[Magenta]-0.00", true, false, false)]
    [TestCase("[Magenta][h]:mm", true, false, true)]
    [TestCase("[hhh]:mm", true, false, true)]
    [TestCase("[mmm]:ss", true, false, true)]
    [TestCase("[sss]", true, false, true)]
    [TestCase("[Hh]:mm", true, false, true)]
    public void FormatClassification_PreservesEndOfInputAndSections(string text, bool valid, bool date, bool duration)
    {
        var format = new NumberFormatString(text);
        Assert.That(format.IsValid, Is.EqualTo(valid));
        Assert.That(format.IsDateTimeFormat, Is.EqualTo(date));
        Assert.That(format.IsTimeSpanFormat, Is.EqualTo(duration));
    }

    [TestCase("[<.]0")]
    public void EmptyConditionValue_PreservesFormatException(string text)
    {
        Assert.Throws<FormatException>(() => new NumberFormatString(text));
    }

    [Test]
    public void EmptyConditionValueIsNormalizedToZero()
    {
        var format = new NumberFormatString("[>=]yyyy;0");
        Assert.That(format.IsValid, Is.True);
        Assert.That(format.GetSection(0)?.Type, Is.EqualTo(SectionType.Date));
        Assert.That(format.GetSection(-1)?.Type, Is.EqualTo(SectionType.Number));
    }

    [TestCase("[>0]yyyy;0", 1, (int)SectionType.Date)]
    [TestCase("[>0]yyyy;0", -1, (int)SectionType.Number)]
    [TestCase("0;[<0]yyyy", -1, (int)SectionType.Date)]
    [TestCase("0;[<0]yyyy", 1, (int)SectionType.Number)]
    [TestCase("[>0]yyyy;[<-1]0;[h]:mm", 1, (int)SectionType.Date)]
    [TestCase("[>0]yyyy;[<-1]0;[h]:mm", -2, (int)SectionType.Number)]
    [TestCase("[>0]yyyy;[<-1]0;[h]:mm", 0, (int)SectionType.Duration)]
    [TestCase("0;yyyy;[>0][h]:mm", 1, (int)SectionType.Number)]
    [TestCase("0;yyyy;[>0][h]:mm", -1, (int)SectionType.Date)]
    [TestCase("0;yyyy;[>0][h]:mm", 0, (int)SectionType.Duration)]
    [TestCase("[Magenta]0.00", 1.5, (int)SectionType.Number)]
    [TestCase("0.00;[Magenta]-0.00", -1.5, (int)SectionType.Number)]
    public void SectionSelectionPreservesConditions(string text, double value, int expected)
    {
        Assert.That(new NumberFormatString(text).GetSection(value)?.Type, Is.EqualTo((SectionType)expected));
    }

    [Test]
    public void SectionSelectionPreservesNaNFallbacks()
    {
        Assert.That(new NumberFormatString("yyyy;0").GetSection(double.NaN), Is.Null);
        Assert.That(new NumberFormatString("[>0]yyyy;0").GetSection(double.NaN)?.Type, Is.EqualTo(SectionType.Number));
        Assert.That(new NumberFormatString("[>0]yyyy;[<0]0;[h]:mm").GetSection(double.NaN)?.Type, Is.EqualTo(SectionType.Duration));
    }

    [TestCase("[")]
    [TestCase("[unterminated")]
    public void UnclosedBracketPreservesArgumentOutOfRangeException(string text)
    {
        var exception = Assert.Throws<ArgumentOutOfRangeException>(() => new NumberFormatString(text));
        Assert.That(exception.ParamName, Is.EqualTo("length"));
        Assert.That(exception.ActualValue, Is.EqualTo(1));
    }

    [TestCase("/2147483648")]
    [TestCase("0/999999999999999999999999")]
    [TestCase("0/2[Red]147483648")]
    [TestCase("0/9[Red]9999999999")]
    public void ConstantFractionDenominatorPreservesOverflowException(string text)
    {
        Assert.Throws<OverflowException>(() => new NumberFormatString(text));
    }

    [Test]
    public void NumberFormatTestIsDateFormatString()
    {
        Assert.That(IsDateFormatString("dd/mm/yyyy"), Is.True);
        Assert.That(IsDateFormatString("dd-mmm-yy"), Is.True);
        Assert.That(IsDateFormatString("dd-mmmm"), Is.True);
        Assert.That(IsDateFormatString("mmm-yy"), Is.True);
        Assert.That(IsDateFormatString("h:mm AM/PM"), Is.True);
        Assert.That(IsDateFormatString("h:mm:ss AM/PM"), Is.True);
        Assert.That(IsDateFormatString("hh:mm"), Is.True);
        Assert.That(IsDateFormatString("hh:mm:ss"), Is.True);
        Assert.That(IsDateFormatString("dd/mm/yyyy hh:mm"), Is.True);
        Assert.That(IsDateFormatString("mm:ss"), Is.True);
        Assert.That(IsDateFormatString("mm:ss.0"), Is.True);
        Assert.That(IsDateFormatString("[$-809]dd mmmm yyyy"), Is.True);
        Assert.That(IsDateFormatString("#,##0;[Red]-#,##0"), Is.False);
        Assert.That(IsDateFormatString("0_);[Red](0)"), Is.False);
        Assert.That(IsDateFormatString(@"0\h"), Is.False);
        Assert.That(IsDateFormatString("0\"h\""), Is.False);
        Assert.That(IsDateFormatString("0%"), Is.False);
        Assert.That(IsDateFormatString("General"), Is.False);
        Assert.That(IsDateFormatString(@"_-* #,##0\ _P_t_s_-;\-* #,##0\ _P_t_s_-;_-* "" - ""??\ _P_t_s_-;_-@_- "), Is.False);

        static bool IsDateFormatString(string formatString)
        {
            var format = new NumberFormatString(formatString);
            return format.IsDateTimeFormat;
        }
    }

    [Test]
    public void NumberFormatTestValid()
    {
        // Mostly adapted from the SheetJS/ssf project:
        TestValid("\" Excellent\"");
        TestValid("\" Fair\"");
        TestValid("\" Good\"");
        TestValid("\" Poor\"");
        TestValid("\" Very Good\"");
        TestValid("\"$\"#,##0");
        TestValid("\"$\"#,##0.00");
        TestValid("\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)");
        TestValid("\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)");
        TestValid("\"$\"#,##0;[Red]\\-\"$\"#,##0");
        TestValid("\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)");
        TestValid("\"$\"#,##0_);\\(\"$\"#,##0\\)");
        TestValid("\"Haha!\"\\ @\\ \"Yeah!\"");
        TestValid("\"TRUE\";\"TRUE\";\"FALSE\"");
        TestValid("\"True\";\"True\";\"False\";@");
        TestValid("\"Years: \"0");
        TestValid("\"Yes\";\"Yes\";\"No\";@");
        TestValid("\"kl \"hh:mm:ss;@");
        TestValid("\"£\"#,##0.00");
        TestValid("\"£\"#,##0;[Red]\\-\"£\"#,##0");
        TestValid("\"€\"#,##0.00");
        TestValid("\"€\"\\ #,##0.00_-");
        TestValid("\"上午/下午 \"hh\"時\"mm\"分\"ss\"秒 \"");
        TestValid("\"￥\"#,##0.00;\"￥\"\\-#,##0.00");
        TestValid("#");
        TestValid("# ?/?");
        TestValid("# ??/??");
        TestValid("#\" \"?/?");
        TestValid("#\" \"??/??");
        TestValid("#\"abded\"\\ ??/??");
        TestValid("###0.00;-###0.00");
        TestValid("###0;-###0");
        TestValid("##0.0E+0");
        TestValid("#,##0");
        TestValid("#,##0 ;(#,##0)");
        TestValid("#,##0 ;[Red](#,##0)");
        TestValid("#,##0\"р.\";[Red]\\-#,##0\"р.\"");
        TestValid("#,##0.0");
        TestValid("#,##0.00");
        TestValid("#,##0.00 \"�\"");
        TestValid("#,##0.00 €;-#,##0.00 €");
        TestValid("#,##0.00\"р.\";[Red]\\-#,##0.00\"р.\"");
        TestValid("#,##0.000");
        TestValid("#,##0.0000");
        TestValid("#,##0.00000");
        TestValid("#,##0.000000");
        TestValid("#,##0.0000000");
        TestValid("#,##0.00000000");
        TestValid("#,##0.000000000");
        TestValid("#,##0.00000000;[Red]#,##0.00000000");
        TestValid("#,##0.0000_ ");
        TestValid("#,##0.000_ ");
        TestValid("#,##0.000_);\\(#,##0.000\\)");
        TestValid("#,##0.00;(#,##0.00)");
        TestValid("#,##0.00;(#,##0.00);0.00");
        TestValid("#,##0.00;[Red](#,##0.00)");
        TestValid("#,##0.00;[Red]\\(#,##0.00\\)");
        TestValid("#,##0.00;\\(#,##0.00\\)");
        TestValid("#,##0.00[$₹-449]_);\\(#,##0.00[$₹-449]\\)");
        TestValid("#,##0.00\\ \"р.\"");
        TestValid("#,##0.00\\ \"р.\";[Red]\\-#,##0.00\\ \"р.\"");
        TestValid("#,##0.00\\ [$€-407]");
        TestValid("#,##0.00\\ [$€-40C]");
        TestValid("#,##0.00_);\\(#,##0.00\\)");
        TestValid("#,##0.00_р_.;[Red]\\-#,##0.00_р_.");
        TestValid("#,##0.00_р_.;\\-#,##0.00_р_.");
        TestValid("#,##0.0;[Red]#,##0.0");
        TestValid("#,##0.0_ ;\\-#,##0.0\\ ");
        TestValid("#,##0.0_);[Red]\\(#,##0.0\\)");
        TestValid("#,##0.0_);\\(#,##0.0\\)");
        TestValid("#,##0;\\-#,##0;0");
        TestValid("#,##0\\ \"р.\";[Red]\\-#,##0\\ \"р.\"");
        TestValid("#,##0\\ \"р.\";\\-#,##0\\ \"р.\"");
        TestValid("#,##0\\ ;[Red]\\(#,##0\\)");
        TestValid("#,##0\\ ;\\(#,##0\\)");
        TestValid("#,##0_ ");
        TestValid("#,##0_ ;[Red]\\-#,##0\\ ");
        TestValid("#,##0_);[Red]\\(#,##0\\)");
        TestValid("#,##0_р_.;[Red]\\-#,##0_р_.");
        TestValid("#,##0_р_.;\\-#,##0_р_.");
        TestValid("#.0000,,");
        TestValid("#0");
        TestValid("#0.00");
        TestValid("#0.0000");
        TestValid("#\\ ?/10");
        TestValid("#\\ ?/2");
        TestValid("#\\ ?/4");
        TestValid("#\\ ?/8");
        TestValid("#\\ ?/?");
        TestValid("#\\ ??/100");
        TestValid("#\\ ??/100;[Red]\\(#\\ ??/16\\)");
        TestValid("#\\ ??/16");
        TestValid("#\\ ??/??");
        TestValid("#\\ ??/?????????");
        TestValid("#\\ ???/???");
        TestValid("**\\ #,###,#00,000.00,**");
        TestValid("0");
        TestValid("0\"abde\".0\"??\"000E+00");
        TestValid("0%");
        TestValid("0.0");
        TestValid("0.0%");
        TestValid("0.00");
        TestValid("0.00\"°\"");
        TestValid("0.00%");
        TestValid("0.000");
        TestValid("0.000%");
        TestValid("0.0000");
        TestValid("0.000000");
        TestValid("0.00000000");
        TestValid("0.000000000");
        TestValid("0.000000000%");
        TestValid("0.00000000000");
        TestValid("0.000000000000000");
        TestValid("0.00000000E+00");
        TestValid("0.0000E+00");
        TestValid("0.00;[Red]0.00");
        TestValid("0.00E+00");
        TestValid("0.00_);[Red]\\(0.00\\)");
        TestValid("0.00_);\\(0.00\\)");
        TestValid("0.0_ ");
        TestValid("00.00.00.000");
        TestValid("00.000%");
        TestValid("0000");
        TestValid("00000");
        TestValid("00000000");
        TestValid("000000000");
        TestValid("00000\\-0000");
        TestValid("00000\\-00000");
        TestValid("000\\-00\\-0000");
        TestValid("0;[Red]0");
        TestValid("0\\-00000\\-00000\\-0");
        TestValid("0_);[Red]\\(0\\)");
        TestValid("0_);\\(0\\)");
        TestValid("@");
        TestValid("A/P");
        TestValid("AM/PM");
        TestValid("AM/PMh\"時\"mm\"分\"ss\"秒\";@");
        TestValid("D");
        TestValid("DD");
        TestValid("DD/MM/YY;@");
        TestValid("DD/MM/YYYY");
        TestValid("DD/MM/YYYY;@");
        TestValid("DDD");
        TestValid("DDDD");
        TestValid("DDDD\", \"MMMM\\ DD\", \"YYYY");
        TestValid("GENERAL");
        TestValid("General");
        TestValid("H");
        TestValid("H:MM:SS\\ AM/PM");
        TestValid("HH:MM");
        TestValid("HH:MM:SS\\ AM/PM");
        TestValid("HHM");
        TestValid("HHMM");
        TestValid("HH[MM]");
        TestValid("HH[M]");
        TestValid("M/D/YYYY");
        TestValid("M/D/YYYY\\ H:MM");
        TestValid("MM/DD/YY");
        TestValid("S");
        TestValid("SS");
        TestValid("YY");
        TestValid("YYM");
        TestValid("YYMM");
        TestValid("YYMMM");
        TestValid("YYMMMM");
        TestValid("YYMMMMM");
        TestValid("YYYY");
        TestValid("YYYY-MM-DD HH:MM:SS");
        TestValid("YYYY\\-MM\\-DD");
        TestValid("[$$-409]#,##0");
        TestValid("[$$-409]#,##0.00");
        TestValid("[$$-409]#,##0.00_);[Red]\\([$$-409]#,##0.00\\)");
        TestValid("[$$-C09]#,##0.00");
        TestValid("[$-100042A]h:mm:ss\\ AM/PM;@");
        TestValid("[$-1010409]0.000%");
        TestValid("[$-1010409]General");
        TestValid("[$-1010409]d/m/yyyy\\ h:mm\\ AM/PM;@");
        TestValid("[$-1010409]dddd, mmmm dd, yyyy");
        TestValid("[$-1010409]m/d/yyyy");
        TestValid("[$-1409]h:mm:ss\\ AM/PM;@");
        TestValid("[$-2000000]h:mm:ss;@");
        TestValid("[$-2010401]d/mm/yyyy\\ h:mm\\ AM/PM;@");
        TestValid("[$-4000439]h:mm:ss\\ AM/PM;@");
        TestValid("[$-4010439]d/m/yyyy\\ h:mm\\ AM/PM;@");
        TestValid("[$-409]AM/PM\\ hh:mm:ss;@");
        TestValid("[$-409]d/m/yyyy\\ hh:mm;@");
        TestValid("[$-409]d\\-mmm;@");
        TestValid("[$-409]d\\-mmm\\-yy;@");
        TestValid("[$-409]d\\-mmm\\-yyyy;@");
        TestValid("[$-409]dd/mm/yyyy\\ hh:mm;@");
        TestValid("[$-409]dd\\-mmm\\-yy;@");
        TestValid("[$-409]h:mm:ss\\ AM/PM;@");
        TestValid("[$-409]h:mm\\ AM/PM;@");
        TestValid("[$-409]m/d/yy\\ h:mm\\ AM/PM;@");
        TestValid("[$-409]mmm\\-yy;@");
        TestValid("[$-409]mmmm\\ d\\,\\ yyyy;@");
        TestValid("[$-409]mmmm\\-yy;@");
        TestValid("[$-409]mmmmm;@");
        TestValid("[$-409]mmmmm\\-yy;@");
        TestValid("[$-40E]h\\ \"óra\"\\ m\\ \"perckor\"\\ AM/PM;@");
        TestValid("[$-412]AM/PM\\ h\"시\"\\ mm\"분\"\\ ss\"초\";@");
        TestValid("[$-41C]h:mm:ss\\.AM/PM;@");
        TestValid("[$-449]hh:mm:ss\\ AM/PM;@");
        TestValid("[$-44E]hh:mm:ss\\ AM/PM;@");
        TestValid("[$-44F]hh:mm:ss\\ AM/PM;@");
        TestValid("[$-D000409]h:mm\\ AM/PM;@");
        TestValid("[$-D010000]d/mm/yyyy\\ h:mm\\ \"น.\";@");
        TestValid("[$-F400]h:mm:ss\\ AM/PM");
        TestValid("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy");
        TestValid("[$AUD]\\ #,##0.00");
        TestValid("[$RD$-1C0A]#,##0.00;[Red]\\-[$RD$-1C0A]#,##0.00");
        TestValid("[$SFr.-810]\\ #,##0.00_);[Red]\\([$SFr.-810]\\ #,##0.00\\)");
        TestValid("[$£-809]#,##0.00;[Red][$£-809]#,##0.00");
        TestValid("[$¥-411]#,##0.00");
        TestValid("[$¥-804]#,##0.00");
        TestValid("[<0]\"\";0%");
        TestValid("[<=9999999]###\\-####;\\(###\\)\\ ###\\-####");
        TestValid("[=0]?;#,##0.00");
        TestValid("[=0]?;0%");
        TestValid("[=0]?;[<4.16666666666667][hh]:mm:ss;[hh]:mm");
        TestValid("[>999999]#,,\"M\";[>999]#,\"K\";#");
        TestValid("[>999999]#.000,,\"M\";[>999]#.000,\"K\";#.000");
        TestValid("[>=100000]0.000\\ \\\";[Red]0.000\\ \\<\\ \\>\\ \\\"\\ \\&\\ \\'\\ ");
        TestValid("[>=100000]0.000\\ \\<;[Red]0.000\\ \\>");
        TestValid("[BLACK]@");
        TestValid("[BLUE]GENERAL");
        TestValid("[Black]@");
        TestValid("[Blue]General");
        TestValid("[CYAN]@");
        TestValid("[Cyan]@");
        TestValid("[DBNum1][$-804]AM/PMh\"时\"mm\"分\";@");
        TestValid("[DBNum1][$-804]General");
        TestValid("[DBNum1][$-804]h\"时\"mm\"分\";@");
        TestValid("[ENG][$-1004]dddd\\,\\ d\\ mmmm\\,\\ yyyy;@");
        TestValid("[ENG][$-101040D]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-101042A]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-140C]dddd\\ \"YeahWoo!\"\\ ddd\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-2C0A]dddd\\ d\" de \"mmmm\" de \"yyyy;@");
        TestValid("[ENG][$-402]dd\\ mmmm\\ yyyy\\ \"г.\";@");
        TestValid("[ENG][$-403]dddd\\,\\ d\" / \"mmmm\" / \"yyyy;@");
        TestValid("[ENG][$-405]d\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-408]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-409]d\\-mmm;@");
        TestValid("[ENG][$-409]d\\-mmm\\-yy;@");
        TestValid("[ENG][$-409]d\\-mmm\\-yyyy;@");
        TestValid("[ENG][$-409]dd\\-mmm\\-yy;@");
        TestValid("[ENG][$-409]mmm\\-yy;@");
        TestValid("[ENG][$-409]mmmm\\ d\\,\\ yyyy;@");
        TestValid("[ENG][$-409]mmmm\\-yy;@");
        TestValid("[ENG][$-40B]d\\.\\ mmmm\\t\\a\\ yyyy;@");
        TestValid("[ENG][$-40C]d/mmm/yyyy;@");
        TestValid("[ENG][$-40E]yyyy/\\ mmmm\\ d\\.;@");
        TestValid("[ENG][$-40F]dd\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-410]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-415]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-416]d\\ \\ mmmm\\,\\ yyyy;@");
        TestValid("[ENG][$-418]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-41A]d\\.\\ mmmm\\ yyyy\\.;@");
        TestValid("[ENG][$-41B]d\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-41D]\"den \"\\ d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-420]dddd\\,\\ dd\\ mmmm\\,\\ yyyy;@");
        TestValid("[ENG][$-421]dd\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-424]dddd\\,\\ d\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-425]dddd\\,\\ d\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-426]dddd\\,\\ yyyy\". gada \"d\\.\\ mmmm;@");
        TestValid("[ENG][$-427]yyyy\\ \"m.\"\\ mmmm\\ d\\ \"d.\";@");
        TestValid("[ENG][$-42B]dddd\\,\\ d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-42C]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-42D]yyyy\"(e)ko\"\\ mmmm\"ren\"\\ d\"a\";@");
        TestValid("[ENG][$-42F]dddd\\,\\ dd\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-437]yyyy\\ \\წ\\ლ\\ი\\ს\\ dd\\ mm\\,\\ dddd;@");
        TestValid("[ENG][$-438]d\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-43F]d\\ mmmm\\ yyyy\\ \"ж.\";@");
        TestValid("[ENG][$-444]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-449]dd\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-44E]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-44F]dd\\ mmmm\\ yyyy\\ dddd;@");
        TestValid("[ENG][$-457]dd\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-813]dddd\\ d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-81A]dddd\\,\\ d\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-82C]d\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-843]yyyy\\ \"й\"\"и\"\"л\"\\ d/mmmm;@");
        TestValid("[ENG][$-C07]dddd\\,\\ dd\\.\\ mmmm\\ yyyy;@");
        TestValid("[ENG][$-FC19]yyyy\\,\\ dd\\ mmmm;@");
        TestValid("[ENG][$-FC22]d\\ mmmm\\ yyyy\" р.\";@");
        TestValid("[ENG][$-FC23]d\\ mmmm\\ yyyy;@");
        TestValid("[GREEN]#,###");
        TestValid("[Green]#,###");
        TestValid("[HH]");
        TestValid("[HIJ][$-2060401]d/mm/yyyy\\ h:mm\\ AM/PM;@");
        TestValid("[HIJ][$-2060401]d\\ mmmm\\ yyyy;@");
        TestValid("[H]");
        TestValid("[JPN][$-411]gggyy\"年\"m\"月\"d\"日\"\\ dddd;@");
        TestValid("[MAGENTA]0.00");
        TestValid("[Magenta]0.00");
        TestValid("[RED]#.##");
        TestValid("[Red]#.##");
        TestValid("[Red][<-25]General;[Blue][>25]General;[Green]General;[Yellow]General\\ ");
        TestValid("[Red][<=-25]General;[Blue][>=25]General;[Green]General;[Yellow]General");
        TestValid("[Red][<>50]General;[Blue]000");
        TestValid("[Red][=50]General;[Blue]000");
        TestValid("[SS]");
        TestValid("[S]");
        TestValid("[TWN][DBNum1][$-404]y\"年\"m\"月\"d\"日\";@");
        TestValid("[WHITE]0.0");
        TestValid("[White]0.0");
        TestValid("[YELLOW]@");
        TestValid("[Yellow]@");
        TestValid("[h]");
        TestValid("[h]:mm:ss");
        TestValid("[h]:mm:ss;@");
        TestValid("[h]\\.mm\" Uhr \";@");
        TestValid("[hh]");
        TestValid("[s]");
        TestValid("[ss]");
        TestValid("\\#\\r\\e\\c");
        TestValid("\\$#,##0_);[Red]\"($\"#,##0\\)");
        TestValid("\\$0.00");
        TestValid("\\C\\O\\B\\ \\o\\n\\ @");
        TestValid("\\C\\R\\O\\N\\T\\A\\B\\ \\o\\n\\ @");
        TestValid("\\R\\e\\s\\u\\l\\t\\ \\o\\n\\ @");
        TestValid("\\S\\Q\\L\\ \\:\\ @");
        TestValid("\\S\\Q\\L\\ \\R\\e\\q\\u\\e\\s\\t\\ \\f\\o\\r\\ @");
        TestValid("\\c\\c\\c?????0\"aaaa\"0\"bbbb\"000000.00%");
        TestValid("\\u\\n\\t\\i\\l\\ h:mm;@");
        TestValid("_ \"￥\"* #,##0.00_ \"Positive\";_ \"￥\"* \\-#,##0.00_ ;_ \"￥\"* \"-\"??_ \"Negtive\";_ @_ \\ \"Zero\"");
        TestValid("_ * #,##0.00_)[$﷼-429]_ ;_ * \\(#,##0.00\\)[$﷼-429]_ ;_ * \"-\"??_)[$﷼-429]_ ;_ @_ ");
        TestValid("_ * #,##0_ ;_ * \\-#,##0_ ;[Red]_ * \"-\"_ ;_ @_ ");
        TestValid("_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)");
        TestValid("_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"??_);_(@_)");
        TestValid("_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)");
        TestValid("_(* #,##0.0000_);_(* \\(#,##0.0000\\);_(* \"-\"??_);_(@_)");
        TestValid("_(* #,##0.000_);_(* \\(#,##0.000\\);_(* \"-\"??_);_(@_)");
        TestValid("_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)");
        TestValid("_(* #,##0.0_);_(* \\(#,##0.0\\);_(* \"-\"??_);_(@_)");
        TestValid("_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"??_);_(@_)");
        TestValid("_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)");
        TestValid("_([$ANG]\\ * #,##0.0_);_([$ANG]\\ * \\(#,##0.0\\);_([$ANG]\\ * \"-\"?_);_(@_)");
        TestValid("_-\"€\"\\ * #,##0.00_-;_-\"€\"\\ * #,##0.00\\-;_-\"€\"\\ * \"-\"??_-;_-@_-");
        TestValid("_-* #,##0.00\" TL\"_-;\\-* #,##0.00\" TL\"_-;_-* \\-??\" TL\"_-;_-@_-");
        TestValid("_-* #,##0.00\" €\"_-;\\-* #,##0.00\" €\"_-;_-* \\-??\" €\"_-;_-@_-");
        TestValid("_-* #,##0.00\\ \"р.\"_-;\\-* #,##0.00\\ \"р.\"_-;_-* \"-\"??\\ \"р.\"_-;_-@_-");
        TestValid("_-* #,##0.00\\ \"€\"_-;\\-* #,##0.00\\ \"€\"_-;_-* \"-\"??\\ \"€\"_-;_-@_-");
        TestValid("_-* #,##0.00\\ [$€-407]_-;\\-* #,##0.00\\ [$€-407]_-;_-* \\-??\\ [$€-407]_-;_-@_-");
        TestValid("_-* #,##0.0\\ _F_-;\\-* #,##0.0\\ _F_-;_-* \"-\"??\\ _F_-;_-@_-");
        TestValid("_-* #,##0\\ \"€\"_-;\\-* #,##0\\ \"€\"_-;_-* \"-\"\\ \"€\"_-;_-@_-");
        TestValid("_-* #,##0_-;\\-* #,##0_-;_-* \"-\"??_-;_-@_-");
        TestValid("_-\\$* #,##0.0_ ;_-\\$* \\-#,##0.0\\ ;_-\\$* \"-\"?_ ;_-@_ ");
        TestValid("d");
        TestValid("d-mmm");
        TestValid("d-mmm-yy");
        TestValid("d/m");
        TestValid("d/m/yy;@");
        TestValid("d/m/yyyy;@");
        TestValid("d/mm/yy;@");
        TestValid("d/mm/yyyy;@");
        TestValid("d\\-mmm");
        TestValid("d\\-mmm\\-yyyy");
        TestValid("dd");
        TestValid("dd\"-\"mmm\"-\"yyyy");
        TestValid("dd/m/yyyy");
        TestValid("dd/mm/yy");
        TestValid("dd/mm/yy;@");
        TestValid("dd/mm/yy\\ hh:mm");
        TestValid("dd/mm/yyyy");
        TestValid("dd/mm/yyyy\\ hh:mm:ss");
        TestValid("dd/mmm");
        TestValid("dd\\-mm\\-yy");
        TestValid("dd\\-mmm\\-yy");
        TestValid("dd\\-mmm\\-yyyy\\ hh:mm:ss.000");
        TestValid("dd\\/mm\\/yy");
        TestValid("dd\\/mm\\/yyyy");
        TestValid("ddd");
        TestValid("dddd");
        TestValid("dddd, mmmm dd, yyyy");
        TestValid("h");
        TestValid("h\"时\"mm\"分\"ss\"秒\";@");
        TestValid("h\"時\"mm\"分\"ss\"秒\";@");
        TestValid("h:mm");
        TestValid("h:mm AM/PM");
        TestValid("h:mm:ss");
        TestValid("h:mm:ss AM/PM");
        TestValid("h:mm:ss;@");
        TestValid("h:mm;@");
        TestValid("h\\.mm\" Uhr \";@");
        TestValid("h\\.mm\" h\";@");
        TestValid("h\\.mm\" u.\";@");
        TestValid("hh\":\"mm AM/PM");
        TestValid("hh:mm:ss");
        TestValid("hh:mm:ss\\ AM/PM");
        TestValid("hh\\.mm\" h\";@");
        TestValid("hhm");
        TestValid("hhmm");
        TestValid("m\"月\"d\"日\"");
        TestValid("m/d/yy");
        TestValid("m/d/yy h:mm");
        TestValid("m/d/yy;@");
        TestValid("m/d/yy\\ h:mm");
        TestValid("m/d/yy\\ h:mm;@");
        TestValid("m/d/yyyy");
        TestValid("m/d/yyyy;@");
        TestValid("m/d/yyyy\\ h:mm:ss;@");
        TestValid("m/d;@");
        TestValid("m\\/d\\/yyyy");
        TestValid("mm/dd");
        TestValid("mm/dd/yy");
        TestValid("mm/dd/yy;@");
        TestValid("mm/dd/yyyy");
        TestValid("mm:ss");
        TestValid("mm:ss.0;@");
        TestValid("mmm d, yyyy");
        TestValid("mmm\" \"d\", \"yyyy");
        TestValid("mmm-yy");
        TestValid("mmm-yy;@");
        TestValid("mmm/yy");
        TestValid("mmm\\-yy");
        TestValid("mmm\\-yy;@");
        TestValid("mmm\\-yyyy");
        TestValid("mmmm\\ d\\,\\ yyyy");
        TestValid("mmmm\\ yyyy");
        TestValid("mmss.0");
        TestValid("s");
        TestValid("ss");
        TestValid("yy");
        TestValid("yy/mm/dd");
        TestValid("yy\\.mm\\.dd");
        TestValid("yym");
        TestValid("yymm");
        TestValid("yymmm");
        TestValid("yymmmm");
        TestValid("yymmmmm");
        TestValid("yyyy");
        TestValid("yyyy\"년\"\\ m\"월\"\\ d\"일\";@");
        TestValid("yyyy-m-d h:mm AM/PM");
        TestValid("yyyy-mm-dd");
        TestValid("yyyy/mm/dd");
        TestValid("yyyy\\-m\\-d\\ hh:mm:ss");
        TestValid("yyyy\\-mm\\-dd");
        TestValid("yyyy\\-mm\\-dd;@");
        TestValid("yyyy\\-mm\\-dd\\ h:mm");
        TestValid("yyyy\\-mm\\-dd\\Thh:mm");
        TestValid("yyyy\\-mm\\-dd\\Thhmmss.000");

        static void TestValid(string format)
        {
            var to = new NumberFormatString(format);
            Assert.That(to.IsValid, Is.True, $"Invalid format: {format}");
        }
    }

    [Test]
    public void Issue541_LocaleFormatStringsDetectedAsDate()
    {
        // Locale-specific format strings containing unquoted CJK / Thai characters
        // should be detected as date/time after the implicit-literal parser fix.

        // ja-jp formats (unquoted characters)
        Assert.That(IsDate("[$-411]ge.m.d"), Is.True);
        Assert.That(IsDate("[$-411]ggge年m月d日"), Is.True);
        Assert.That(IsDate("[$-0411]YYYY 年 M 月"), Is.True);

        // zh-tw / zh-cn time formats (AM/PM equivalent followed by hour/minute)
        Assert.That(IsDate("上午/下午hh\"時\"mm\"分\""), Is.True);
        Assert.That(IsDate("上午/下午h\"时\"mm\"分\""), Is.True);

        static bool IsDate(string formatString)
        {
            var format = new NumberFormatString(formatString);
            return format.IsDateTimeFormat;
        }
    }

    [Test]
    public void Issue541_BuiltinFormatIndicesDetectedAsDate()
    {
        // Verify that the representative format strings stored for locale-specific built-in
        // indices are each detected as date/time (i.e. IsDateTimeFormat = true).
        // These are the ja-jp format strings used as fallbacks for indices 27-36 and 50-58,
        // and the ASCII equivalents used for Thai date indices 71-81.
        string[] expectedDateFormatStrings =
        [
            @"[$-411]ge.m.d",                       // 27, 36, 50, 57
            "[$-411]ggge\"年\"m\"月\"d\"日\"",      // 28, 29, 51, 54, 58
            "m/d/yy",                                // 30
            "yyyy\"年\"m\"月\"d\"日\"",              // 31
            "h\"時\"mm\"分\"",                       // 32
            "h\"時\"mm\"分\"ss\"秒\"",               // 33
            "yyyy\"年\"m\"月\"",                     // 34, 52, 55
            "m\"月\"d\"日\"",                        // 35, 53, 56
            "d/m/yyyy",    // 71
            "d-mmm-yy",    // 72
            "d-mmm",       // 73
            "mmm-yy",      // 74
            "h:mm",        // 75
            "h:mm:ss",     // 76
            "d/m/yyyy h:mm", // 77
            "mm:ss",       // 78
            "mm:ss.0",     // 80
            "d/m/yyyy",    // 81
        ];

        foreach (var formatString in expectedDateFormatStrings)
        {
            var format = new NumberFormatString(formatString);
            Assert.That(format.IsDateTimeFormat, Is.True, $"Format string '{formatString}' not detected as date/time");
        }

        // Thai format 79 uses [h]:mm:ss (elapsed time) → IsTimeSpanFormat, not IsDateTimeFormat
        var format79 = new NumberFormatString("[h]:mm:ss");
        Assert.That(format79.IsTimeSpanFormat, Is.True, "Format '[h]:mm:ss' not detected as TimeSpan");

        // Thai number formats (indices 59-62, 67-70) are NOT date formats.
        string[] expectedNumberFormatStrings = ["0", "0.00", "#,##0", "#,##0.00", "0%", "0.00%", "# ?/?", "# ??/??"];
        foreach (var formatString in expectedNumberFormatStrings)
        {
            var format = new NumberFormatString(formatString);
            Assert.That(format.IsDateTimeFormat, Is.False, $"Format string '{formatString}' incorrectly detected as date/time");
        }
    }

    /// <summary>
    /// Verifies that the format strings produced by the culture-specific conversion (for locales such
    /// as en-US and en-GB) are themselves valid date/time format strings that ExcelDataReader will
    /// recognise as date values rather than raw doubles.
    /// </summary>
    [Test]
    public void Issue461_CultureDerivedFormatStringsAreValidDateFormats()
    {
        // Expected outputs of DatePatternToExcel / TimePatternToExcel for common locales
        Assert.That(IsDateFormatString("m/d/yyyy"), Is.True, "en-US short date (format 14)");
        Assert.That(IsDateFormatString("dd/mm/yyyy"), Is.True, "en-GB short date (format 14)");
        Assert.That(IsDateFormatString("dd.mm.yyyy"), Is.True, "de-DE short date (format 14)");
        Assert.That(IsDateFormatString("d/mmm/yy"), Is.True, "en-US format 15");
        Assert.That(IsDateFormatString("d.mmm.yy"), Is.True, "de-DE format 15");
        Assert.That(IsDateFormatString("d/mmm"), Is.True, "en-US format 16");
        Assert.That(IsDateFormatString("mmm/yy"), Is.True, "en-US format 17");
        Assert.That(IsDateFormatString("m/d/yyyy h:mm AM/PM"), Is.True, "en-US short date+time (format 22)");
        Assert.That(IsDateFormatString("dd/mm/yyyy hh:mm"), Is.True, "en-GB short date+time (format 22)");
        Assert.That(IsDateFormatString("dd.mm.yyyy hh:mm"), Is.True, "de-DE short date+time (format 22)");

        static bool IsDateFormatString(string formatString) =>
            new NumberFormatString(formatString).IsDateTimeFormat;
    }
}