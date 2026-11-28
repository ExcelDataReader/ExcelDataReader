#nullable enable

using ExcelDataReader.Core;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Tests;

public class DecodedCellMaterializationTests
{
    [TestCase(false)]
    [TestCase(true)]
    public void ValueTagsDistinguishIntegersReferencesAndFormattedStrings(bool date1904)
    {
        Assert.That(Materialize(42, "Literal", 0, date1904), Is.TypeOf<int>().And.EqualTo(42));
        Assert.That(Materialize(42.5, "Literal", 0, date1904), Is.TypeOf<double>().And.EqualTo(42.5));
        Assert.That(Materialize(0U, "SharedString", 14, date1904), Is.Null);
        Assert.That(Materialize(uint.MaxValue, "SharedString", 0, date1904), Is.Null);
        Assert.That(Materialize(0, "Literal", 14, date1904), Is.EqualTo(date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31)));
        Assert.That(Materialize(2, "Literal", 46, date1904), Is.EqualTo(TimeSpan.FromDays(2)));

        const string time = "02:30:00";
        Assert.That(Materialize(time, "Literal", 14, date1904), Is.SameAs(time));
        Assert.That(Materialize(time, "FormattedString", 14, date1904), Is.EqualTo(
            (date1904 ? new DateTime(1904, 1, 1) : new DateTime(1899, 12, 31)).AddHours(2.5)));
        Assert.That(Materialize("P2DT3H", "FormattedString", 46, date1904), Is.EqualTo(TimeSpan.FromHours(51)));
        Assert.That(Materialize("not a date", "FormattedString", 14, date1904), Is.EqualTo("not a date"));
        Assert.That(Materialize("not a duration", "FormattedString", 46, date1904), Is.EqualTo("not a duration"));
        Assert.That(Materialize("_x0041_", "Literal", 0, date1904), Is.EqualTo("_x0041_"));
        Assert.That(Materialize(null, "Literal", 14, date1904), Is.Null);
        Assert.That(Materialize(true, "Literal", 14, date1904), Is.True);
    }

    [TestCase("Issue368_Header.xls", false)]
    [TestCase("Issue368_Ixfe.xls", false)]
    public void LegacyIntegersAndInlineFormatsSurviveReset(string fixture, bool singlePass)
    {
        using var reader = Open(fixture, singlePass);
        Assert.That(reader.Read(), Is.True);
        reader.Reset();
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetValue(2), Is.TypeOf<int>().And.EqualTo(1234));
            Assert.That(reader.GetNumberFormatString(2), Is.EqualTo("00.0"));
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetValue(2), Is.EqualTo(4321));
            Assert.That(reader.GetFieldType(2), Is.EqualTo(fixture == "Issue368_Header.xls" ? typeof(double) : typeof(int)));
            Assert.That(reader.GetNumberFormatString(2), Is.EqualTo("0000.00"));
            while (reader.Read())
            {
            }

            reader.Reset();
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public void SequentialBiff2IntegersKeepInlineNumberFormats(bool singlePass)
    {
        using var reader = Open("Issue368_Formats.xls", singlePass);
        Assert.That(reader.Read(), Is.True);
        reader.Reset();
        for (int pass = 0; pass < 2; pass++)
        {
            for (int row = 0; row < 42; row++)
            {
                Assert.That(reader.Read(), Is.True);
                Assert.That(reader.GetValue(0), Is.TypeOf<int>().And.EqualTo(row % 10));
                Assert.That(reader.GetNumberFormatString(0), Is.EqualTo("\"" + row + "\" 0.00"));
            }

            while (reader.Read())
            {
            }

            reader.Reset();
        }
    }

    [TestCase("Issue368_Header.xls")]
    [TestCase("Issue368_Ixfe.xls")]
    public void NonSequentialLegacyCellsStillRequireIndexedReading(string fixture)
    {
        using var reader = Open(fixture, true);
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            InvalidOperationException exception = Assert.Throws<SinglePassRowOrderException>(() =>
            {
                while (reader.Read())
                {
                }
            });
            Assert.That(exception!.Message, Is.EqualTo("File contains out-of-order cells. Use SinglePassMode = false to read this file."));
            reader.Reset();
        }

        using var fallback = Open(fixture, false);
        int rows = 0;
        while (fallback.Read())
            rows++;
        Assert.That(rows, Is.GreaterThan(0));
    }

    private static IExcelDataReader Open(string fixture, bool singlePass) =>
        ExcelReaderFactory.CreateReader(Configuration.GetTestWorkbook(fixture), new ExcelReaderConfiguration { SinglePassMode = singlePass });

    private static object? Materialize(object? value, string kind, int formatIndex, bool date1904)
    {
        var style = new ExtendedFormat(formatIndex);
        var decoded = kind == "SharedString"
            ? DecodedCellValue.SharedString((uint)value!)
            : new DecodedCellValue(value, (CellValueKind)Enum.Parse(typeof(CellValueKind), kind));
        var cell = new CommonWorkbook().CreateCell(7, decoded, style, CellError.DIV0, date1904);
        Assert.That(cell.ColumnIndex, Is.EqualTo(7));
        Assert.That(cell.EffectiveStyle, Is.SameAs(style));
        Assert.That(cell.Error, Is.EqualTo(CellError.DIV0));
        return cell.Value;
    }
}