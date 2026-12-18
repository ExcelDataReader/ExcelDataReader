namespace ExcelDataReader.Tests;

public abstract class ExcelWorkbookTestBase : ExcelTestBase
{
    [TestCase(false)]
    [TestCase(true)]
    public void Issue797_EraYearFormatsReturnDates(bool singlePass)
    {
        using var reader = OpenReader(OpenFixtureStream("Issue797_EraYearFormats"), new ExcelReaderConfiguration { SinglePassMode = singlePass });

        foreach (var format in new[] { "e", "ee", "[$-411]e", "[$-411]ggge" })
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetString(0), Is.EqualTo(format));
            Assert.That(reader.GetValue(1), Is.EqualTo(new DateTime(2019, 4, 30, 6, 0, 0)));
            Assert.That(reader.GetValue(2), Is.EqualTo(new DateTime(2019, 5, 1, 6, 0, 0)));
            Assert.That(reader.GetValue(3), Is.EqualTo(new DateTime(2024, 1, 15, 6, 0, 0)));
        }

        foreach (var format in new[] { "General", "0.00E+00", "0\\e", "0\"e\"" })
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetString(0), Is.EqualTo(format));
            Assert.That(reader.GetValue(1), Is.TypeOf<double>().And.EqualTo(43585.25));
            Assert.That(reader.GetValue(2), Is.TypeOf<double>().And.EqualTo(43586.25));
            Assert.That(reader.GetValue(3), Is.TypeOf<double>().And.EqualTo(45306.25));
        }
    }

    [TestCase(false)]
    [TestCase(true)]
    public void Issue788_PreservesDateAndDurationPrecision(bool singlePass)
    {
        using var reader = OpenReader(OpenFixtureStream("Issue788_Precision"), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        for (int pass = 0; pass < 2; pass++)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetValue(1), Is.EqualTo(new DateTime(1899, 12, 31).AddTicks(4000)));
            Assert.That(reader.GetValue(2), Is.EqualTo(TimeSpan.FromSeconds(11)));
            Assert.That(reader.GetValue(3), Is.EqualTo(TimeSpan.FromTicks(-4000)));
            Assert.That(reader.GetValue(4), Is.EqualTo(new DateTime(1899, 12, 31).AddTicks(3219)));
            Assert.That(reader.GetValue(5), Is.EqualTo(0.0004 / 86400));
            Assert.That(reader.Read(), Is.False);
            reader.Reset();
        }
    }

    [Test]
    public void Issue245_CodeName()
    {
        using var reader = OpenReader("ExcelDataset");
        Assert.That(reader.CodeName, Is.EqualTo("Sheet1"));
    }

    [Test]
    public void Issue541_BuiltinFormat55IsDate()
    {
        using var reader = OpenReader("Issue541");
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetValue(0), Is.EqualTo(new DateTime(2021, 1, 15)));
    }

    [TestCase(false)]
    [TestCase(true)]
    public void BuddhistEraYearFormatsAreDates(bool singlePass)
    {
        // Formats: bbbb, bb, b (saved as bb), BBBB (saved as bbbb), bbbb/mm/dd, "Year "bbbb, [$-41E]bbbb/mm/dd, 0\b, 0"b"
        using var reader = OpenReader(OpenFixtureStream("BuddhistEraYear"), new ExcelReaderConfiguration { SinglePassMode = singlePass });
        var date = new DateTime(2024, 1, 15, 6, 0, 0);
        object[] expected = [date, date, date, date, date, date, date, 45306.25, 45306.25];
        foreach (var value in expected)
        {
            Assert.That(reader.Read(), Is.True);
            Assert.That(reader.GetValue(0), Is.EqualTo(value));
        }

        Assert.That(reader.Read(), Is.False);
    }
}
