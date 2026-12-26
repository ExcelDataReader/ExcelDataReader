#nullable enable

using System.Text;

namespace ExcelDataReader.Tests;

public sealed class XlsEmbeddedChartTests
{
    private const ushort WorksheetType = 0x10;
    private const ushort ChartType = 0x20;

    [Test]
    public void MergedCellsAfterChartsAreFilled()
    {
        using var reader = Open(writer =>
        {
            Bof(writer, WorksheetType);
            Number(writer, 0, 0, 1);
            Number(writer, 1, 1, 2);
            Chart(writer);
            Chart(writer);
            MergeCells(writer, 0, 1, 0, 0);
            Eof(writer);
        });

        Assert.That(reader.MergeCells, Is.EqualTo(new[] { new CellRange(0, 0, 0, 1) }));
        var table = reader.AsDataSet(new ExcelDataSetConfiguration
        {
            ConfigureDataTable = _ => new ExcelDataTableConfiguration { FillMergedCellsValue = true },
        }).Tables[0];
        Assert.That(table.Rows[1].ItemArray, Is.EqualTo(new object[] { 1.0, 2.0 }));
    }

    [Test]
    public void CommentAfterChartIsRead([Values] bool singlePass)
    {
        using var reader = Open(
            writer =>
            {
                Bof(writer, WorksheetType);
                Number(writer, 0, 0, 1);
                CommentText(writer, 7, "note");
                Chart(writer);
                Note(writer, 7);
                Eof(writer);
            },
            singlePass);

        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetComment(0)?.Messages[0].Text, Is.EqualTo("note"));
    }

    [Test]
    public void CellsCachedInChartAreNotWorksheetCells([Values] bool singlePass)
    {
        using var reader = Open(
            writer =>
            {
                Bof(writer, WorksheetType);
                Number(writer, 0, 0, 1);
                Chart(writer);
                Number(writer, 1, 0, 2);
                Eof(writer);
            },
            singlePass);

        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(1));
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(2));
        Assert.That(reader.FieldCount, Is.EqualTo(1));
        Assert.That(reader.Read(), Is.False);
    }

    [Test]
    public void WorksheetWithoutEofEndsAtNextWorksheet([Values] bool singlePass)
    {
        using var reader = Open(
            writer =>
            {
                Bof(writer, WorksheetType);
                Number(writer, 0, 0, 1);
                Chart(writer);
                Bof(writer, WorksheetType);
                Number(writer, 1, 0, 2);
                MergeCells(writer, 0, 1, 0, 0);
                Eof(writer);
            },
            singlePass);

        Assert.That(reader.MergeCells, Is.Empty);
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(1));
        Assert.That(reader.Read(), Is.False);
    }

    [Test]
    public void ChartWithoutEofDoesNotHideNextWorksheet([Values] bool singlePass)
    {
        using var reader = Open(
            writer =>
            {
                Bof(writer, WorksheetType);
                Number(writer, 0, 0, 1);
                Bof(writer, ChartType);
                Number(writer, 0, 0, 99);
                SecondWorksheet(writer);
            },
            singlePass);

        AssertOnlyFirstWorksheet(reader, 1);
    }

    [Test]
    public void ChartSheetEndsAtItsEof()
    {
        using var reader = Open(
            writer =>
            {
                Bof(writer, 0x5);
                Record(writer, 0x85, data =>
                {
                    // The sheet starts after this 13-byte record and a 4-byte EOF.
                    data.Write((int)writer.BaseStream.Position + 13 + 4);
                    data.Write((ushort)0);
                    data.Write((byte)1);
                    data.Write((byte)0);
                    data.Write((byte)'A');
                });
                Eof(writer);
                Bof(writer, ChartType);
                Number(writer, 0, 0, 99);
                Eof(writer);
                SecondWorksheet(writer);
            },
            singlePass: true);

        AssertOnlyFirstWorksheet(reader, 99);
    }

    [Test]
    public void WorksheetWithoutEofBeforeChartSheetEndsThere([Values] bool singlePass)
    {
        using var reader = Open(
            writer =>
            {
                Bof(writer, WorksheetType);
                Number(writer, 0, 0, 1);
                Chart(writer);
                SecondWorksheet(writer);
            },
            singlePass);

        AssertOnlyFirstWorksheet(reader, 1);
    }

    private static void SecondWorksheet(BinaryWriter writer)
    {
        Bof(writer, WorksheetType);
        Number(writer, 0, 0, 2);
        CommentText(writer, 7, "second");
        Chart(writer);
        Number(writer, 1, 0, 2);
        MergeCells(writer, 0, 1, 0, 0);
        Note(writer, 7);
        Eof(writer);
    }

    private static void AssertOnlyFirstWorksheet(IExcelDataReader reader, double value)
    {
        Assert.That(reader.MergeCells, Is.Empty);
        Assert.That(reader.Read(), Is.True);
        Assert.That(reader.GetDouble(0), Is.EqualTo(value));
        Assert.That(reader.GetComment(0), Is.Null);
        Assert.That(reader.Read(), Is.False);
    }

    private static IExcelDataReader Open(Action<BinaryWriter> write, bool singlePass = false)
    {
        using var output = new MemoryStream();
        using (var writer = new BinaryWriter(output, Encoding.Unicode, leaveOpen: true))
            write(writer);
        return ExcelReaderFactory.CreateReader(new MemoryStream(output.ToArray()), new ExcelReaderConfiguration { SinglePassMode = singlePass });
    }

    private static void Chart(BinaryWriter writer)
    {
        Bof(writer, ChartType);

        // A chart caches the values of its series in cell records.
        Number(writer, 0, 0, 99);
        Number(writer, 5, 3, 99);
        Eof(writer);
    }

    private static void Bof(BinaryWriter writer, ushort type) => Record(writer, 0x809, data =>
    {
        data.Write((ushort)0x600);
        data.Write(type);
        data.Write(new byte[12]);
    });

    private static void Eof(BinaryWriter writer) => Record(writer, 0xA, _ => { });

    private static void Number(BinaryWriter writer, int row, int column, double value) => Record(writer, 0x203, data =>
    {
        data.Write((ushort)row);
        data.Write((ushort)column);
        data.Write((ushort)0);
        data.Write(value);
    });

    private static void MergeCells(BinaryWriter writer, int fromRow, int toRow, int fromColumn, int toColumn) => Record(writer, 0xE5, data =>
    {
        data.Write((ushort)1);
        data.Write((ushort)fromRow);
        data.Write((ushort)toRow);
        data.Write((ushort)fromColumn);
        data.Write((ushort)toColumn);
    });

    private static void CommentText(BinaryWriter writer, int objectId, string text)
    {
        Record(writer, 0x5D, data =>
        {
            data.Write((ushort)0x15);
            data.Write((ushort)18);
            data.Write((ushort)0x19);
            data.Write((ushort)objectId);
            data.Write(new byte[18]);
        });
        Record(writer, 0x1B6, data =>
        {
            data.Write(new byte[10]);
            data.Write((ushort)text.Length);
            data.Write((ushort)16);
            data.Write(0);
        });
        Record(writer, 0x3C, data =>
        {
            data.Write((byte)0);
            data.Write(Encoding.ASCII.GetBytes(text));
        });
        Record(writer, 0x3C, data => data.Write(new byte[16]));
    }

    private static void Note(BinaryWriter writer, int objectId) => Record(writer, 0x1C, data =>
    {
        data.Write(new byte[6]);
        data.Write((ushort)objectId);
        data.Write((ushort)1);
        data.Write((byte)0);
        data.Write((byte)'A');
        data.Write((byte)0);
    });

    private static void Record(BinaryWriter writer, ushort id, Action<BinaryWriter> write)
    {
        using var payload = new MemoryStream();
        using (var data = new BinaryWriter(payload, Encoding.Unicode, leaveOpen: true))
            write(data);
        writer.Write(id);
        writer.Write((ushort)payload.Length);
        writer.Write(payload.ToArray());
    }
}
