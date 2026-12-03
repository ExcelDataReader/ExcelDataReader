using ExcelDataReader.Core.OpenXmlFormat.Records;

namespace ExcelDataReader.Core.OpenXmlFormat.BinaryFormat;

internal sealed class BiffWorkbookReader(Stream stream, Dictionary<string, string> worksheetRels) : BiffReader(stream)
{
    private const int WorkbookPr = 0x99;
    private const int Sheet = 0x9C;
    private const int BrtBookView = 0x9e;

    private readonly Dictionary<string, string> _worksheetRels = worksheetRels;

    private enum SheetVisibility : byte
    {
        Visible = 0x0,
        Hidden = 0x1,
        VeryHidden = 0x2
    }

    public void Load(IWorkbookPartSink sink)
    {
        while (TryReadFrame(out var frame))
        {
            switch (frame.Id)
            {
                case WorkbookPr:
                    sink.SetDate1904((frame[0] & 0x01) == 1);
                    break;
                case Sheet: // BrtBundleSh
                    sink.AddSheet(ReadSheet(frame));
                    break;
                case BrtBookView:
                    sink.SetActiveSheet((int)frame.ReadUInt32(24));
                    break;
            }
        }
    }

    private SheetRecord ReadSheet(BiffFrame frame)
    {
        var state = (SheetVisibility)frame.ReadUInt32(0) switch
        {
            SheetVisibility.Hidden => "hidden",
            SheetVisibility.VeryHidden => "veryhidden",
            _ => "visible"
        };

        uint id = frame.ReadUInt32(4);

        int offset = 8;
        string? rid = GetNullableString(frame, ref offset);

        // Must be between 1 and 31 characters
        uint nameLength = frame.ReadUInt32(offset);
        string name = GetString(frame, offset + 4, nameLength);

        return new SheetRecord(name, id, rid, state, rid != null ? _worksheetRels.GetValueOrDefault(rid) : null);
    }
}