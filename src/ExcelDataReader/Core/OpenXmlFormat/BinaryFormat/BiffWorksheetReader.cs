namespace ExcelDataReader.Core.OpenXmlFormat.BinaryFormat;

internal sealed class BiffWorksheetReader(Stream stream, WorksheetReadMode mode, CommonWorkbook workbook, bool date1904 = false) : BiffReader(stream), IWorksheetReader
{
    private const uint Row = 0x00;
    private const uint Blank = 0x01;
    private const uint Number = 0x02;
    private const uint BoolError = 0x03;
    private const uint Bool = 0x04;
    private const uint Float = 0x05;
    private const uint String = 0x06;
    private const uint SharedString = 0x07;
    private const uint FormulaString = 0x08;
    private const uint FormulaNumber = 0x09;
    private const uint FormulaBool = 0x0a;
    private const uint FormulaError = 0x0b;

    private const uint BrtCellRString = 0x3E;
    private const uint SheetDataBegin = 0x91;
    private const uint SheetDataEnd = 0x92;
    private const uint SheetPr = 0x93;
    private const uint SheetDim = 0x94;
    private const uint SheetFormatPr = 0x1E5;
    private const uint Column = 0x3C;
    private const uint HeaderFooter = 0x1DF;
    private const uint MergeCell = 176;

    private int _scanMaxRowIndex = int.MinValue;
    private int _scanMaxColumnIndex = int.MinValue;
    private bool _inSheetData;
    private bool _rowOpen;
    private BiffFrame? _pendingFrame;
    private bool _endOfInput;

    public WorksheetReadStatus Consume<THandler>(ref THandler handler)
        where THandler : struct, IWorksheetHandler
    {
        while (!_endOfInput)
        {
            BiffFrame frame;
            if (_pendingFrame != null)
            {
                frame = _pendingFrame.Value;
                _pendingFrame = null;
            }
            else if (!TryReadFrame(out frame))
            {
                _endOfInput = true;
                if (_rowOpen)
                {
                    _rowOpen = false;
                    if (handler.OnRowEnd() == WorksheetReadControl.Pause)
                        return WorksheetReadStatus.Paused;
                }

                break;
            }

            uint recordId = frame.Id;
            if (_rowOpen && recordId is Row or SheetDataEnd)
            {
                _pendingFrame = frame;
                _rowOpen = false;
                if (handler.OnRowEnd() == WorksheetReadControl.Pause)
                    return WorksheetReadStatus.Paused;
                continue;
            }

            WorksheetReadControl control = WorksheetReadControl.Continue;
            if (recordId == SheetDataBegin)
            {
                _inSheetData = true;
                control = handler.OnSheetDataBegin();
            }
            else if (recordId == SheetDataEnd)
            {
                bool scanCompleted = _inSheetData && mode == WorksheetReadMode.Scan;
                _inSheetData = false;
                if (scanCompleted)
                    control = handler.OnScanResult(_scanMaxRowIndex, _scanMaxColumnIndex);
            }
            else if (_inSheetData)
            {
                if (mode == WorksheetReadMode.Scan)
                    ScanRecord(frame);

                if (recordId == Row)
                {
                    _rowOpen = true;
                    byte flags = frame[11];
                    double? height = (flags & 0b100000) != 0 ? frame.ReadUInt16(8) / 20.0 : null;
                    control = handler.OnRow(frame.ReadInt32(0), (flags & 0b10000) != 0, height);
                }
                else if (mode == WorksheetReadMode.Materialize && !ConsumeCell(frame, ref handler, out control))
                {
                    ReadMetadata(frame, ref handler, out control);
                }
            }
            else if (!ReadMetadata(frame, ref handler, out control))
            {
                // Preserve validation of stray cell records outside sheetData.
                var ignoringHandler = default(IgnoringHandler);
                ConsumeCell(frame, ref ignoringHandler, out _);
            }

            if (control == WorksheetReadControl.Pause)
                return WorksheetReadStatus.Paused;
        }

        return WorksheetReadStatus.EndOfInput;
    }

    public override void Dispose()
    {
        _pendingFrame = null;
        base.Dispose();
    }

    private static bool ReadMetadata<THandler>(BiffFrame frame, ref THandler handler, out WorksheetReadControl control)
        where THandler : struct, IWorksheetHandler
    {
        switch (frame.Id)
        {
            case SheetPr:
                {
                    // Must be between 0 and 31 characters.
                    uint length = frame.ReadUInt32(19);
                    string? codeName = length == 0 ? null : GetString(frame, 23, length);
                    control = handler.OnCodeName(codeName);
                    return true;
                }

            case SheetDim:
                {
                    int fromRow = frame.ReadInt32(0);
                    int toRow = frame.ReadInt32(4);
                    int fromColumn = frame.ReadInt32(8);
                    int toColumn = frame.ReadInt32(12);
                    control = handler.OnDimension(new CellRange(fromColumn, fromRow, toColumn, toRow));
                    return true;
                }

            case SheetFormatPr:
                {
                    double? defaultHeight = (frame[8] & 0b1) != 0 ? frame.ReadUInt16(6) / 20.0 : null;
                    control = handler.OnDefaultRowHeight(defaultHeight);
                    return true;
                }

            case Column:
                {
                    int minimum = frame.ReadInt32(0);
                    int maximum = frame.ReadInt32(4);
                    byte flags = frame[16];
                    double? width = (flags & 0b10) != 0 ? frame.ReadUInt32(8) / 256.0 : null;
                    control = handler.OnColumn(new Column(minimum, maximum, (flags & 0b1) != 0, width));
                    return true;
                }

            case HeaderFooter:
                {
                    byte flags = frame[0];
                    bool differentOddEven = (flags & 1) != 0;
                    bool differentFirst = (flags & 0b10) != 0;
                    int offset = 2;
                    var header = GetNullableString(frame, ref offset);
                    var footer = GetNullableString(frame, ref offset);
                    var headerEven = GetNullableString(frame, ref offset);
                    var footerEven = GetNullableString(frame, ref offset);
                    var headerFirst = GetNullableString(frame, ref offset);
                    var footerFirst = GetNullableString(frame, ref offset);
                    var value = new HeaderFooter(differentFirst, differentOddEven)
                    {
                        FirstHeader = headerFirst,
                        FirstFooter = footerFirst,
                        OddHeader = header,
                        OddFooter = footer,
                        EvenHeader = headerEven,
                        EvenFooter = footerEven,
                    };
                    control = handler.OnHeaderFooter(value);
                    return true;
                }

            case MergeCell:
                {
                    int fromRow = frame.ReadInt32(0);
                    int toRow = frame.ReadInt32(4);
                    int fromColumn = frame.ReadInt32(8);
                    int toColumn = frame.ReadInt32(12);
                    control = handler.OnMergeCell(new CellRange(fromColumn, fromRow, toColumn, toRow));
                    return true;
                }

            default:
                control = WorksheetReadControl.Continue;
                return false;
        }
    }

    private bool ConsumeCell<THandler>(BiffFrame frame, ref THandler handler, out WorksheetReadControl control)
        where THandler : struct, IWorksheetHandler
    {
        control = WorksheetReadControl.Continue;
        DecodedCellValue value = default;
        CellError? error = null;
        switch (frame.Id)
        {
            case Blank:
                break;
            case BoolError:
            case FormulaError:
                error = (CellError)frame[8];
                break;
            case Number:
                value = new DecodedCellValue(GetRkNumber(frame, 8));
                break;
            case Bool:
            case FormulaBool:
                value = new DecodedCellValue(frame[8] == 1);
                break;
            case FormulaNumber:
            case Float:
                value = new DecodedCellValue(BitConverter.Int64BitsToDouble(frame.ReadInt64(8)));
                break;
            case String:
            case FormulaString:
                value = new DecodedCellValue(GetString(frame, 12, frame.ReadUInt32(8)), CellValueKind.FormattedString);
                break;
            case BrtCellRString:
                value = new DecodedCellValue(GetString(frame, 13, frame.ReadUInt32(9)), CellValueKind.FormattedString);
                break;
            case SharedString:
                value = DecodedCellValue.SharedString(frame.ReadUInt32(8));
                break;
            default:
                return false;
        }

        int style = (int)(frame.ReadUInt32(4) & 0xffffff);
        var cell = workbook.CreateCell((int)frame.ReadUInt32(0), value, workbook.GetEffectiveCellStyle(style, 0), error, date1904);
        control = handler.OnCell(in cell);
        return true;
    }

    private void ScanRecord(BiffFrame frame)
    {
        uint recordId = frame.Id;
        if (recordId == Row)
        {
            int rowIndex = frame.ReadInt32(0);
            if (rowIndex > _scanMaxRowIndex)
                _scanMaxRowIndex = rowIndex;

            return;
        }

        if (recordId is Blank)
            return;

        if (recordId is Number or Float or String or SharedString or FormulaNumber or FormulaString or FormulaBool or BrtCellRString or Bool or BoolError or FormulaError)
        {
            int column = (int)frame.ReadUInt32(0);
            if (column > _scanMaxColumnIndex)
                _scanMaxColumnIndex = column;
        }
    }

    private readonly struct IgnoringHandler : IWorksheetHandler
    {
        public WorksheetReadControl OnDimension(CellRange range) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnCodeName(string? codeName) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnDefaultRowHeight(double? height) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnColumn(Column column) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnMergeCell(CellRange range) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnHeaderFooter(HeaderFooter headerFooter) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnSheetDataBegin() => WorksheetReadControl.Continue;

        public WorksheetReadControl OnScanResult(int maxRowIndex, int maxColumnIndex) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnRow(int index, bool hidden, double? height) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnCell(in Cell cell) => WorksheetReadControl.Continue;

        public WorksheetReadControl OnRowEnd() => WorksheetReadControl.Continue;
    }
}