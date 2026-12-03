using System.Text;

namespace ExcelDataReader.Core.BinaryFormat;

// Both scheduling policies consume frames here before the transport can reuse their bytes.
internal sealed class XlsWorksheetCellDecoder(XlsWorksheet worksheet)
{
    public static int GetLastDefinedColumn(BiffFrame frame) =>
        frame.IsEmptyCell ? -1 : frame.XlsId == BIFFRECORDTYPE.MULRK ? frame.LastColumnIndex : frame.ColumnIndex;

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    public Cell Decode(XlsBiffStream stream, BiffFrame frame, ushort? ixfe, int column)
    {
        if (frame.XlsId == BIFFRECORDTYPE.MULRK)
        {
            int styleOffset = 4 + 6 * (column - frame.ColumnIndex);
            int valueOffset = styleOffset + 2;
            ushort xf = styleOffset > frame.Length - 2 ? (ushort)0 : frame.ReadUInt16(styleOffset);
            var style = worksheet.Workbook.GetEffectiveCellStyle(xf, GetFormat(frame));
            double number = valueOffset > frame.Length ? 0 : DecodeRk(frame.ReadUInt32(valueOffset));
            return worksheet.Workbook.CreateCell(column, new DecodedCellValue(number), style, null, worksheet.IsDate1904);
        }

        var effectiveStyle = worksheet.Workbook.GetEffectiveCellStyle(GetXfIndex(frame, ixfe), GetFormat(frame));
        CellError? error = null;
        var value = frame.XlsId switch
        {
            BIFFRECORDTYPE.NUMBER or BIFFRECORDTYPE.NUMBER_OLD => new DecodedCellValue(frame.ReadDouble(frame.XlsId == BIFFRECORDTYPE.NUMBER_OLD ? 7 : 6)),
            BIFFRECORDTYPE.LABELSST => DecodedCellValue.SharedString(frame.ReadUInt32(6)),
            BIFFRECORDTYPE.RK => new DecodedCellValue(DecodeRk(frame.ReadUInt32(6))),
            BIFFRECORDTYPE.BOOLERR => DecodeBoolErr(frame, 6, 7, out error),
            BIFFRECORDTYPE.BOOLERR_OLD => DecodeBoolErr(frame, 7, 8, out error),
            BIFFRECORDTYPE.INTEGER or BIFFRECORDTYPE.INTEGER_OLD => new DecodedCellValue((int)frame.ReadUInt16(frame.XlsId == BIFFRECORDTYPE.INTEGER_OLD ? 7 : 6)),
            BIFFRECORDTYPE.LABEL or BIFFRECORDTYPE.LABEL_V2 or BIFFRECORDTYPE.RSTRING =>
                new DecodedCellValue(GetLabelValue(frame, effectiveStyle)),
            BIFFRECORDTYPE.FORMULA or BIFFRECORDTYPE.FORMULA_V3 or BIFFRECORDTYPE.FORMULA_V4 =>
                new DecodedCellValue(GetFormulaValue(stream, frame, out error, effectiveStyle)),
            _ => default,
        };
        return worksheet.Workbook.CreateCell(column, value, effectiveStyle, error, worksheet.IsDate1904);
    }

    private static bool IsBiff2Cell(BiffFrame frame) =>
        frame.XlsId is BIFFRECORDTYPE.NUMBER_OLD or BIFFRECORDTYPE.INTEGER_OLD or BIFFRECORDTYPE.LABEL_V2 or BIFFRECORDTYPE.BLANK_OLD or BIFFRECORDTYPE.BOOLERR_OLD;

    private static ushort GetFormat(BiffFrame frame) => IsBiff2Cell(frame) ? (ushort)(frame.ReadByte(5) & 0x3f) : (ushort)0;

    private static double DecodeRk(uint rk)
    {
        double number = (rk & 2) != 0
            ? (int)rk >> 2
            : BitConverter.Int64BitsToDouble((long)(rk & 0xfffffffc) << 32);
        return (rk & 1) != 0 ? number / 100 : number;
    }

    private static DecodedCellValue DecodeBoolErr(BiffFrame frame, int valueOffset, int typeOffset, out CellError? error)
    {
        error = null;
        var value = frame.ReadByte(valueOffset);
        if (frame.ReadByte(typeOffset) == 0)
            return new DecodedCellValue(value != 0);

        error = (CellError)value;
        return default;
    }

    private object? GetFormulaValue(XlsBiffStream stream, BiffFrame frame, out CellError? error, ExtendedFormat style)
    {
        error = null;
        if (worksheet.Workbook.BiffVersion == 2)
            return frame.ReadDouble(7);

        if (frame.ReadUInt16(12) != 0xFFFF)
            return frame.ReadDouble(6);

        var formulaValueByte1 = frame.ReadByte(6);
        var formulaValueByte3 = frame.ReadByte(8);
        switch (formulaValueByte1)
        {
            case 0x00:
                return worksheet.Workbook.BiffVersion == 8
                    ? XlsFormulaStringReader.ReadBiff8(stream)
                    : XlsFormulaStringReader.ReadLegacy(stream, worksheet.Workbook.BiffVersion, GetEncoding(style));

            case 0x01:
                return Helpers.BoxBoolean(formulaValueByte3 != 0);
            case 0x02:
                error = (CellError)formulaValueByte3;
                return null;
            case 0x03:
                return string.Empty;
            default:
                return null;
        }
    }

    private string GetLabelValue(BiffFrame frame, ExtendedFormat style)
    {
        int biffVersion = worksheet.Workbook.BiffVersion;
        int offset;
        int characterCount;
        bool unicode;
        switch (frame.XlsId)
        {
            case BIFFRECORDTYPE.LABEL_V2:
                offset = 7;
                characterCount = frame.ReadByte(offset);
                unicode = false;
                break;
            case BIFFRECORDTYPE.LABEL when biffVersion is >= 2 and <= 5:
            case BIFFRECORDTYPE.RSTRING when biffVersion is >= 2 and <= 5:
                offset = 6;
                characterCount = frame.ReadUInt16(offset);
                unicode = false;
                break;
            case BIFFRECORDTYPE.LABEL when biffVersion == 8:
            case BIFFRECORDTYPE.RSTRING when biffVersion == 8:
                offset = 6;
                characterCount = frame.ReadUInt16(offset);
                unicode = true;
                break;
            default:
                throw new ArgumentException("Unexpected BIFF version " + biffVersion);
        }

        if (unicode)
        {
            if (characterCount == 0)
                return string.Empty;

            bool multiByte = (frame.ReadByte(offset + 2) & 1) != 0;
            int start = offset + 3;
            int byteCount = multiByte ? characterCount * 2 : characterCount;
            if (frame.Length - start < byteCount)
                ThrowHelper.ThrowBiffStringSize();

            if (multiByte)
                return Encoding.Unicode.GetString(frame.Bytes, frame.Offset + start, byteCount);

            return EncodingHelper.DecodeLatin1(frame.Bytes, frame.Offset + start, characterCount);
        }

        Encoding encoding = GetEncoding(style);
        offset += frame.XlsId == BIFFRECORDTYPE.LABEL_V2 ? 1 : 2;
        int count = characterCount * (Helpers.IsSingleByteEncoding(encoding) ? 1 : 2);
        if (frame.Length - offset < count)
            ThrowHelper.ThrowBiffStringSize();
        return encoding.GetString(frame.Bytes, frame.Offset + offset, count);
    }

    private System.Text.Encoding GetEncoding(ExtendedFormat style)
    {
        var index = style.FontIndex;
        return (index >= 0 && index < worksheet.Workbook.Fonts.Count
            ? worksheet.Workbook.Fonts[index].ByteStringEncoding
            : null) ?? worksheet.Encoding;
    }

    private int GetXfIndex(BiffFrame cell, ushort? ixfe)
    {
        ushort xFormat = IsBiff2Cell(cell) ? (ushort)(cell.ReadByte(4) & 0x3f) : cell.ReadUInt16(4);
        if (worksheet.Workbook.BiffVersion != 2)
            return xFormat;

        return xFormat switch
        {
            63 when ixfe != null => ixfe.Value,
            > 63 => -1,
            { } when xFormat < worksheet.Workbook.ExtendedFormats.Count => xFormat,
            _ => -1,
        };
    }
}