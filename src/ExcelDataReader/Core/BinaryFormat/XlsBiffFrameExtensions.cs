namespace ExcelDataReader.Core.BinaryFormat;

internal static class XlsBiffFrameExtensions
{
    extension(BiffFrame frame)
    {
        public BIFFRECORDTYPE XlsId => (BIFFRECORDTYPE)frame.Id;

        public bool IsCell => frame.XlsId switch
        {
            BIFFRECORDTYPE.NUMBER or BIFFRECORDTYPE.NUMBER_OLD or
            BIFFRECORDTYPE.LABELSST or BIFFRECORDTYPE.RK or BIFFRECORDTYPE.MULRK or
            BIFFRECORDTYPE.BOOLERR or BIFFRECORDTYPE.BOOLERR_OLD or
            BIFFRECORDTYPE.INTEGER or BIFFRECORDTYPE.INTEGER_OLD or
            BIFFRECORDTYPE.LABEL or BIFFRECORDTYPE.LABEL_V2 or BIFFRECORDTYPE.RSTRING or
            BIFFRECORDTYPE.FORMULA or BIFFRECORDTYPE.FORMULA_V3 or BIFFRECORDTYPE.FORMULA_V4 or
            BIFFRECORDTYPE.BLANK or BIFFRECORDTYPE.BLANK_OLD or BIFFRECORDTYPE.MULBLANK => true,
            _ => false,
        };

        public bool IsEmptyCell => frame.XlsId is BIFFRECORDTYPE.BLANK or BIFFRECORDTYPE.BLANK_OLD or BIFFRECORDTYPE.MULBLANK;

        public ushort RowIndex => frame.ReadUInt16(0);

        public ushort ColumnIndex => frame.ReadUInt16(2);

        public ushort LastColumnIndex => frame.ReadUInt16(frame.Length - 2);

        public void ReadRowHeight(out bool useDefaultHeight, out int height)
        {
            var heightBits = frame.ReadUInt16(6);
            useDefaultHeight = (heightBits & 0x8000) != 0;
            height = heightBits & 0x7FFFF;
            if (frame.XlsId != BIFFRECORDTYPE.ROW_V2 && (frame.ReadUInt16(12) & 0x20) != 0)
                height = 0;
        }
    }
}
