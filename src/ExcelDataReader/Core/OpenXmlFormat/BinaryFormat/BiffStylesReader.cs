using ExcelDataReader.Core.OpenXmlFormat.Records;

namespace ExcelDataReader.Core.OpenXmlFormat.BinaryFormat;

internal sealed class BiffStylesReader(Stream stream) : BiffReader(stream)
{
    private const int Xf = 0x2f;

    private const int CellXfStart = 0x269;
    private const int CellXfEnd = 0x26a;

    private const int CellStyleXfStart = 0x272;
    private const int CellStyleXfEnd = 0x273;

    private const int NumberFormatStart = 0x267;
    private const int NumberFormat = 0x2c;
    private const int NumberFormatEnd = 0x268;

    private bool _inCellXf;
    private bool _inCellStyleXf;
    private bool _inNumberFormat;

    public void Load(IStylesPartSink sink)
    {
        while (TryReadFrame(out var frame))
        {
            switch (frame.Id)
            {
                case CellXfStart:
                    _inCellXf = true;
                    break;
                case CellXfEnd:
                    _inCellXf = false;
                    break;
                case CellStyleXfStart:
                    _inCellStyleXf = true;
                    break;
                case CellStyleXfEnd:
                    _inCellStyleXf = false;
                    break;
                case NumberFormatStart:
                    _inNumberFormat = true;
                    break;
                case NumberFormatEnd:
                    _inNumberFormat = false;
                    break;

                case Xf when _inCellXf:
                case Xf when _inCellStyleXf:
                    {
                        // var flags = frame[14];
                        var extendedFormat = new ExtendedFormat(
                            frame.ReadUInt16(0),
                            frame.ReadUInt16(4),
                            frame.ReadUInt16(2),
                            (frame[13] & 0x10000) != 0,
                            (frame[13] & 0x100000) != 0,
                            (int)(uint)frame[11],
                            (HorizontalAlignment)(frame[12] & 0b111),
                            (VerticalAlignment)(frame[12] >> 3 & 0b111));

                        if (_inCellXf)
                            sink.AddExtendedFormat(extendedFormat);
                        else
                            sink.AddCellStyleExtendedFormat(extendedFormat);
                        break;
                    }

                case NumberFormat when _inNumberFormat:
                    {
                        // Must be between 1 and 255 characters
                        int format = frame.ReadUInt16(0);
                        uint length = frame.ReadUInt32(2);
                        sink.AddNumberFormat(format, GetString(frame, 2 + 4, length));
                        break;
                    }
            }
        }
    }
}