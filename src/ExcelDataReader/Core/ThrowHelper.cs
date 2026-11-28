using System.Diagnostics.CodeAnalysis;
using System.Runtime.CompilerServices;
using System.Xml;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Core;

internal static class ThrowHelper
{
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void ThrowIfNoRowData([NotNull] object? value, object? rowReader)
    {
        if (value == null || rowReader == null)
            ThrowNoRowData();
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static void ThrowIfColumnIndexOutOfRange(int i, int fieldCount)
    {
        if (i < 0 || i >= fieldCount)
            ThrowColumnIndexOutOfRange();
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowBiffRecordSizeArgument()
    {
        throw new ArgumentException(Errors.ErrorBiffRecordSize);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowBiffRecordSize()
    {
        throw new ExcelReaderException(Errors.ErrorBiffRecordSize);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowInvalidBiffRecordSize()
    {
        throw new ExcelReaderException(Errors.ErrorBiffRecordSizeInvalid);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowBiffStringSize()
    {
        throw new ExcelReaderException(Errors.ErrorBiffStringSize);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowEndOfStream()
    {
        throw new EndOfStreamException();
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static CellRange ThrowInvalidCellRange()
    {
        throw new ExcelReaderException("Invalid cell range reference.");
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowArgumentOutOfRange(string paramName)
    {
        throw new ArgumentOutOfRangeException(paramName);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowArgumentOutOfRange(string paramName, string message)
    {
        throw new ArgumentOutOfRangeException(paramName, message);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowArgument(string message, string paramName)
    {
        throw new ArgumentException(message, paramName);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowInvalidOperation(string message)
    {
        throw new InvalidOperationException(message);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowSinglePassRowOrder(string message)
    {
        throw new SinglePassRowOrderException(message);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowIOException(string message)
    {
        throw new IOException(message);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowOverflow(string message)
    {
        throw new OverflowException(message);
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    public static void ThrowXml(string message)
    {
        throw new XmlException(message);
    }

    // IDataRecord specifies IndexOutOfRangeException for invalid field indices; match it for other column accessors.
    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    [SuppressMessage("Usage", "CA2201:Do not raise reserved exception types", Justification = "Match the IDataRecord contract and other column accessors.")]
    private static void ThrowColumnIndexOutOfRange()
    {
        throw new IndexOutOfRangeException();
    }

    [DoesNotReturn]
    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void ThrowNoRowData()
    {
        throw new InvalidOperationException("No data exists for the row/column.");
    }
}
