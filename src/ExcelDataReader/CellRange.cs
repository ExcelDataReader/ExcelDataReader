using ExcelDataReader.Core;

namespace ExcelDataReader;

/// <summary>
/// A range for cells using 0 index positions. 
/// </summary>
/// <param name="FromColumn">The column the range starts in.</param>
/// <param name="FromRow">The row the range starts in.</param>
/// <param name="ToColumn">The column the range ends in.</param>
/// <param name="ToRow">The row the range ends in.</param>
public sealed record CellRange(int FromColumn, int FromRow, int ToColumn, int ToRow)
{
    /// <inheritsdoc/>
    public override string ToString() => $"{FromRow}, {ToRow}, {FromColumn}, {ToColumn}";

    internal static CellRange Parse(string range)
    {
        int index = range.IndexOf(':');
        if (index < 0)
        {
            if (ReferenceHelper.ParseReference(range.AsSpan(), out int column, out int row))
                return new(column - 1, row - 1, column - 1, row - 1);

            return ThrowHelper.ThrowInvalidCellRange();
        }

        if (range.IndexOf(':', index + 1) >= 0)
            return ThrowHelper.ThrowInvalidCellRange();

        ReadOnlySpan<char> span = range.AsSpan();
        if (!ReferenceHelper.ParseReference(span[..index], out int fromColumn, out int fromRow) ||
            !ReferenceHelper.ParseReference(span[(index + 1)..], out int toColumn, out int toRow))
            return ThrowHelper.ThrowInvalidCellRange();

        // 0 indexed vs 1 indexed
        return new(fromColumn - 1, fromRow - 1, toColumn - 1, toRow - 1);
    }
}