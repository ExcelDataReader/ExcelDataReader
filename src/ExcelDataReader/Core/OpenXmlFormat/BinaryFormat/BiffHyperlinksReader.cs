using System.Text;
using ExcelDataReader.Core;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Core.OpenXmlFormat.BinaryFormat;

internal sealed class BiffHyperlinksReader(Stream stream, IReadOnlyDictionary<string, string> relationships) : BiffReader(stream)
{
    private const uint BrtHLink = 494;

    public HyperlinkStore Load()
    {
        var result = new HyperlinkStore();
        while (TryReadFrame(out var frame))
        {
            if (frame.Id != BrtHLink)
                continue;

            int length = frame.Length;
            int offset = 0;
            Require(length >= 16);
            uint fromRow = frame.ReadUInt32(offset);
            uint toRow = frame.ReadUInt32(offset + 4);
            uint fromColumn = frame.ReadUInt32(offset + 8);
            uint toColumn = frame.ReadUInt32(offset + 12);
            offset += 16;
            Require(fromRow <= toRow && toRow < 1048576 &&
                fromColumn <= toColumn && toColumn < 16384);
            var range = new CellRange((int)fromColumn, (int)fromRow, (int)toColumn, (int)toRow);

            string? relationshipId = ReadNullableWideString(frame, length, ref offset);
            string location = ReadWideString(frame, length, ref offset);
            string tooltip = ReadWideString(frame, length, ref offset);
            _ = ReadWideString(frame, length, ref offset);
            Require(offset == length);

            string? address;
            if (relationshipId is { Length: > 0 })
            {
                if (!relationships.TryGetValue(relationshipId, out var target))
                    continue;
                address = HyperlinkStore.JoinAddress(target, location);
            }
            else
            {
                address = HyperlinkStore.JoinAddress(null, location);
                if (location.Length == 0 && tooltip.Length == 0)
                    continue;
            }

            result.Add(range, new CellHyperlink(address, tooltip.Length == 0 ? null : tooltip));
        }

        return result;
    }

    private static string? ReadNullableWideString(BiffFrame frame, int length, ref int offset)
    {
        RequireRemaining(length, offset, 4);
        uint characters = frame.ReadUInt32(offset);
        offset += 4;
        if (characters == uint.MaxValue)
            return null;
        Require(characters <= 255);
        string value = ReadCharacters(frame, length, ref offset, characters);
        Require(!value.Contains('\0'));
        return value;
    }

    private static string ReadWideString(BiffFrame frame, int length, ref int offset)
    {
        RequireRemaining(length, offset, 4);
        uint characters = frame.ReadUInt32(offset);
        offset += 4;
        Require(characters != uint.MaxValue);
        return ReadCharacters(frame, length, ref offset, characters);
    }

    private static string ReadCharacters(BiffFrame frame, int length, ref int offset, uint characters)
    {
        Require(characters <= (length - offset) / 2);
        int byteLength = (int)characters * 2;
        string value = Encoding.Unicode.GetString(frame.Bytes, frame.Offset + offset, byteLength);
        offset += byteLength;
        return value;
    }

    private static void RequireRemaining(int length, int offset, int required) =>
        Require(offset <= length && required <= length - offset);

    private static void Require(bool condition)
    {
        if (!condition)
            throw new ExcelReaderException("Invalid binary hyperlink record.");
    }
}
