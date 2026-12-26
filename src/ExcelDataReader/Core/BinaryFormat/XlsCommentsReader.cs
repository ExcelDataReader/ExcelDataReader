using System.Text;
using ExcelDataReader.Exceptions;

namespace ExcelDataReader.Core.BinaryFormat;

internal static class XlsCommentsReader
{
    public static Dictionary<long, CellCommentThread> Load(XlsWorksheet worksheet)
    {
        var workbook = worksheet.Workbook;
        using var stream = XlsBiffStartup.Open(worksheet.Stream, out _, out _, (int)worksheet.DataOffset, workbook.BiffVersion, BIFFTYPE.Worksheet, secretKey: workbook.SecretKey, encryption: workbook.Encryption);
        var result = new Dictionary<long, CellCommentThread>();
        var notes = new Dictionary<int, (int Row, int Column, string Author)>();
        var texts = new Dictionary<int, string>();
        int objectId = -1;
        var isFirstRecord = true;
        while (stream.ReadFrame(out var frame))
        {
            if (frame.XlsId == BIFFRECORDTYPE.EOF)
                break;

            if (!isFirstRecord)
            {
                if (stream.TrySkipEmbeddedChart(frame))
                    continue;

                // Some workbooks omit EOF before beginning another substream.
                if (frame.XlsId == BIFFRECORDTYPE.BOF)
                    break;
            }

            isFirstRecord = false;
            switch (frame.XlsId)
            {
                case BIFFRECORDTYPE.NOTE:
                    if (workbook.BiffVersion < 8)
                    {
                        ReadLegacyNote(stream, frame, worksheet.Encoding, result);
                        break;
                    }

                    int count = frame.ReadUInt16(8);
                    bool wide = (frame.ReadByte(10) & 1) != 0;
                    var authorText = new StringBuilder(count);
                    AppendCharacters(authorText, frame, 11, count, wide);
                    string author = authorText.ToString();
                    int noteId = frame.ReadUInt16(6);
                    Require(!notes.ContainsKey(noteId));
                    notes.Add(noteId, (frame.ReadUInt16(0), frame.ReadUInt16(2), author));
                    break;
                case BIFFRECORDTYPE.OBJ when workbook.BiffVersion >= 8:
                    objectId = -1;
                    Require(frame.Length >= 22 && frame.ReadUInt16(0) == 0x15 && frame.ReadUInt16(2) == 18);
                    if (frame.ReadUInt16(4) == 0x19)
                        objectId = frame.ReadUInt16(6);
                    break;
                case BIFFRECORDTYPE.TXO when objectId >= 0:
                    Require(!texts.ContainsKey(objectId));
                    texts.Add(objectId, ReadText(stream, frame));
                    objectId = -1;
                    break;
            }
        }

        foreach (var note in notes)
        {
            Require(texts.TryGetValue(note.Key, out string? text));
            CommentStore.Add(result, note.Value.Row, note.Value.Column, note.Value.Author, text!);
        }

        return result;
    }

    private static string ReadText(XlsBiffStream stream, BiffFrame frame)
    {
        Require(frame.Length >= 16);
        int remaining = frame.ReadUInt16(10);
        int runBytes = frame.ReadUInt16(12);
        Require(remaining == 0 ? runBytes == 0 : runBytes >= 16 && runBytes % 8 == 0);
        var text = new StringBuilder(remaining);
        while (remaining > 0)
        {
            Require(stream.ReadFrame(out frame) && frame.XlsId == BIFFRECORDTYPE.CONTINUE && frame.Length > 1);
            bool wide = (frame.ReadByte(0) & 1) != 0;
            int bytes = frame.Length - 1;
            Require(!wide || bytes % 2 == 0);
            int characters = bytes / (wide ? 2 : 1);
            Require(characters <= remaining);

            AppendCharacters(text, frame, 1, characters, wide);

            remaining -= characters;
        }

        while (runBytes > 0)
        {
            Require(stream.ReadFrame(out frame) && frame.XlsId == BIFFRECORDTYPE.CONTINUE && frame.Length > 0 && frame.Length <= runBytes);
            runBytes -= frame.Length;
        }

        return text.ToString();
    }

    private static void AppendCharacters(StringBuilder text, BiffFrame frame, int offset, int count, bool wide)
    {
        // Preserve UTF-16 code units even when a surrogate pair crosses records.
        for (int i = 0; i < count; i++)
            text.Append(wide ? (char)frame.ReadUInt16(offset + (i * 2)) : (char)frame.ReadByte(offset + i));
    }

    private static void ReadLegacyNote(XlsBiffStream stream, BiffFrame frame, Encoding encoding, Dictionary<long, CellCommentThread> result)
    {
        int row = frame.ReadUInt16(0);
        Require(row != ushort.MaxValue);
        int column = frame.ReadUInt16(2);
        int remaining = frame.ReadUInt16(4);
        int length = Math.Min(remaining, 2048);
        using var bytes = new MemoryStream();
        while (true)
        {
            Require(frame.Length == length + 6);
            bytes.Write(frame.Bytes, frame.Offset + 6, length);
            remaining -= length;
            if (remaining == 0)
                break;
            Require(stream.ReadFrame(out frame) && frame.XlsId == BIFFRECORDTYPE.NOTE && frame.Length > 6 && frame.ReadUInt16(0) == ushort.MaxValue);
            length = frame.ReadUInt16(4);
            Require(length is > 0 and <= 2048 && length <= remaining);
        }

        CommentStore.Add(result, row, column, null, encoding.GetString(bytes.ToArray()));
    }

    private static void Require(bool condition)
    {
        if (!condition)
            throw new ExcelReaderException("Invalid XLS comment record.");
    }
}