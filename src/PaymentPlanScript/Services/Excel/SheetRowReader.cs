using System.Globalization;
using System.Xml;

namespace PaymentPlanScript.Services.Excel;

// Retina dms-api Infra/FileData/Excel/SheetRowReader.cs ile aynı.
// Hücrenin ham hâli: tip (t), stil (s) ve metin (<v> ya da inline <is>).
internal readonly record struct SheetCell(int Column, string? Type, int StyleIndex, string? Text);

// sheetData'yı satır satır ileri saran akış okuyucusu. r niteliği yoksa satır bir öncekinin +1'i, hücre bir
// öncekinin sağındaki kolon sayılır.
internal sealed class SheetRowReader(XmlReader xml)
{
    private readonly List<SheetCell> _cells = [];
    private int _previousRow;

    public int RowNumber { get; private set; }

    // Satır Excel'de gizli mi (filtre ya da elle gizleme). Ödeme planı okuyucusu kullanmaz; KMH okuyucusu uyarır.
    public bool Hidden { get; private set; }

    public IReadOnlyList<SheetCell> Cells => _cells;

    public bool MoveNext()
    {
        while (xml.Read())
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "row")
            {
                ReadRow();
                return true;
            }

            if (xml.NodeType == XmlNodeType.EndElement && xml.LocalName == "sheetData")
            {
                return false;
            }
        }

        return false;
    }

    private void ReadRow()
    {
        string? reference = xml.GetAttribute("r");
        RowNumber = reference is not null && int.TryParse(reference, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed)
            ? parsed
            : _previousRow + 1;
        _previousRow = RowNumber;
        Hidden = xml.GetAttribute("hidden") is "1" or "true";
        _cells.Clear();

        if (xml.IsEmptyElement)
        {
            return;
        }

        int depth = xml.Depth;
        int previousColumn = -1;
        xml.Read();

        while (!xml.EOF && !(xml.NodeType == XmlNodeType.EndElement && xml.Depth == depth))
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "c")
            {
                SheetCell cell = ReadCell(previousColumn);
                previousColumn = cell.Column;
                _cells.Add(cell);
                xml.Read();
                continue;
            }

            if (xml.NodeType == XmlNodeType.Element)
            {
                xml.Skip();
                continue;
            }

            xml.Read();
        }
    }

    private SheetCell ReadCell(int previousColumn)
    {
        string? reference = xml.GetAttribute("r");
        int column = reference is not null && ExcelReference.TryParseCell(reference, out int parsedColumn, out _)
            ? parsedColumn
            : previousColumn + 1;

        string? type = xml.GetAttribute("t");
        string? style = xml.GetAttribute("s");
        int styleIndex = style is not null && int.TryParse(style, NumberStyles.None, CultureInfo.InvariantCulture, out int s) ? s : 0;

        return new SheetCell(column, type, styleIndex, ReadCellContent());
    }

    private string? ReadCellContent()
    {
        if (xml.IsEmptyElement)
        {
            return null;
        }

        int depth = xml.Depth;
        string? text = null;
        xml.Read();

        while (!xml.EOF && !(xml.NodeType == XmlNodeType.EndElement && xml.Depth == depth))
        {
            if (xml.NodeType == XmlNodeType.Element)
            {
                switch (xml.LocalName)
                {
                    case "v":
                        text = xml.ReadElementContentAsString();
                        continue;
                    case "is":
                        text = RichText.Read(xml);
                        continue;
                    default:
                        xml.Skip();
                        continue;
                }
            }

            xml.Read();
        }

        return text;
    }
}

// A1 referansları — 0 tabanlı kolon, 1 tabanlı satır. Büyük/küçük harf duyarsız.
internal static class ExcelReference
{
    public const int MaxColumns = 16384;

    public static bool TryParseColumn(string text, out int columnIndex)
    {
        columnIndex = -1;
        if (text.Length is 0 or > 3)
        {
            return false;
        }

        int value = 0;
        foreach (char raw in text)
        {
            char c = char.ToUpperInvariant(raw);
            if (c < 'A' || c > 'Z')
            {
                return false;
            }

            value = value * 26 + (c - 'A' + 1);
        }

        if (value > MaxColumns)
        {
            return false;
        }

        columnIndex = value - 1;
        return true;
    }

    public static bool TryParseCell(ReadOnlySpan<char> text, out int columnIndex, out int rowNumber)
    {
        columnIndex = -1;
        rowNumber = 0;

        int i = 0;
        int column = 0;
        while (i < text.Length && char.IsAsciiLetter(text[i]))
        {
            column = column * 26 + (char.ToUpperInvariant(text[i]) - 'A' + 1);
            i++;
            if (i > 3)
            {
                return false;
            }
        }

        if (i == 0 || i == text.Length)
        {
            return false;
        }

        long row = 0;
        for (; i < text.Length; i++)
        {
            if (!char.IsAsciiDigit(text[i]))
            {
                return false;
            }

            row = row * 10 + (text[i] - '0');
            if (row > 1_048_576)
            {
                return false;
            }
        }

        if (row == 0 || column > MaxColumns)
        {
            return false;
        }

        columnIndex = column - 1;
        rowNumber = (int)row;
        return true;
    }
}
