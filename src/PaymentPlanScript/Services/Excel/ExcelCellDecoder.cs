using System.Globalization;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace PaymentPlanScript.Services.Excel;

// Retina dms-api Infra/FileData/Excel/ExcelCellDecoder.cs ile aynı kurallar.
//   paylaşımlı / inline / formül metni → string
//   b                                  → bool
//   e                                  → CellErrorValue
//   d (ISO tarih)                      → DateTime
//   sayı + tarih biçimli stil          → DateTime (1904 tarih sistemi dahil)
//   sayı                               → decimal (XML metninden doğrudan; double'a inmez)
internal sealed class ExcelCellDecoder
{
    private static readonly HashSet<uint> BuiltInDateFormats =
    [
        14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58
    ];

    private const double Date1904Offset = 1462;

    private readonly string[] _sharedStrings;
    private readonly bool[] _dateStyles;
    private readonly bool _date1904;

    private ExcelCellDecoder(string[] sharedStrings, bool[] dateStyles, bool date1904)
    {
        _sharedStrings = sharedStrings;
        _dateStyles = dateStyles;
        _date1904 = date1904;
    }

    public static ExcelCellDecoder Create(WorkbookPart workbookPart)
    {
        bool date1904 = workbookPart.Workbook?.WorkbookProperties?.Date1904?.Value ?? false;
        return new ExcelCellDecoder(ReadSharedStrings(workbookPart), ReadDateStyleFlags(workbookPart), date1904);
    }

    public object? Decode(SheetCell cell)
    {
        string? text = cell.Text;

        switch (cell.Type)
        {
            case "s":
                return int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int index)
                    && (uint)index < (uint)_sharedStrings.Length
                        ? _sharedStrings[index]
                        : new CellErrorValue("#SHARED_STRING?");
            case "inlineStr":
            case "str":
                return text;
            case "b":
                return text is "1" or "true";
            case "e":
                return new CellErrorValue(text ?? "#ERROR");
            case "d":
                return DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime iso)
                    ? iso
                    : text;
        }

        if (string.IsNullOrEmpty(text))
        {
            return null;
        }

        if (IsDateStyle(cell.StyleIndex)
            && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial))
        {
            double oa = _date1904 ? serial + Date1904Offset : serial;
            return oa is >= 0 and <= 2958465 ? DateTime.FromOADate(oa) : serial;
        }

        if (decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal number))
        {
            return number;
        }

        return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double big) ? big : text;
    }

    private bool IsDateStyle(int styleIndex)
    {
        return (uint)styleIndex < (uint)_dateStyles.Length && _dateStyles[styleIndex];
    }

    private static string[] ReadSharedStrings(WorkbookPart workbookPart)
    {
        SharedStringTablePart? part = workbookPart.SharedStringTablePart;
        if (part is null)
        {
            return [];
        }

        using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader xml = XmlReader.Create(stream, ExcelXml.SharedStringSettings);

        List<string> strings = [];
        while (!xml.EOF)
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "sst")
            {
                string? unique = xml.GetAttribute("uniqueCount");
                if (int.TryParse(unique, NumberStyles.None, CultureInfo.InvariantCulture, out int capacity))
                {
                    strings.Capacity = Math.Min(capacity, 5_000_000);
                }

                xml.Read();
                continue;
            }

            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "si")
            {
                strings.Add(RichText.Read(xml));
                continue;
            }

            xml.Read();
        }

        return [.. strings];
    }

    private static bool[] ReadDateStyleFlags(WorkbookPart workbookPart)
    {
        Stylesheet? stylesheet = workbookPart.WorkbookStylesPart?.Stylesheet;
        List<CellFormat> formats = stylesheet?.CellFormats?.Elements<CellFormat>().ToList() ?? [];
        if (formats.Count == 0)
        {
            return [];
        }

        HashSet<uint> customDateFormats = [];
        foreach (NumberingFormat numberingFormat in stylesheet?.NumberingFormats?.Elements<NumberingFormat>() ?? [])
        {
            if (numberingFormat.NumberFormatId?.Value is uint id && IsDateFormatCode(numberingFormat.FormatCode?.Value))
            {
                customDateFormats.Add(id);
            }
        }

        bool[] result = new bool[formats.Count];
        for (int i = 0; i < formats.Count; i++)
        {
            uint formatId = formats[i].NumberFormatId?.Value ?? 0;
            result[i] = BuiltInDateFormats.Contains(formatId) || customDateFormats.Contains(formatId);
        }

        return result;
    }

    // Özel biçim kodu tarih/saat mi: tırnaklı metin, [renk]/[koşul] blokları ve kaçışlı karakterler atıldıktan
    // sonra d/m/y/h/s harfi kalıyorsa. [h]/[mm]/[ss] (geçen süre) tarih değil.
    public static bool IsDateFormatCode(string? code)
    {
        if (string.IsNullOrWhiteSpace(code) || code.Equals("General", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        string section = code.Split(';')[0];
        bool inQuote = false;

        for (int i = 0; i < section.Length; i++)
        {
            char c = section[i];

            if (inQuote)
            {
                inQuote = c != '"';
                continue;
            }

            switch (c)
            {
                case '"':
                    inQuote = true;
                    continue;
                case '[':
                    int close = section.IndexOf(']', i + 1);
                    if (close < 0)
                    {
                        return false;
                    }

                    string block = section[(i + 1)..close];
                    if (block.Length > 0 && block.All(ch => char.ToLowerInvariant(ch) is 'h' or 'm' or 's'))
                    {
                        return false;
                    }

                    i = close;
                    continue;
                case '\\':
                case '_':
                case '*':
                    i++;
                    continue;
            }

            if (char.ToLowerInvariant(c) is 'd' or 'm' or 'y' or 'h' or 's')
            {
                return true;
            }
        }

        return false;
    }
}

// Hücrede Excel hata değeri (#DIV/0!, #N/A…) var — dönüştürücü bunu satır hatasına çevirir.
internal sealed record CellErrorValue(string Code)
{
    public override string ToString() => Code;
}

internal static class RichText
{
    // <si> / <is> gövdesinin düz metni: tüm <t>'ler birleştirilir, fonetik okunuş (<rPh>) atlanır.
    // Çıkışta okuyucu elemanın bir sonraki düğümündedir.
    public static string Read(XmlReader xml)
    {
        if (xml.IsEmptyElement)
        {
            xml.Read();
            return string.Empty;
        }

        int depth = xml.Depth;
        StringBuilder? builder = null;
        string? single = null;
        xml.Read();

        while (!xml.EOF && !(xml.NodeType == XmlNodeType.EndElement && xml.Depth == depth))
        {
            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "rPh")
            {
                xml.Skip();
                continue;
            }

            if (xml.NodeType == XmlNodeType.Element && xml.LocalName == "t")
            {
                string part = xml.ReadElementContentAsString();
                if (single is null && builder is null)
                {
                    single = part;
                }
                else
                {
                    builder ??= new StringBuilder(single);
                    builder.Append(part);
                }

                continue;
            }

            xml.Read();
        }

        xml.Read();
        return builder?.ToString() ?? single ?? string.Empty;
    }
}

internal static class ExcelXml
{
    public const long MaxCharactersInSheet = 4_000_000_000L;

    public const long MaxCharactersInSharedStrings = 400_000_000L;

    public const long MaxCharactersInDomPart = 50_000_000L;

    public static readonly XmlReaderSettings StreamSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
        MaxCharactersInDocument = MaxCharactersInSheet,
        CloseInput = false
    };

    public static readonly XmlReaderSettings SharedStringSettings = new()
    {
        DtdProcessing = DtdProcessing.Prohibit,
        XmlResolver = null,
        IgnoreComments = true,
        IgnoreProcessingInstructions = true,
        MaxCharactersInDocument = MaxCharactersInSharedStrings,
        CloseInput = false
    };
}
