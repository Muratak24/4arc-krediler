using System.Globalization;
using System.Text;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using PaymentPlanScript.Services.Excel;

namespace PaymentPlanScript.Services.Kmh;

internal sealed record KmhRateExcelRow(int RowNumber, bool Hidden, long BranchCode, long AccountNumber, long AccountSuffix, decimal Rate);

internal sealed class KmhRateExcelResult
{
    public List<KmhRateExcelRow> Rows { get; } = [];

    public List<PaymentPlanExcelError> Errors { get; } = [];
}

// İş biriminin KMH faiz düzeltme listesi: ilk sayfa, 1. satır başlık, 2. satırdan itibaren her satır bir hesap.
// Yalnız A (şube), B (hesap no), C (ek no) ve E (faiz oranı) okunur; diğer kolonlar (limit, müşteri adı, ürün…)
// okunmaz. Başlıklar kontrol edilir: kolonlar kaymışsa yanlış oran yazılmasın diye dosya reddedilir.
// İlk boş satırda okuma biter.
internal static class KmhRateExcelReader
{
    public const int HeaderRowNumber = 1;
    public const int MaxRows = 20_000;
    private const int MaxErrors = 1000;

    internal sealed record Column(string Letter, string Code, string Header, FieldDataType DataType);

    public static readonly Column[] Columns =
    [
        new("A", "BranchCode", "ŞUBE", FieldDataType.Integer),
        new("B", "AccountNumber", "HESAP NO", FieldDataType.Integer),
        new("C", "AccountSuffix", "EK NO", FieldDataType.Integer),
        new("E", "Rate", "FAİZ ORANI", FieldDataType.Decimal),
    ];

    public static KmhRateExcelResult Read(Stream content)
    {
        using SpreadsheetDocument document = PaymentPlanExcelReader.OpenDocument(content);
        WorkbookPart workbookPart = document.WorkbookPart
            ?? throw PaymentPlanExcelReader.Fail("FILE_DATA_FILE_UNREADABLE", "Dosyada çalışma kitabı yok.");

        WorksheetPart worksheetPart = PaymentPlanExcelReader.ResolveFirstWorksheet(workbookPart);
        ExcelCellDecoder decoder = ExcelCellDecoder.Create(workbookPart);
        int[] columnIndexes = [.. Columns.Select(c => ColumnIndex(c.Letter))];

        KmhRateExcelResult result = new();
        using Stream stream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader xml = XmlReader.Create(stream, ExcelXml.StreamSettings);
        SheetRowReader rows = new(xml);

        bool headerPending = true;
        int lastRow = 0;
        while (rows.MoveNext())
        {
            object?[] raw = new object?[Columns.Length];
            foreach (SheetCell cell in rows.Cells)
            {
                int index = Array.IndexOf(columnIndexes, cell.Column);
                if (index >= 0)
                {
                    raw[index] = decoder.Decode(cell);
                }
            }

            if (headerPending)
            {
                if (rows.RowNumber != HeaderRowNumber)
                {
                    throw PaymentPlanExcelReader.Fail("FILE_DATA_HEADER_NOT_FOUND", $"Başlık satırı ({HeaderRowNumber}) boş.");
                }

                EnsureHeader(raw);
                headerPending = false;
                lastRow = rows.RowNumber;
                continue;
            }

            // Excel boş satırları XML'e yazmaz: numaradaki sıçrama arada boş satır olduğunu gösterir.
            if (rows.RowNumber > lastRow + 1 || IsEmpty(raw))
            {
                break;
            }

            lastRow = rows.RowNumber;
            ReadRow(rows.RowNumber, rows.Hidden, raw, result);

            if (result.Errors.Count > MaxErrors)
            {
                break;
            }

            if (result.Rows.Count > MaxRows)
            {
                throw PaymentPlanExcelReader.Fail("FILE_DATA_TOO_MANY_ROWS", $"Dosya {MaxRows} hesaptan fazla satır içeriyor.");
            }
        }

        if (headerPending)
        {
            throw PaymentPlanExcelReader.Fail("FILE_DATA_HEADER_NOT_FOUND", $"Başlık satırı ({HeaderRowNumber}) sayfada yok.");
        }

        return result;
    }

    private static void ReadRow(int rowNumber, bool hidden, object?[] raw, KmhRateExcelResult result)
    {
        object?[] values = new object?[Columns.Length];
        bool failed = false;
        for (int i = 0; i < Columns.Length; i++)
        {
            Column column = Columns[i];
            if (!FieldValueConverter.TryConvert(raw[i], column.DataType, null, out object? value, out string? error))
            {
                result.Errors.Add(new PaymentPlanExcelError(rowNumber, column.Header, error!));
                failed = true;
                continue;
            }

            if (value is null)
            {
                result.Errors.Add(new PaymentPlanExcelError(rowNumber, column.Header, "Zorunlu alan boş."));
                failed = true;
                continue;
            }

            values[i] = value;
        }

        if (!failed)
        {
            result.Rows.Add(new KmhRateExcelRow(
                rowNumber, hidden, (long)values[0]!, (long)values[1]!, (long)values[2]!, (decimal)values[3]!));
        }
    }

    private static void EnsureHeader(object?[] raw)
    {
        List<string> wrong = [];
        for (int i = 0; i < Columns.Length; i++)
        {
            string actual = raw[i] is string text ? text : Convert.ToString(raw[i], CultureInfo.InvariantCulture) ?? string.Empty;
            if (Normalize(actual) != Normalize(Columns[i].Header))
            {
                wrong.Add($"{Columns[i].Letter}{HeaderRowNumber} '{Columns[i].Header}' olmalı, '{actual.Trim()}' yazıyor");
            }
        }

        if (wrong.Count > 0)
        {
            throw PaymentPlanExcelReader.Fail(
                "KMH_RATE_SCRIPT_HEADER_MISMATCH",
                "Başlık satırı beklenen düzende değil (kolonlar kaymış olabilir):\n" + string.Join("\n", wrong) + ".");
        }
    }

    // Büyük/küçük harf, boşluk ve Türkçe karakter farkı gözetmez: "Faiz Oranı" = "FAİZ ORANI" = "FAIZ ORANI".
    internal static string Normalize(string text)
    {
        StringBuilder builder = new(text.Length);
        foreach (char c in text.ToUpper(CultureInfo.GetCultureInfo("tr-TR")))
        {
            char mapped = c switch
            {
                'Ş' => 'S',
                'İ' or 'I' => 'I',
                'Ğ' => 'G',
                'Ü' => 'U',
                'Ö' => 'O',
                'Ç' => 'C',
                _ => c
            };

            if (char.IsLetterOrDigit(mapped))
            {
                builder.Append(mapped);
            }
        }

        return builder.ToString();
    }

    private static bool IsEmpty(object?[] raw)
        => raw.All(value => value is null || (value is string text && text.Trim().Length == 0));

    private static int ColumnIndex(string letter)
    {
        ExcelReference.TryParseColumn(letter, out int index);
        return index;
    }
}
