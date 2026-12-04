using System.Globalization;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace PaymentPlanScript.Services.Excel;

// Okunan geçerli satır: alan kodu → tipli değer (long / decimal / DateTime / bool / null).
internal sealed class PaymentPlanExcelRow(int rowNumber, Dictionary<string, object?> values)
{
    public int RowNumber { get; } = rowNumber;

    public Dictionary<string, object?> Values { get; } = values;

    public object? Value(string code) => Values.TryGetValue(code, out object? value) ? value : null;

    public long? Integer(string code) => Value(code) is object value ? Convert.ToInt64(value, CultureInfo.InvariantCulture) : null;

    public decimal? Decimal(string code) => Value(code) is object value ? Convert.ToDecimal(value, CultureInfo.InvariantCulture) : null;

    public DateTime? Date(string code) => Value(code) is DateTime value ? value : null;
}

internal sealed record PaymentPlanExcelError(int RowNumber, string? FieldCode, string Message)
{
    // Retina dms ExtractionError.ToString biçimi (yalnız toplu hata mesajlarında kullanılır).
    public override string ToString()
        => FieldCode is null ? $"Satır {RowNumber}: {Message}" : $"Satır {RowNumber} [{FieldCode}]: {Message}";
}

internal sealed class PaymentPlanExcelResult
{
    public List<PaymentPlanExcelRow> Rows { get; } = [];

    public List<PaymentPlanExcelError> Errors { get; } = [];
}

// Retina'da bu iş dms-api'nin genel veri ayıklama motoruyla, LOAN_PAYMENT_PLAN_SCRIPT_IMPORT tanımıyla yapılıyordu.
// Burada yalnız o tanım koda gömülüdür ve motorun bu tanımın kullandığı yolları aynı sırayla izlenir:
//   ExcelRowSource (ilk sayfa, StartCell A6 = başlık satırı, veri 7. satırdan, boş satırda dur)
//   FileRowExtractor (alan dönüşümü → Cell('Bn') ifadesi → zorunluluk; satır hatası satırı düşürür)
//   ExtractionQueries.ExtractAsync (senkron tavan 5000 satır)
internal static class PaymentPlanExcelReader
{
    private const int HeaderRowNumber = 6;
    private const int MaxErrors = 1000;
    private const int StoredErrorLimit = 1000;
    private const int SyncMaxRows = 5000;
    private const int MaxPreambleCells = 10_000;
    private const string DateFormat = "dd.MM.yyyy";

    private sealed record Field(string Code, int? Column, string? CellReference, FieldDataType DataType, string? Format, bool IsRequired);

    // Def.ExtractionDefinitionFields sırasıyla (Order 0..23).
    private static readonly Field[] Fields =
    [
        Computed("BranchCode", "B1", FieldDataType.Integer, required: true),
        Computed("ReferenceNo", "B2", FieldDataType.Integer, required: true),
        Computed("CustomerNo", "B3", FieldDataType.Integer, required: false),
        Column("SeqNo", "A", FieldDataType.Integer, null, true),
        Column("PeriodStartDate", "B", FieldDataType.Date, DateFormat, true),
        Column("PeriodEndDate", "C", FieldDataType.Date, DateFormat, true),
        Column("PaymentDate", "D", FieldDataType.Date, DateFormat, true),
        Column("DayCount", "F", FieldDataType.Integer, null, true),
        Column("RemainingPrincipal", "G", FieldDataType.Decimal, null, true),
        Column("PrincipalPayment", "H", FieldDataType.Decimal, null, true),
        Column("InterestPayment", "I", FieldDataType.Decimal, null, true),
        Column("BsmvPayment", "J", FieldDataType.Decimal, null, false),
        Column("KkdfPayment", "L", FieldDataType.Decimal, null, false),
        Column("IndexRate", "N", FieldDataType.Decimal, null, false),
        Column("Spread", "O", FieldDataType.Decimal, null, false),
        Column("InterestRate", "Q", FieldDataType.Decimal, null, true),
        Column("RateFixingDate", "R", FieldDataType.Date, DateFormat, false),
        Column("CalculatedInterest", "S", FieldDataType.Decimal, null, true),
        Column("BsmvAmount", "T", FieldDataType.Decimal, null, false),
        Column("KkdfAmount", "U", FieldDataType.Decimal, null, false),
        Column("AmountUpdated", "V", FieldDataType.Boolean, null, false),
        Column("InstallmentPaid", "W", FieldDataType.Boolean, null, true),
        Column("PrincipalDue", "X", FieldDataType.Boolean, null, true),
        Column("InterestDue", "Y", FieldDataType.Boolean, null, true),
    ];

    public static PaymentPlanExcelResult Read(Stream content)
    {
        using SpreadsheetDocument document = OpenDocument(content);
        WorkbookPart workbookPart = document.WorkbookPart
            ?? throw Fail("FILE_DATA_FILE_UNREADABLE", "Dosyada çalışma kitabı yok.");

        WorksheetPart worksheetPart = ResolveFirstWorksheet(workbookPart);
        ExcelCellDecoder decoder = ExcelCellDecoder.Create(workbookPart);
        Dictionary<int, int[]> columnFields = BuildColumnLookup();

        PaymentPlanExcelResult result = new();
        Dictionary<(int Column, int Row), object?> preamble = [];
        int errorRows = 0;
        int validRows = 0;

        using Stream stream = worksheetPart.GetStream(FileMode.Open, FileAccess.Read);
        using XmlReader xml = XmlReader.Create(stream, ExcelXml.StreamSettings);
        SheetRowReader rows = new(xml);

        bool headerPending = true;
        int lastDataRow = 0;

        while (rows.MoveNext())
        {
            int rowNumber = rows.RowNumber;

            if (rowNumber < HeaderRowNumber)
            {
                foreach (SheetCell cell in rows.Cells)
                {
                    StorePreamble(preamble, cell.Column, rowNumber, decoder.Decode(cell));
                }

                continue;
            }

            if (headerPending)
            {
                if (rowNumber != HeaderRowNumber || !CaptureHeader(rows, decoder, preamble))
                {
                    throw Fail("FILE_DATA_HEADER_NOT_FOUND", $"Başlık satırı ({HeaderRowNumber}) boş.");
                }

                headerPending = false;
                lastDataRow = rowNumber;
                continue;
            }

            // Excel boş satırları XML'e yazmaz: numaradaki sıçrama arada boş satır olduğunu gösterir (Stop → dur).
            if (rowNumber > lastDataRow + 1)
            {
                break;
            }

            lastDataRow = rowNumber;
            object?[] raw = new object?[Fields.Length];
            foreach (SheetCell cell in rows.Cells)
            {
                if (columnFields.TryGetValue(cell.Column, out int[]? fieldIndexes))
                {
                    object? value = decoder.Decode(cell);
                    foreach (int index in fieldIndexes)
                    {
                        raw[index] = value;
                    }
                }
            }

            if (IsEmpty(raw))
            {
                break;
            }

            List<PaymentPlanExcelError> rowErrors = [];
            Dictionary<string, object?> values = new(Fields.Length);
            for (int i = 0; i < Fields.Length; i++)
            {
                values[Fields[i].Code] = ReadField(Fields[i], raw[i], rowNumber, preamble, rowErrors);
            }

            if (rowErrors.Count > 0)
            {
                errorRows++;
                foreach (PaymentPlanExcelError error in rowErrors)
                {
                    if (result.Errors.Count < StoredErrorLimit)
                    {
                        result.Errors.Add(error);
                    }
                }

                if (errorRows > MaxErrors)
                {
                    throw Fail(
                        "FILE_DATA_TOO_MANY_ERRORS",
                        $"Hatalı satır sayısı izin verilen sınırı ({MaxErrors}) aştı. İlk hatalar: {Summarize(result.Errors)}");
                }

                continue;
            }

            validRows++;
            if (result.Rows.Count == SyncMaxRows)
            {
                throw Fail(
                    "FILE_DATA_TOO_MANY_ROWS",
                    $"Dosya {SyncMaxRows} satırdan fazla veri içeriyor; senkron ayıklama bu sınırla çalışır. Büyük dosyalar için batch tanım kullanın.");
            }

            result.Rows.Add(new PaymentPlanExcelRow(rowNumber, values));
        }

        if (headerPending)
        {
            throw Fail("FILE_DATA_HEADER_NOT_FOUND", $"Başlık satırı ({HeaderRowNumber}) sayfada yok.");
        }

        if (validRows == 0 && errorRows > 0)
        {
            throw Fail(
                "FILE_DATA_ALL_ROWS_FAILED",
                $"Dosyada geçerli satır yok; {errorRows} satırın tamamı hatalı. İlk hatalar: {Summarize(result.Errors)}");
        }

        return result;
    }

    private static object? ReadField(
        Field field, object? raw, int rowNumber, Dictionary<(int Column, int Row), object?> preamble, List<PaymentPlanExcelError> rowErrors)
    {
        if (!FieldValueConverter.TryConvert(raw, field.DataType, field.Format, out object? value, out string? error))
        {
            rowErrors.Add(new PaymentPlanExcelError(rowNumber, field.Code, error!));
            return null;
        }

        if (field.CellReference is string reference)
        {
            object? cell = FieldValueConverter.NormalizeRuleValue(GetCell(preamble, reference));
            if (!FieldValueConverter.TryConvert(cell, field.DataType, field.Format, out value, out error))
            {
                rowErrors.Add(new PaymentPlanExcelError(rowNumber, field.Code, $"İfade sonucu: {error}"));
                return null;
            }
        }

        if (value is null && field.IsRequired)
        {
            rowErrors.Add(new PaymentPlanExcelError(rowNumber, field.Code, "Zorunlu alan boş."));
            return null;
        }

        return value;
    }

    private static object? GetCell(Dictionary<(int Column, int Row), object?> preamble, string reference)
    {
        ExcelReference.TryParseCell(reference, out int column, out int row);
        return preamble.GetValueOrDefault((column, row));
    }

    private static bool CaptureHeader(SheetRowReader rows, ExcelCellDecoder decoder, Dictionary<(int Column, int Row), object?> preamble)
    {
        bool hasText = false;
        foreach (SheetCell cell in rows.Cells)
        {
            object? value = decoder.Decode(cell);
            string text = value switch
            {
                null => string.Empty,
                string s => s.Trim(),
                IFormattable f => f.ToString(null, CultureInfo.InvariantCulture),
                _ => value.ToString() ?? string.Empty
            };

            hasText |= text.Length > 0;
            StorePreamble(preamble, cell.Column, rows.RowNumber, value);
        }

        return hasText;
    }

    private static void StorePreamble(Dictionary<(int Column, int Row), object?> preamble, int column, int row, object? value)
    {
        if (value is not null && preamble.Count < MaxPreambleCells)
        {
            preamble[(column, row)] = value;
        }
    }

    private static bool IsEmpty(object?[] raw)
    {
        foreach (object? value in raw)
        {
            if (value is null || (value is string text && text.Trim().Length == 0))
            {
                continue;
            }

            return false;
        }

        return true;
    }

    private static Dictionary<int, int[]> BuildColumnLookup()
    {
        return Fields
            .Select((field, index) => (field.Column, index))
            .Where(f => f.Column is not null)
            .GroupBy(f => f.Column!.Value)
            .ToDictionary(g => g.Key, g => g.Select(f => f.index).ToArray());
    }

    private static string Summarize(List<PaymentPlanExcelError> errors)
        => string.Join(" | ", errors.Take(5).Select(e => e.ToString()));

    internal static SpreadsheetDocument OpenDocument(Stream content)
    {
        try
        {
            return SpreadsheetDocument.Open(content, false, new OpenSettings
            {
                AutoSave = false,
                MaxCharactersInPart = ExcelXml.MaxCharactersInDomPart
            });
        }
        catch (Exception ex) when (ex is OpenXmlPackageException or InvalidDataException or FileFormatException or IOException)
        {
            throw Fail(
                "FILE_DATA_FILE_UNREADABLE",
                $"Dosya xlsx olarak açılamadı ({ex.Message}). Eski .xls biçimi desteklenmez; dosyayı .xlsx olarak kaydedin.");
        }
    }

    internal static WorksheetPart ResolveFirstWorksheet(WorkbookPart workbookPart)
    {
        List<Sheet> sheets = workbookPart.Workbook?.Sheets?.Elements<Sheet>().ToList() ?? [];
        if (sheets.Count == 0)
        {
            throw Fail("FILE_DATA_SHEET_NOT_FOUND", "Çalışma kitabında sayfa yok.");
        }

        Sheet sheet = sheets[0];
        if (sheet.Id?.Value is not string relationshipId)
        {
            string available = string.Join(", ", sheets.Select(s => s.Name?.Value));
            throw Fail("FILE_DATA_SHEET_NOT_FOUND", $"'' sayfası bulunamadı. Sayfalar: {available}");
        }

        return workbookPart.GetPartById(relationshipId) as WorksheetPart
            ?? throw Fail("FILE_DATA_SHEET_NOT_FOUND", $"'{sheet.Name?.Value}' bir çalışma sayfası değil (grafik sayfası olabilir).");
    }

    private static Field Computed(string code, string cell, FieldDataType type, bool required)
        => new(code, null, cell, type, null, required);

    private static Field Column(string code, string column, FieldDataType type, string? format, bool required)
    {
        ExcelReference.TryParseColumn(column, out int index);
        return new Field(code, index, null, type, format, required);
    }

    internal static PaymentPlanValidationException Fail(string code, string message) => new(message, code);
}
