using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Options;
using PaymentPlanScript.Services.Excel;
using PaymentPlanScript.Services.Script;

namespace PaymentPlanScript.Services;

public class PaymentPlanScriptRow
{
    public int SeqNo { get; set; }
    public DateTime PeriodStartDate { get; set; }
    public DateTime PeriodEndDate { get; set; }
    public DateTime PaymentDate { get; set; }
    public DateTime? RateFixingDate { get; set; }
    public int DayCount { get; set; }
    public decimal RemainingPrincipal { get; set; }
    public decimal PrincipalPayment { get; set; }
    public decimal CalculatedInterest { get; set; }
    public decimal InterestPayment { get; set; }
    public decimal PrincipalWithInterest { get; set; }
    public decimal IndexRate { get; set; }
    public decimal Spread { get; set; }
    public decimal InterestRate { get; set; }
    public decimal BsmvAmount { get; set; }
    public decimal KkdfAmount { get; set; }
    public decimal BsmvPayment { get; set; }
    public decimal KkdfPayment { get; set; }
    public bool? AmountUpdated { get; set; }
    public bool InstallmentPaid { get; set; }
    public bool PrincipalDue { get; set; }
    public bool InterestDue { get; set; }
}

public class PaymentPlanScriptPreview
{
    public long BranchCode { get; set; }
    public long ReferenceNo { get; set; }
    public long? CustomerNo { get; set; }
    public decimal TotalInterest { get; set; }
    public List<PaymentPlanScriptRow> Rows { get; set; } = [];
    public List<string> Warnings { get; set; } = [];
}

public sealed class PaymentPlanScriptResult
{
    public required PaymentPlanScriptPreview Preview { get; init; }

    public required string FileName { get; init; }

    // Retina'nın ürettiği metnin aynısı (UTF-8, BOM yok, satır sonları şablondaki gibi CRLF).
    public required string Script { get; init; }
}

// Yüklenen dosya: ad, boyut ve içeriği açan fonksiyon (IFormFile'dan ya da testte diskten).
public sealed record PaymentPlanUpload(string FileName, long Length, Func<Stream> OpenRead);

// Retina loan-api Services/PaymentPlanScriptService.cs'in taşınmış hâli. Hesap, uyarı ve script modeli
// birebir aynıdır; yalnız IDms çağrıları (ExtractFileRows, GenerateTempDocument) yerel okuyucu/işleyiciye
// bağlandı ve dosya kontrolleri (.xlsx, boyut) eklendi.
public sealed partial class PaymentPlanScriptService(IOptions<PaymentPlanScriptOptions> options)
{
    public static readonly UTF8Encoding ScriptEncoding = new(encoderShouldEmitUTF8Identifier: false);

    private const int MaxListedErrors = 10;
    private const decimal InterestTolerance = 0.01m;

    public PaymentPlanScriptPreview Read(PaymentPlanUpload? file)
    {
        PaymentPlanUpload source = ValidFile(file);
        PaymentPlanExcelResult extracted;
        using (Stream content = OpenSeekable(source))
        {
            extracted = PaymentPlanExcelReader.Read(content);
        }

        EnsureNoErrors(extracted);

        if (extracted.Rows.Count == 0)
        {
            throw new PaymentPlanValidationException("Excel dosyasında taksit satırı bulunamadı.", "PAYMENT_PLAN_SCRIPT_EMPTY");
        }

        PaymentPlanExcelRow first = extracted.Rows[0];
        PaymentPlanScriptPreview preview = new PaymentPlanScriptPreview
        {
            BranchCode = first.Integer("BranchCode") ?? 0,
            ReferenceNo = first.Integer("ReferenceNo") ?? 0,
            CustomerNo = first.Integer("CustomerNo")
        };

        foreach (PaymentPlanExcelRow row in extracted.Rows)
        {
            preview.Rows.Add(ToRow(row));
        }

        EnsureUniqueSeqNo(preview.Rows);
        FillPrincipalWithInterest(preview.Rows);
        preview.TotalInterest = preview.Rows.Sum(r => r.CalculatedInterest);
        preview.Warnings = CollectWarnings(preview.Rows, UnpaidInterest(extracted.Rows));
        return preview;
    }

    public PaymentPlanScriptResult CreateScript(PaymentPlanUpload? file, string? requestNo)
    {
        string ticket = ValidRequestNo(requestNo);
        PaymentPlanScriptPreview preview = Read(file);

        string fileName = string.Format(
            CultureInfo.InvariantCulture, "odeme-plani-{0}-{1}.sql", preview.BranchCode, preview.ReferenceNo);
        string script = PaymentPlanScriptRenderer.Render(ScriptModel(preview, ticket));

        return new PaymentPlanScriptResult { Preview = preview, FileName = fileName, Script = script };
    }

    // Script'in başına üreten kullanıcı ve tarih yorum satırı olarak eklenir; gövde Retina çıktısıyla aynı kalır.
    public static string WithHeader(string script, string? userName, DateTimeOffset generatedAt)
    {
        string user = string.IsNullOrWhiteSpace(userName) ? "(bilinmiyor)" : userName.Replace("\r", string.Empty).Replace("\n", string.Empty).Trim();
        string date = generatedAt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
        return $"-- Üreten: {user}\r\n-- Tarih: {date}\r\n" + script;
    }

    private static PaymentPlanScriptRow ToRow(PaymentPlanExcelRow row)
    {
        return new PaymentPlanScriptRow
        {
            SeqNo = (int)(row.Integer("SeqNo") ?? 0),
            PeriodStartDate = row.Date("PeriodStartDate") ?? DateTime.MinValue,
            PeriodEndDate = row.Date("PeriodEndDate") ?? DateTime.MinValue,
            PaymentDate = row.Date("PaymentDate") ?? DateTime.MinValue,
            RateFixingDate = row.Date("RateFixingDate"),
            DayCount = (int)(row.Integer("DayCount") ?? 0),
            RemainingPrincipal = Amount(row, "RemainingPrincipal"),
            PrincipalPayment = Amount(row, "PrincipalPayment"),
            CalculatedInterest = Amount(row, "CalculatedInterest"),
            InterestPayment = Amount(row, "InterestPayment"),
            IndexRate = Amount(row, "IndexRate"),
            Spread = Amount(row, "Spread"),
            InterestRate = Amount(row, "InterestRate"),
            BsmvAmount = Amount(row, "BsmvAmount"),
            KkdfAmount = Amount(row, "KkdfAmount"),
            BsmvPayment = Amount(row, "BsmvPayment"),
            KkdfPayment = Amount(row, "KkdfPayment"),
            AmountUpdated = Flag(row, "AmountUpdated"),
            InstallmentPaid = Flag(row, "InstallmentPaid") ?? false,
            PrincipalDue = Flag(row, "PrincipalDue") ?? false,
            InterestDue = Flag(row, "InterestDue") ?? false
        };
    }

    private static decimal Amount(PaymentPlanExcelRow row, string code)
    {
        return decimal.Round(row.Decimal(code) ?? 0m, 2, MidpointRounding.AwayFromZero);
    }

    private static bool? Flag(PaymentPlanExcelRow row, string code)
    {
        return row.Value(code) is bool flag ? flag : null;
    }

    private static void FillPrincipalWithInterest(List<PaymentPlanScriptRow> rows)
    {
        decimal accumulated = 0m;
        foreach (PaymentPlanScriptRow row in rows)
        {
            row.PrincipalWithInterest = row.RemainingPrincipal + accumulated;
            accumulated += row.CalculatedInterest - row.InterestPayment;
        }
    }

    private static decimal UnpaidInterest(List<PaymentPlanExcelRow> rows)
    {
        decimal total = rows.Sum(r => (r.Decimal("CalculatedInterest") ?? 0m) - (r.Decimal("InterestPayment") ?? 0m));
        return decimal.Round(total, 2, MidpointRounding.AwayFromZero);
    }

    private static List<string> CollectWarnings(List<PaymentPlanScriptRow> rows, decimal unpaidInterest)
    {
        List<string> warnings = [];
        for (int index = 0; index < rows.Count; index++)
        {
            PaymentPlanScriptRow row = rows[index];
            if (row.SeqNo != index + 1)
            {
                warnings.Add($"{index + 1}. satırın sıra numarası {row.SeqNo}; sıra numaraları 1'den başlayıp artarak gitmiyor.");
            }

            AddFlagWarnings(row, warnings);
            AddInterestWarning(row, warnings);
        }

        if (unpaidInterest != 0m)
        {
            warnings.Add($"Hesaplanan faiz toplamı ile ödenecek faiz toplamı arasında {Text(unpaidInterest)} fark var.");
        }

        return warnings;
    }

    private static void AddFlagWarnings(PaymentPlanScriptRow row, List<string> warnings)
    {
        if (row.PrincipalDue && row.PrincipalPayment == 0m)
        {
            warnings.Add($"Sıra {row.SeqNo}: anapara ödemesi Evet ama ödenecek anapara 0.");
        }
        else if (!row.PrincipalDue && row.PrincipalPayment != 0m)
        {
            warnings.Add($"Sıra {row.SeqNo}: anapara ödemesi Hayır ama ödenecek anapara {Text(row.PrincipalPayment)}.");
        }

        if (row.InterestDue && row.InterestPayment == 0m)
        {
            warnings.Add($"Sıra {row.SeqNo}: faiz ödemesi Evet ama ödenecek faiz 0.");
        }
        else if (!row.InterestDue && row.InterestPayment != 0m)
        {
            warnings.Add($"Sıra {row.SeqNo}: faiz ödemesi Hayır ama ödenecek faiz {Text(row.InterestPayment)}.");
        }
    }

    private static void AddInterestWarning(PaymentPlanScriptRow row, List<string> warnings)
    {
        decimal expected = decimal.Round(
            row.RemainingPrincipal * row.InterestRate * row.DayCount / 36000m, 2, MidpointRounding.AwayFromZero);
        if (Math.Abs(expected - row.CalculatedInterest) > InterestTolerance)
        {
            warnings.Add(
                $"Sıra {row.SeqNo}: hesaplanan faiz {Text(row.CalculatedInterest)}, anapara × oran × gün / 36000 ile {Text(expected)} çıkıyor.");
        }
    }

    private static Dictionary<string, object?> ScriptModel(PaymentPlanScriptPreview preview, string ticket)
    {
        List<IReadOnlyDictionary<string, object?>> rows = [];
        foreach (PaymentPlanScriptRow row in preview.Rows)
        {
            rows.Add(new Dictionary<string, object?>
            {
                ["SeqNo"] = row.SeqNo.ToString(CultureInfo.InvariantCulture),
                ["PeriodStartDate"] = Date(row.PeriodStartDate),
                ["PeriodEndDate"] = Date(row.PeriodEndDate),
                ["RateFixingDate"] = row.RateFixingDate is DateTime fixing ? Date(fixing) : string.Empty,
                ["PaymentDate"] = Date(row.PaymentDate),
                ["DayCount"] = row.DayCount.ToString(CultureInfo.InvariantCulture),
                ["RemainingPrincipal"] = Text(row.RemainingPrincipal),
                ["IndexRate"] = Text(row.IndexRate),
                ["Spread"] = Text(row.Spread),
                ["InterestRate"] = Text(row.InterestRate),
                ["PrincipalPayment"] = Text(row.PrincipalPayment),
                ["CalculatedInterest"] = Text(row.CalculatedInterest),
                ["AmountUpdated"] = row.AmountUpdated is bool updated ? YesNo(updated) : string.Empty,
                ["InstallmentPaid"] = YesNo(row.InstallmentPaid),
                ["PrincipalDue"] = YesNo(row.PrincipalDue),
                ["InterestDue"] = YesNo(row.InterestDue),
                ["InterestPayment"] = Text(row.InterestPayment),
                ["BsmvAmount"] = Text(row.BsmvAmount),
                ["KkdfAmount"] = Text(row.KkdfAmount),
                ["KkdfPayment"] = Text(row.KkdfPayment),
                ["BsmvPayment"] = Text(row.BsmvPayment),
                ["PrincipalWithInterest"] = Text(row.PrincipalWithInterest)
            });
        }

        return new Dictionary<string, object?>
        {
            ["BranchCode"] = preview.BranchCode.ToString(CultureInfo.InvariantCulture),
            ["ReferenceNo"] = preview.ReferenceNo.ToString(CultureInfo.InvariantCulture),
            ["UserCode"] = "BATCH_" + ticket,
            ["TotalInterest"] = preview.TotalInterest.ToString("0.00", CultureInfo.InvariantCulture),
            ["Rows"] = rows
        };
    }

    private static string Date(DateTime value)
    {
        return value.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
    }

    private static string Text(decimal value)
    {
        return value == 0m ? "0" : value.ToString("0.##", CultureInfo.InvariantCulture);
    }

    private static string YesNo(bool value)
    {
        return value ? "E" : "H";
    }

    private static string ValidRequestNo(string? requestNo)
    {
        string ticket = (requestNo ?? string.Empty).Trim();
        if (!RequestNoPattern().IsMatch(ticket))
        {
            throw new PaymentPlanValidationException(
                "Talep no yalnız harf, rakam ve tire içerebilir (en fazla 20 karakter).", "PAYMENT_PLAN_SCRIPT_REQUEST_NO_INVALID");
        }

        return ticket;
    }

    private static void EnsureUniqueSeqNo(List<PaymentPlanScriptRow> rows)
    {
        List<int> duplicates = [.. rows.GroupBy(r => r.SeqNo).Where(g => g.Count() > 1).Select(g => g.Key)];
        if (duplicates.Count > 0)
        {
            throw new PaymentPlanValidationException(
                $"Aynı sıra numarası birden fazla satırda var: {string.Join(", ", duplicates)}.", "PAYMENT_PLAN_SCRIPT_DUPLICATE_SEQ");
        }
    }

    private static void EnsureNoErrors(PaymentPlanExcelResult extracted)
    {
        if (extracted.Errors.Count == 0)
        {
            return;
        }

        List<string> lines = [.. extracted.Errors.Take(MaxListedErrors).Select(Describe)];
        if (extracted.Errors.Count > MaxListedErrors)
        {
            lines.Add($"… ve {extracted.Errors.Count - MaxListedErrors} hata daha.");
        }

        throw new PaymentPlanValidationException(
            "Excel dosyası okunamadı:\n" + string.Join("\n", lines), "PAYMENT_PLAN_SCRIPT_READ_FAILED");
    }

    private static string Describe(PaymentPlanExcelError error)
    {
        string field = string.IsNullOrWhiteSpace(error.FieldCode) ? string.Empty : $" ({error.FieldCode})";
        return string.Format(CultureInfo.InvariantCulture, "Satır {0}{1}: {2}", error.RowNumber, field, error.Message);
    }

    private PaymentPlanUpload ValidFile(PaymentPlanUpload? file)
    {
        if (file is null || string.IsNullOrWhiteSpace(file.FileName))
        {
            throw new PaymentPlanValidationException("Tek bir Excel dosyası eklenmelidir.", "PAYMENT_PLAN_SCRIPT_FILE_REQUIRED");
        }

        string extension = Path.GetExtension(file.FileName).ToLowerInvariant();
        if (extension == ".xls")
        {
            throw new PaymentPlanValidationException(
                "Eski .xls biçimi desteklenmez; dosyayı Excel'de .xlsx olarak kaydedip tekrar yükleyin.", "PAYMENT_PLAN_SCRIPT_FILE_TYPE");
        }

        if (extension != ".xlsx")
        {
            throw new PaymentPlanValidationException(
                "Yalnız .xlsx uzantılı Excel dosyası yüklenebilir.", "PAYMENT_PLAN_SCRIPT_FILE_TYPE");
        }

        if (file.Length == 0)
        {
            throw new PaymentPlanValidationException("Yüklenen dosya boş.", "PAYMENT_PLAN_SCRIPT_FILE_EMPTY");
        }

        PaymentPlanScriptOptions settings = options.Value;
        if (file.Length > settings.MaxFileSizeBytes)
        {
            throw new PaymentPlanValidationException(
                $"Dosya en fazla {settings.MaxFileSizeMb} MB olabilir.", "PAYMENT_PLAN_SCRIPT_FILE_TOO_LARGE");
        }

        return file;
    }

    private static Stream OpenSeekable(PaymentPlanUpload file)
    {
        Stream stream = file.OpenRead();
        if (stream.CanSeek)
        {
            return stream;
        }

        MemoryStream copy = new();
        using (stream)
        {
            stream.CopyTo(copy);
        }

        copy.Position = 0;
        return copy;
    }

    [GeneratedRegex("^[A-Za-z0-9-]{1,20}$")]
    private static partial Regex RequestNoPattern();
}
