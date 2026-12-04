using System.Globalization;
using System.Text;
using Microsoft.Extensions.Options;
using PaymentPlanScript.Services.Excel;
using PaymentPlanScript.Services.Script;

namespace PaymentPlanScript.Services.Kmh;

public sealed class KmhRateRow
{
    public int RowNumber { get; init; }
    public int BranchCode { get; init; }
    public int AccountNumber { get; init; }
    public int AccountSuffix { get; init; }
    public decimal NewRate { get; init; }
}

public sealed record KmhRateCount(decimal Rate, int Count);

public sealed class KmhRatePreview
{
    public List<KmhRateRow> Rows { get; } = [];
    public List<KmhRateCount> RateCounts { get; set; } = [];
    public int BranchCount { get; set; }
    public List<string> Warnings { get; } = [];
}

public sealed class KmhRateScriptResult
{
    public required KmhRatePreview Preview { get; init; }

    public required string FileName { get; init; }

    public required string Script { get; init; }
}

// YTS → KMH Faiz Oranı Değişikliği. İş biriminin hesap listesinden (şube, hesap no, ek no, yeni oran) KMH hesaplarının
// borç faiz oranını değiştiren script'i üretir: önce COR.ACCOUNT_HISTORY'ye 'F' tipli tarihçe (eski oran → yeni oran),
// sonra COR.ACCOUNT.DEBIT_INTEREST_RATE ve COR.ACCOUNT_DETAIL.DEBIT_INTEREST_RATE_IRR. Gövde, prod'da daha önce
// çalıştırılan iş çalıştırma script'inin aynısıdır; üstüne transaction, hesap var mı ve satır sayısı kontrolleri eklendi.
public sealed class KmhRateScriptService(IOptions<PaymentPlanScriptOptions> options)
{
    public const string TemplateResource = "PaymentPlanScript.Templates.kmh-interest-rate-script.sql.tpl";

    // SQL Server tek INSERT … VALUES'ta en fazla 1000 satır kabul eder.
    public const int RowsPerInsert = 1000;

    private const string CodePrefix = "KMH_RATE_SCRIPT";
    private const int MaxListedErrors = 10;
    private const int MaxListedDetails = 10;
    private const decimal MaxRate = 9_999_999.99m;
    private const decimal UnusualRate = 100m;

    public KmhRatePreview Read(PaymentPlanUpload? file)
    {
        PaymentPlanUpload source = ScriptInputs.ValidFile(file, options.Value, CodePrefix);
        KmhRateExcelResult extracted;
        using (Stream content = ScriptInputs.OpenSeekable(source))
        {
            extracted = KmhRateExcelReader.Read(content);
        }

        List<PaymentPlanExcelError> errors = [.. extracted.Errors];
        KmhRatePreview preview = new();
        foreach (KmhRateExcelRow row in extracted.Rows)
        {
            if (ToRow(row, errors) is KmhRateRow valid)
            {
                preview.Rows.Add(valid);
            }
        }

        EnsureNoErrors(errors);
        if (preview.Rows.Count == 0)
        {
            throw new PaymentPlanValidationException("Excel dosyasında hesap satırı bulunamadı.", CodePrefix + "_EMPTY");
        }

        EnsureUniqueAccounts(preview.Rows);
        preview.RateCounts = [.. preview.Rows.GroupBy(r => r.NewRate).OrderBy(g => g.Key).Select(g => new KmhRateCount(g.Key, g.Count()))];
        preview.BranchCount = preview.Rows.Select(r => r.BranchCode).Distinct().Count();
        CollectWarnings(extracted.Rows, preview);
        return preview;
    }

    public KmhRateScriptResult CreateScript(PaymentPlanUpload? file, string? requestNo)
    {
        string ticket = ScriptInputs.ValidRequestNo(requestNo, CodePrefix);
        KmhRatePreview preview = Read(file);

        string script = PaymentPlanScriptRenderer.RenderResource(TemplateResource, new Dictionary<string, object?>
        {
            ["UserCode"] = "BATCH_" + ticket,
            ["AccountCount"] = preview.Rows.Count.ToString(CultureInfo.InvariantCulture),
            ["ListInserts"] = ListInserts(preview.Rows),
        });

        return new KmhRateScriptResult
        {
            Preview = preview,
            FileName = $"kmh-faiz-orani-{ticket}.sql",
            Script = script,
        };
    }

    internal static string ListInserts(List<KmhRateRow> rows)
    {
        StringBuilder sql = new();
        for (int start = 0; start < rows.Count; start += RowsPerInsert)
        {
            int end = Math.Min(start + RowsPerInsert, rows.Count);
            sql.Append("INSERT INTO @LIST (ACCOUNT_BRANCH_CODE, ACCOUNT_NUMBER, ACCOUNT_SUFFIX, NEW_RATE) VALUES\r\n");
            for (int i = start; i < end; i++)
            {
                KmhRateRow row = rows[i];
                sql.Append(CultureInfo.InvariantCulture, $"({row.BranchCode}, {row.AccountNumber}, {row.AccountSuffix}, {Rate(row.NewRate)})");
                sql.Append(i == end - 1 ? ";\r\n" : ",\r\n");
            }
        }

        return sql.ToString();
    }

    internal static string Rate(decimal value) => value.ToString("0.00", CultureInfo.InvariantCulture);

    private static KmhRateRow? ToRow(KmhRateExcelRow row, List<PaymentPlanExcelError> errors)
    {
        int before = errors.Count;
        int branch = PositiveInt(row.RowNumber, "ŞUBE", row.BranchCode, errors);
        int account = PositiveInt(row.RowNumber, "HESAP NO", row.AccountNumber, errors);
        int suffix = PositiveInt(row.RowNumber, "EK NO", row.AccountSuffix, errors);

        if (row.Rate <= 0m || row.Rate > MaxRate)
        {
            errors.Add(new PaymentPlanExcelError(row.RowNumber, "FAİZ ORANI", $"'{Rate(row.Rate)}' geçerli bir faiz oranı değil (0'dan büyük olmalı)."));
        }

        if (errors.Count > before)
        {
            return null;
        }

        return new KmhRateRow
        {
            RowNumber = row.RowNumber,
            BranchCode = branch,
            AccountNumber = account,
            AccountSuffix = suffix,
            NewRate = decimal.Round(row.Rate, 2, MidpointRounding.AwayFromZero),
        };
    }

    private static int PositiveInt(int rowNumber, string header, long value, List<PaymentPlanExcelError> errors)
    {
        if (value is <= 0 or > int.MaxValue)
        {
            errors.Add(new PaymentPlanExcelError(rowNumber, header, $"'{value}' geçerli değil (pozitif tam sayı olmalı)."));
            return 0;
        }

        return (int)value;
    }

    private static void CollectWarnings(List<KmhRateExcelRow> source, KmhRatePreview preview)
    {
        List<int> hidden = [.. source.Where(r => r.Hidden).Select(r => r.RowNumber)];
        if (hidden.Count > 0)
        {
            preview.Warnings.Add(
                $"{hidden.Count} satır Excel'de gizli (filtre ya da gizleme) ama script'e dahil edildi: satır {Listed(hidden)}.");
        }

        foreach (KmhRateExcelRow row in source.Where(r => decimal.Round(r.Rate, 2, MidpointRounding.AwayFromZero) != r.Rate).Take(MaxListedDetails))
        {
            preview.Warnings.Add(
                $"Satır {row.RowNumber}: faiz oranı {row.Rate.ToString(CultureInfo.InvariantCulture)}, {Rate(decimal.Round(row.Rate, 2, MidpointRounding.AwayFromZero))} olarak yazılacak.");
        }

        List<int> unusual = [.. preview.Rows.Where(r => r.NewRate > UnusualRate).Select(r => r.RowNumber)];
        if (unusual.Count > 0)
        {
            preview.Warnings.Add($"{unusual.Count} satırda faiz oranı %{UnusualRate}'ün üstünde: satır {Listed(unusual)}.");
        }
    }

    private static void EnsureUniqueAccounts(List<KmhRateRow> rows)
    {
        List<string> duplicates =
        [
            .. rows.GroupBy(r => (r.BranchCode, r.AccountNumber, r.AccountSuffix))
                .Where(g => g.Count() > 1)
                .Take(MaxListedDetails)
                .Select(g => $"{g.Key.BranchCode}-{g.Key.AccountNumber}-{g.Key.AccountSuffix} (satır {string.Join(", ", g.Select(r => r.RowNumber))})")
        ];

        if (duplicates.Count > 0)
        {
            throw new PaymentPlanValidationException(
                "Aynı hesap (şube-hesap no-ek no) birden fazla satırda var:\n" + string.Join("\n", duplicates), CodePrefix + "_DUPLICATE_ACCOUNT");
        }
    }

    private static void EnsureNoErrors(List<PaymentPlanExcelError> errors)
    {
        if (errors.Count == 0)
        {
            return;
        }

        List<PaymentPlanExcelError> ordered = [.. errors.OrderBy(e => e.RowNumber)];
        List<string> lines = [.. ordered.Take(MaxListedErrors).Select(e => $"Satır {e.RowNumber} ({e.FieldCode}): {e.Message}")];
        if (ordered.Count > MaxListedErrors)
        {
            lines.Add($"… ve {ordered.Count - MaxListedErrors} hata daha.");
        }

        throw new PaymentPlanValidationException("Excel dosyası okunamadı:\n" + string.Join("\n", lines), CodePrefix + "_READ_FAILED");
    }

    private static string Listed(List<int> rowNumbers)
    {
        string listed = string.Join(", ", rowNumbers.Take(MaxListedDetails));
        return rowNumbers.Count > MaxListedDetails ? listed + " …" : listed;
    }
}
