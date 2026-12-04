using PaymentPlanScript.Services;
using PaymentPlanScript.Services.Kmh;

namespace PaymentPlanScript.Tests;

public class KmhRateTests
{
    private const string RequestNo = "SD-1234567";

    private static KmhRateScriptResult Create(TestExcel excel) => TestExcel.KmhService().CreateScript(excel.ToUpload("kmh.xlsx"), RequestNo);

    private static PaymentPlanValidationException Fails(TestExcel excel)
        => Assert.Throws<PaymentPlanValidationException>(() => Create(excel));

    [Fact]
    public void Sample_gives_list_counts_and_user_code()
    {
        KmhRateScriptResult result = Create(TestExcel.FromKmhSample());

        Assert.Equal("kmh-faiz-orani-SD-1234567.sql", result.FileName);
        Assert.Equal(3, result.Preview.Rows.Count);
        Assert.Equal(2, result.Preview.BranchCount);
        Assert.Equal([new KmhRateCount(41.88m, 2), new KmhRateCount(47.88m, 1)], result.Preview.RateCounts);
        Assert.Empty(result.Preview.Warnings);

        string script = result.Script;
        Assert.Contains(
            "INSERT INTO @LIST (ACCOUNT_BRANCH_CODE, ACCOUNT_NUMBER, ACCOUNT_SUFFIX, NEW_RATE) VALUES\r\n"
            + "(1000, 1234567, 1, 41.88),\r\n(1000, 1234568, 4, 47.88),\r\n(2050, 7654321, 7, 41.88);\r\n",
            script);
        Assert.Contains("DECLARE @EXPECTED INT = 3;\r\n", script);
        Assert.DoesNotContain("{{", script);
        Assert.DoesNotContain("BATCH-", script);
        // Tarihçede USER_CODE, APPROVAL_USER_CODE, LAST_UPDATING_USER_CODE; iki UPDATE'te LAST_UPDATING_USER_CODE.
        Assert.Equal(5, script.Split("'BATCH_SD-1234567'").Length - 1);
    }

    [Fact]
    public void Script_is_one_transaction_with_crlf_and_no_bom()
    {
        string script = Create(TestExcel.FromKmhSample()).Script;
        byte[] bytes = PaymentPlanScriptService.ScriptEncoding.GetBytes(script);

        Assert.NotEqual(0xEF, bytes[0]);
        Assert.DoesNotContain("\n", script.Replace("\r\n", string.Empty));
        Assert.Contains("SET XACT_ABORT ON;\r\nBEGIN TRY\r\n", script);
        Assert.EndsWith("COMMIT TRAN;\r\nEND TRY\r\nBEGIN CATCH\r\n    IF XACT_STATE() <> 0 ROLLBACK TRAN;\r\n    THROW;\r\nEND CATCH\r\n", script);

        // Hesap kontrolü transaction'dan önce; tarihçe UPDATE'lerden önce (OLD_INTEREST_RATE eski oranı alsın).
        int check = script.IndexOf("bulunamadı; script hiçbir değişiklik yapmadan durdu.", StringComparison.Ordinal);
        int begin = script.IndexOf("BEGIN TRAN;", StringComparison.Ordinal);
        int history = script.IndexOf("INSERT INTO COR.ACCOUNT_HISTORY", StringComparison.Ordinal);
        int account = script.IndexOf("UPDATE A\r\n   SET DEBIT_INTEREST_RATE         = L.NEW_RATE", StringComparison.Ordinal);
        int detail = script.IndexOf("UPDATE B\r\n   SET DEBIT_INTEREST_RATE_IRR     = L.NEW_RATE", StringComparison.Ordinal);
        Assert.True(check > 0 && check < begin && begin < history && history < account && account < detail);
        Assert.Equal(3, script.Split("IF @CNT <> @EXPECTED").Length - 1);
    }

    [Fact]
    public void More_than_1000_accounts_are_split_into_several_inserts()
    {
        List<KmhRateRow> rows = [.. Enumerable.Range(1, 2001).Select(i => new KmhRateRow { BranchCode = 9990, AccountNumber = i, AccountSuffix = 1, NewRate = 41.88m })];

        string sql = KmhRateScriptService.ListInserts(rows);
        string[] statements = sql.Split("INSERT INTO @LIST", StringSplitOptions.RemoveEmptyEntries);

        Assert.Equal(3, statements.Length);
        Assert.Equal(1000, statements[0].Split("\r\n(").Length - 1);
        Assert.Equal(1, statements[2].Split("\r\n(").Length - 1);
        Assert.EndsWith("(9990, 1000, 1, 41.88);\r\n", statements[0]);
        Assert.EndsWith("(9990, 2001, 1, 41.88);\r\n", sql);
    }

    [Fact]
    public void Shifted_columns_are_rejected()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromKmhSample().Text("E1", "KREDİ LİMİTİ"));

        Assert.Equal("KMH_RATE_SCRIPT_HEADER_MISMATCH", error.Code);
        Assert.Contains("E1 'FAİZ ORANI' olmalı, 'KREDİ LİMİTİ' yazıyor", error.Message);
    }

    [Fact]
    public void Payment_plan_excel_is_rejected_by_header()
    {
        byte[] paymentPlan = PaymentPlanScriptSampleExcel.Build();
        PaymentPlanValidationException error = Assert.Throws<PaymentPlanValidationException>(
            () => TestExcel.KmhService().CreateScript(TestExcel.Upload(paymentPlan), RequestNo));

        Assert.Equal("KMH_RATE_SCRIPT_HEADER_MISMATCH", error.Code);
    }

    [Theory]
    [InlineData("Faiz Oranı")]
    [InlineData("FAIZ ORANI")]
    [InlineData(" faiz  oranı ")]
    public void Header_ignores_case_spaces_and_turkish_letters(string header)
    {
        Assert.Equal(3, Create(TestExcel.FromKmhSample().Text("E1", header)).Preview.Rows.Count);
    }

    [Fact]
    public void Missing_and_invalid_values_are_listed_with_row_numbers()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromKmhSample().Clear("E3").Text("B4", "abc").Number("C2", 0));

        Assert.Equal("KMH_RATE_SCRIPT_READ_FAILED", error.Code);
        Assert.Contains("Satır 2 (EK NO): '0' geçerli değil (pozitif tam sayı olmalı).", error.Message);
        Assert.Contains("Satır 3 (FAİZ ORANI): Zorunlu alan boş.", error.Message);
        Assert.Contains("Satır 4 (HESAP NO): 'abc' sayıya çevrilemedi.", error.Message);
    }

    [Fact]
    public void Zero_or_negative_rate_is_an_error()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromKmhSample().Number("E2", 0m));

        Assert.Contains("Satır 2 (FAİZ ORANI): '0.00' geçerli bir faiz oranı değil", error.Message);
    }

    [Fact]
    public void Same_account_twice_is_an_error()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromKmhSample().Number("A3", 1000).Number("B3", 1234567).Number("C3", 1));

        Assert.Equal("KMH_RATE_SCRIPT_DUPLICATE_ACCOUNT", error.Code);
        Assert.Contains("1000-1234567-1 (satır 2, 3)", error.Message);
    }

    [Fact]
    public void Reading_stops_at_first_empty_row()
    {
        KmhRateScriptResult result = Create(TestExcel.FromKmhSample().ClearRow(3));

        Assert.Single(result.Preview.Rows);
        Assert.Contains("DECLARE @EXPECTED INT = 1;", result.Script);
    }

    [Fact]
    public void Header_only_file_is_empty()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromKmhSample().ClearRow(2).ClearRow(3).ClearRow(4));

        Assert.Equal("KMH_RATE_SCRIPT_EMPTY", error.Code);
    }

    [Fact]
    public void Rate_with_more_than_two_decimals_is_rounded_with_a_warning()
    {
        KmhRateScriptResult result = Create(TestExcel.FromKmhSample().Number("E2", 41.875m).Text("E3", "47,88"));

        Assert.Contains("(1000, 1234567, 1, 41.88),", result.Script);
        Assert.Contains("(1000, 1234568, 4, 47.88),", result.Script);
        Assert.Equal(["Satır 2: faiz oranı 41.875, 41.88 olarak yazılacak."], result.Preview.Warnings);
    }

    [Fact]
    public void Hidden_and_unusual_rows_are_warnings()
    {
        KmhRateScriptResult result = Create(TestExcel.FromKmhSample().HideRow(3).Number("E4", 120m));

        Assert.Equal(3, result.Preview.Rows.Count);
        Assert.Contains("1 satır Excel'de gizli (filtre ya da gizleme) ama script'e dahil edildi: satır 3.", result.Preview.Warnings);
        Assert.Contains("1 satırda faiz oranı %100'ün üstünde: satır 4.", result.Preview.Warnings);
    }

    [Fact]
    public void Request_no_and_file_type_use_kmh_codes()
    {
        KmhRateScriptService service = TestExcel.KmhService();
        byte[] sample = KmhRateSampleExcel.Build();

        Assert.Equal("KMH_RATE_SCRIPT_REQUEST_NO_INVALID",
            Assert.Throws<PaymentPlanValidationException>(() => service.CreateScript(TestExcel.Upload(sample), "SD 1")).Code);
        Assert.Equal("KMH_RATE_SCRIPT_FILE_TYPE",
            Assert.Throws<PaymentPlanValidationException>(() => service.CreateScript(TestExcel.Upload(sample, "kmh.csv"), RequestNo)).Code);
    }
}
