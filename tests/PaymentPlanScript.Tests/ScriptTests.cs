using System.Security.Cryptography;
using System.Text;
using PaymentPlanScript.Auth;
using PaymentPlanScript.Services;
using PaymentPlanScript.Services.Script;

namespace PaymentPlanScript.Tests;

public class ScriptTests
{
    private const string RequestNo = "AB-1234567";

    private static string Script(TestExcel excel) => TestExcel.Service().CreateScript(excel.ToUpload(), RequestNo).Script;

    private static string ValuesBlock(string script)
    {
        int start = script.IndexOf("VALUES\r\n", StringComparison.Ordinal) + "VALUES\r\n".Length;
        int end = script.IndexOf("DECLARE @NEW_MATURITY_DATE", StringComparison.Ordinal);
        return script[start..end];
    }

    [Fact]
    public void Embedded_template_is_byte_identical_to_retina_template()
    {
        // Retina Dms DB, Tpl.TemplateContents (LOAN_PAYMENT_PLAN_SCRIPT, tr, Live) gövdesinin SHA-256'sı.
        // Git'in satır sonu dönüşümü ya da bir düzenleme şablonu değiştirirse burada yakalanır.
        byte[] bytes = PaymentPlanScriptService.ScriptEncoding.GetBytes(PaymentPlanScriptRenderer.Template);

        Assert.Equal("a231a16206b91256f819f661957bafb2cc4b245ba5418cdc464550b2c7bc06d4", Convert.ToHexString(SHA256.HashData(bytes)).ToLowerInvariant());
    }

    [Fact]
    public void Installment_rows_follow_template_whitespace_rules()
    {
        string values = ValuesBlock(Script(TestExcel.FromSample()));
        string[] lines = values.Split("\r\n");

        Assert.Equal(4, lines.Length);
        Assert.Equal(string.Empty, lines[3]);
        Assert.Equal(
            "('1000','12345','1','20270101','20270201',NULL,'20270201','31','300000','0','0','36','100000','9300','','E','E','E',"
            + "'100000','9300','BATCH','BATCH','BATCH_AB-1234567',GETDATE(),'A','H','H','0.00','0.05','0','0','0','0','300000',NULL,"
            + "'0.00','0.00','0.00','0.00'),",
            lines[0]);
        Assert.EndsWith("'0.00'),", lines[1]);
        Assert.EndsWith("'0.00');", lines[2]);
    }

    [Fact]
    public void Script_keeps_template_line_endings_and_has_no_bom()
    {
        string script = Script(TestExcel.FromSample());
        byte[] bytes = PaymentPlanScriptService.ScriptEncoding.GetBytes(script);

        Assert.NotEqual(0xEF, bytes[0]);
        Assert.StartsWith("SET XACT_ABORT ON;\r\nBEGIN TRY\r\nBEGIN TRAN;\r\n", script);
        Assert.DoesNotContain("\n", script.Replace("\r\n", string.Empty));
        Assert.Contains("RAISERROR(N'Kredi bulunamadı (şube 1000, referans 12345); script hiçbir değişiklik yapmadan durdu.', 16, 1);", script);
        Assert.Contains("SUM_INTEREST_AMOUNT= 18000.00,", script);
        Assert.EndsWith("    THROW;\r\nEND CATCH\r\n", script);
    }

    [Fact]
    public void Rate_fixing_date_is_quoted_when_filled_and_null_when_empty()
    {
        string values = ValuesBlock(Script(TestExcel.FromSample().Text("R8", "15.02.2027")));
        string[] lines = values.Split("\r\n");

        Assert.StartsWith("('1000','12345','1','20270101','20270201',NULL,'20270201',", lines[0]);
        Assert.StartsWith("('1000','12345','2','20270201','20270301','20270215','20270301',", lines[1]);
    }

    [Fact]
    public void Amount_updated_is_written_as_e_h_or_empty()
    {
        string[] lines = ValuesBlock(Script(TestExcel.FromSample().Text("V7", "Evet").Text("V8", "Hayır"))).Split("\r\n");

        Assert.Contains("'9300','E','E','E','E',", lines[0]);
        Assert.Contains("'5600','H','H','E','E',", lines[1]);
        Assert.Contains("'3100','','H','E','E',", lines[2]);
    }

    [Fact]
    public void Excel_date_cells_and_text_dates_give_the_same_script()
    {
        TestExcel withDates = TestExcel.FromSample()
            .ExcelDate("B7", new DateTime(2027, 1, 1))
            .ExcelDate("C7", new DateTime(2027, 2, 1))
            .ExcelDate("D7", new DateTime(2027, 2, 1));

        Assert.Equal(Script(TestExcel.FromSample()), Script(withDates));
    }

    [Fact]
    public void Amounts_are_rounded_away_from_zero_and_formatted_without_trailing_zeros()
    {
        string[] lines = ValuesBlock(Script(TestExcel.FromSample().Number("G7", 300000.125m).Number("Q7", 36.5m))).Split("\r\n");

        Assert.StartsWith("('1000','12345','1','20270101','20270201',NULL,'20270201','31','300000.13','0','0','36.5',", lines[0]);
    }

    [Fact]
    public void Text_amounts_with_turkish_separators_are_read_like_retina()
    {
        string[] lines = ValuesBlock(Script(TestExcel.FromSample().Text("G7", "300.000,50"))).Split("\r\n");

        Assert.StartsWith("('1000','12345','1','20270101','20270201',NULL,'20270201','31','300000.5',", lines[0]);
    }

    [Fact]
    public void Interest_mismatch_and_flag_conflicts_are_warnings_not_errors()
    {
        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(
            TestExcel.FromSample().Number("S8", 5700).Text("X9", "Hayır").ToUpload(), RequestNo);

        Assert.Equal(
            [
                "Sıra 2: hesaplanan faiz 5700, anapara × oran × gün / 36000 ile 5600 çıkıyor.",
                "Sıra 3: anapara ödemesi Hayır ama ödenecek anapara 100000.",
                "Hesaplanan faiz toplamı ile ödenecek faiz toplamı arasında 100 fark var."
            ],
            result.Preview.Warnings);
        Assert.Equal(18100m, result.Preview.TotalInterest);
        Assert.Contains("'200000',NULL,'0.00'", result.Script);
        Assert.Contains("'100100',NULL,'0.00'", result.Script);
    }

    [Fact]
    public void Header_adds_user_and_date_before_the_unchanged_body()
    {
        string body = Script(TestExcel.FromSample());

        string script = PaymentPlanScriptService.WithHeader(body, @"CORP\ahmet", new DateTimeOffset(2026, 11, 27, 9, 5, 3, TimeSpan.FromHours(3)));

        Assert.Equal("-- Üreten: CORP\\ahmet\r\n-- Tarih: 2026-11-27 09:05:03\r\n" + body, script);
    }

    [Theory]
    [InlineData(@"CORP\ahmet", new string[0], true)]
    [InlineData(null, new string[0], false)]
    [InlineData(@"CORP\ahmet", new[] { @"corp\AHMET" }, true)]
    [InlineData(@"CORP\mehmet", new[] { @"CORP\ahmet", " " }, false)]
    public void Allowed_users_list_is_optional(string? user, string[] allowed, bool expected)
    {
        Assert.Equal(expected, AllowedUsersHandler.IsAllowed(user, allowed));
    }

    [Fact]
    public void Sample_excel_has_data_and_help_sheets()
    {
        using MemoryStream stream = new(PaymentPlanScriptSampleExcel.Build());
        using DocumentFormat.OpenXml.Packaging.SpreadsheetDocument document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, false);

        string[] names = [.. document.WorkbookPart!.Workbook!.Sheets!.Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().Select(s => s.Name!.Value!)];

        Assert.Equal(["Ödeme Planı", "Açıklamalar"], names);
        Assert.Equal(Encoding.UTF8.GetBytes("Ödeme Planı"), Encoding.UTF8.GetBytes(names[0]));
    }
}
