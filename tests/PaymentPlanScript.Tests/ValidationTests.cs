using PaymentPlanScript.Services;

namespace PaymentPlanScript.Tests;

public class ValidationTests
{
    private const string RequestNo = "AB-1234567";

    private static PaymentPlanValidationException Fails(PaymentPlanUpload? upload, string? requestNo = RequestNo)
        => Assert.Throws<PaymentPlanValidationException>(() => TestExcel.Service().CreateScript(upload, requestNo));

    [Fact]
    public void Sample_excel_produces_a_script_without_warnings()
    {
        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(TestExcel.FromSample().ToUpload(), RequestNo);

        Assert.Equal(1000, result.Preview.BranchCode);
        Assert.Equal(12345, result.Preview.ReferenceNo);
        Assert.Equal(100001, result.Preview.CustomerNo);
        Assert.Equal(3, result.Preview.Rows.Count);
        Assert.Equal(18000m, result.Preview.TotalInterest);
        Assert.Empty(result.Preview.Warnings);
        Assert.Equal("odeme-plani-1000-12345.sql", result.FileName);
        Assert.Contains("LAST_UPDATING_USER_CODE='BATCH_AB-1234567'", result.Script);
    }

    [Fact]
    public void Missing_branch_code_fails_every_row()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().Clear("B1").ToUpload());

        Assert.Equal("FILE_DATA_ALL_ROWS_FAILED", error.Code);
        Assert.Equal(
            "Dosyada geçerli satır yok; 3 satırın tamamı hatalı. İlk hatalar: "
            + "Satır 7 [BranchCode]: Zorunlu alan boş. | Satır 8 [BranchCode]: Zorunlu alan boş. | Satır 9 [BranchCode]: Zorunlu alan boş.",
            error.Message);
    }

    [Fact]
    public void Missing_reference_no_fails_every_row()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().Clear("B2").ToUpload());

        Assert.Equal("FILE_DATA_ALL_ROWS_FAILED", error.Code);
        Assert.Contains("Satır 7 [ReferenceNo]: Zorunlu alan boş.", error.Message);
    }

    [Fact]
    public void Missing_customer_no_is_allowed_because_it_is_optional_in_retina()
    {
        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(TestExcel.FromSample().Clear("B3").ToUpload(), RequestNo);

        Assert.Null(result.Preview.CustomerNo);
        Assert.Equal(3, result.Preview.Rows.Count);
    }

    [Fact]
    public void Branch_code_that_is_not_a_number_is_reported_as_expression_result()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().Text("B1", "ŞUBE").ToUpload());

        Assert.Contains("Satır 7 [BranchCode]: İfade sonucu: 'ŞUBE' sayıya çevrilemedi.", error.Message);
    }

    [Fact]
    public void Excel_without_installment_rows_fails()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().ClearRow(7).ClearRow(8).ClearRow(9).ToUpload());

        Assert.Equal("PAYMENT_PLAN_SCRIPT_EMPTY", error.Code);
        Assert.Equal("Excel dosyasında taksit satırı bulunamadı.", error.Message);
    }

    [Fact]
    public void Empty_installment_row_stops_reading()
    {
        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(TestExcel.FromSample().ClearRow(8).ToUpload(), RequestNo);

        Assert.Single(result.Preview.Rows);
    }

    [Fact]
    public void Installment_row_with_missing_required_fields_fails_with_row_numbers()
    {
        TestExcel excel = TestExcel.FromSample();
        foreach (string column in new[] { "B", "C", "D", "E", "F", "G", "H", "I", "M", "Q", "S", "W", "X", "Y" })
        {
            excel.Clear(column + "8");
        }

        PaymentPlanValidationException error = Fails(excel.ToUpload());

        Assert.Equal("PAYMENT_PLAN_SCRIPT_READ_FAILED", error.Code);
        Assert.StartsWith("Excel dosyası okunamadı:\nSatır 8 (PeriodStartDate): Zorunlu alan boş.\nSatır 8 (PeriodEndDate): Zorunlu alan boş.", error.Message);
        Assert.Contains("\n… ve 2 hata daha.", error.Message);
    }

    [Fact]
    public void Invalid_date_fails()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().Text("B8", "31.02.2027").ToUpload());

        Assert.Equal("PAYMENT_PLAN_SCRIPT_READ_FAILED", error.Code);
        Assert.Equal("Excel dosyası okunamadı:\nSatır 8 (PeriodStartDate): '31.02.2027' tarihe çevrilemedi (beklenen: dd.MM.yyyy).", error.Message);
    }

    [Fact]
    public void Invalid_amount_fails()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().Text("G8", "abc").ToUpload());

        Assert.Equal("Excel dosyası okunamadı:\nSatır 8 (RemainingPrincipal): 'abc' sayıya çevrilemedi.", error.Message);
    }

    [Fact]
    public void Invalid_yes_no_fails()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().Text("W8", "Belki").ToUpload());

        Assert.Equal(
            "Excel dosyası okunamadı:\nSatır 8 (InstallmentPaid): 'Belki' mantıksal değere çevrilemedi (evet/hayır, true/false, 1/0).",
            error.Message);
    }

    [Fact]
    public void Duplicate_sequence_number_fails()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().Number("A8", 1).ToUpload());

        Assert.Equal("PAYMENT_PLAN_SCRIPT_DUPLICATE_SEQ", error.Code);
        Assert.Equal("Aynı sıra numarası birden fazla satırda var: 1.", error.Message);
    }

    [Fact]
    public void File_larger_than_10_mb_is_rejected_without_reading_it()
    {
        PaymentPlanUpload upload = new("plan.xlsx", 10L * 1024 * 1024 + 1, () => throw new InvalidOperationException("okunmamalı"));

        PaymentPlanValidationException error = Fails(upload);

        Assert.Equal("PAYMENT_PLAN_SCRIPT_FILE_TOO_LARGE", error.Code);
        Assert.Equal("Dosya en fazla 10 MB olabilir.", error.Message);
    }

    [Fact]
    public void File_of_exactly_10_mb_passes_the_size_check()
    {
        byte[] bytes = TestExcel.FromSample().ToBytes();
        PaymentPlanUpload upload = new("plan.xlsx", 10L * 1024 * 1024, () => new MemoryStream(bytes, writable: false));

        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(upload, RequestNo);

        Assert.Equal(3, result.Preview.Rows.Count);
    }

    [Theory]
    [InlineData("plan.csv")]
    [InlineData("plan.pdf")]
    [InlineData("plan.xlsm")]
    [InlineData("plan")]
    public void Non_xlsx_file_is_rejected(string fileName)
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().ToUpload(fileName));

        Assert.Equal("PAYMENT_PLAN_SCRIPT_FILE_TYPE", error.Code);
        Assert.Equal("Yalnız .xlsx uzantılı Excel dosyası yüklenebilir.", error.Message);
    }

    [Fact]
    public void Old_xls_file_gets_its_own_message()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().ToUpload("plan.xls"));

        Assert.Equal("Eski .xls biçimi desteklenmez; dosyayı Excel'de .xlsx olarak kaydedip tekrar yükleyin.", error.Message);
    }

    [Fact]
    public void Xlsx_name_with_other_content_is_unreadable()
    {
        PaymentPlanValidationException error = Fails(TestExcel.Upload("Sıra;Tarih\n1;01.01.2027"u8.ToArray()));

        Assert.Equal("FILE_DATA_FILE_UNREADABLE", error.Code);
        Assert.StartsWith("Dosya xlsx olarak açılamadı (", error.Message);
    }

    [Fact]
    public void Missing_file_fails()
    {
        PaymentPlanValidationException error = Fails(null);

        Assert.Equal("Tek bir Excel dosyası eklenmelidir.", error.Message);
    }

    [Fact]
    public void Header_row_must_not_be_empty()
    {
        PaymentPlanValidationException error = Fails(TestExcel.FromSample().ClearRow(6).ToUpload());

        Assert.Equal("FILE_DATA_HEADER_NOT_FOUND", error.Code);
        Assert.Equal("Başlık satırı (6) boş.", error.Message);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("AB 1234567")]
    [InlineData("AB_1234567")]
    [InlineData("AB-123456789012345678")]
    [InlineData("'; DROP TABLE x;--")]
    public void Invalid_request_no_is_rejected_before_the_file_is_read(string? requestNo)
        => AssertRequestNoRejected(requestNo);

    [Fact]
    public void Request_no_of_20_characters_is_accepted()
    {
        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(TestExcel.FromSample().ToUpload(), "AB-12345678901234567");

        Assert.Contains("'BATCH_AB-12345678901234567'", result.Script);
    }

    private static void AssertRequestNoRejected(string? requestNo)
    {
        PaymentPlanUpload upload = new("plan.xlsx", 100, () => throw new InvalidOperationException("okunmamalı"));

        PaymentPlanValidationException error = Fails(upload, requestNo);

        Assert.Equal("PAYMENT_PLAN_SCRIPT_REQUEST_NO_INVALID", error.Code);
        Assert.Equal("Talep no yalnız harf, rakam ve tire içerebilir (en fazla 20 karakter).", error.Message);
    }

    [Fact]
    public void Request_no_is_trimmed()
    {
        PaymentPlanScriptResult result = TestExcel.Service().CreateScript(TestExcel.FromSample().ToUpload(), "  AB-1  ");

        Assert.Contains("'BATCH_AB-1'", result.Script);
    }
}
