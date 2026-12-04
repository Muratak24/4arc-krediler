using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.Extensions.Options;
using PaymentPlanScript.Services;
using PaymentPlanScript.Services.Kmh;

namespace PaymentPlanScript.Pages;

public class YtsModel(
    KmhRateScriptService service,
    IOptions<PaymentPlanScriptOptions> options,
    TimeProvider timeProvider,
    ILogger<YtsModel> logger) : PageModel
{
    [BindProperty]
    public IFormFile? ExcelFile { get; set; }

    [BindProperty]
    public string? RequestNo { get; set; }

    public string? ErrorMessage { get; private set; }

    public KmhRatePreview? Preview { get; private set; }

    public string? Script { get; private set; }

    public string? ScriptBase64 { get; private set; }

    public string? ScriptFileName { get; private set; }

    public int MaxFileSizeMb => options.Value.MaxFileSizeMb;

    public long MaxFileSizeBytes => options.Value.MaxFileSizeBytes;

    public void OnGet()
    {
    }

    public IActionResult OnGetSample()
    {
        return File(KmhRateSampleExcel.Build(), KmhRateSampleExcel.MimeType, KmhRateSampleExcel.FileName);
    }

    public IActionResult OnPost()
    {
        PaymentPlanUpload? upload = ExcelFile is null
            ? null
            : new PaymentPlanUpload(ExcelFile.FileName, ExcelFile.Length, ExcelFile.OpenReadStream);

        try
        {
            KmhRateScriptResult result = service.CreateScript(upload, RequestNo);
            string script = PaymentPlanScriptService.WithHeader(result.Script, User.Identity?.Name, timeProvider.GetLocalNow());

            Preview = result.Preview;
            Script = script;
            ScriptBase64 = Convert.ToBase64String(PaymentPlanScriptService.ScriptEncoding.GetBytes(script));
            ScriptFileName = result.FileName;

            logger.LogInformation(
                "KMH faiz oranı script'i üretildi: kullanıcı {User}, {Count} hesap", User.Identity?.Name, result.Preview.Rows.Count);
        }
        catch (PaymentPlanValidationException ex)
        {
            ErrorMessage = ex.Message;
            logger.LogInformation("KMH faiz oranı script'i üretilemedi ({Code}): kullanıcı {User}", ex.Code, User.Identity?.Name);
        }

        return Page();
    }
}
