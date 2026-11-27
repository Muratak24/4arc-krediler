using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;
using Microsoft.Extensions.Options;
using PaymentPlanScript.Services;

namespace PaymentPlanScript.Pages;

public class IndexModel(
    PaymentPlanScriptService service,
    IOptions<PaymentPlanScriptOptions> options,
    TimeProvider timeProvider,
    ILogger<IndexModel> logger) : PageModel
{
    [BindProperty]
    public IFormFile? ExcelFile { get; set; }

    [BindProperty]
    public string? RequestNo { get; set; }

    public string? ErrorMessage { get; private set; }

    public PaymentPlanScriptPreview? Preview { get; private set; }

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
        return File(PaymentPlanScriptSampleExcel.Build(), PaymentPlanScriptSampleExcel.MimeType, PaymentPlanScriptSampleExcel.FileName);
    }

    public IActionResult OnPost()
    {
        PaymentPlanUpload? upload = ExcelFile is null
            ? null
            : new PaymentPlanUpload(ExcelFile.FileName, ExcelFile.Length, ExcelFile.OpenReadStream);

        try
        {
            PaymentPlanScriptResult result = service.CreateScript(upload, RequestNo);
            string script = PaymentPlanScriptService.WithHeader(result.Script, User.Identity?.Name, timeProvider.GetLocalNow());

            Preview = result.Preview;
            Script = script;
            ScriptBase64 = Convert.ToBase64String(PaymentPlanScriptService.ScriptEncoding.GetBytes(script));
            ScriptFileName = result.FileName;

            logger.LogInformation(
                "Script üretildi: kullanıcı {User}, şube {Branch}, referans {Reference}, {Count} taksit",
                User.Identity?.Name, result.Preview.BranchCode, result.Preview.ReferenceNo, result.Preview.Rows.Count);
        }
        catch (PaymentPlanValidationException ex)
        {
            ErrorMessage = ex.Message;
            logger.LogInformation("Script üretilemedi ({Code}): kullanıcı {User}", ex.Code, User.Identity?.Name);
        }

        return Page();
    }
}
