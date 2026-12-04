using System.Text.RegularExpressions;

namespace PaymentPlanScript.Services;

// Script ekranlarının ortak girdi kontrolleri: yüklenen Excel dosyası ve talep no. Hata kodları ekranın önekiyle
// üretilir (örn. PAYMENT_PLAN_SCRIPT_FILE_TYPE, KMH_RATE_SCRIPT_FILE_TYPE).
internal static partial class ScriptInputs
{
    public static PaymentPlanUpload ValidFile(PaymentPlanUpload? file, PaymentPlanScriptOptions settings, string codePrefix)
    {
        if (file is null || string.IsNullOrWhiteSpace(file.FileName))
        {
            throw new PaymentPlanValidationException("Tek bir Excel dosyası eklenmelidir.", codePrefix + "_FILE_REQUIRED");
        }

        string extension = Path.GetExtension(file.FileName).ToLowerInvariant();
        if (extension == ".xls")
        {
            throw new PaymentPlanValidationException(
                "Eski .xls biçimi desteklenmez; dosyayı Excel'de .xlsx olarak kaydedip tekrar yükleyin.", codePrefix + "_FILE_TYPE");
        }

        if (extension != ".xlsx")
        {
            throw new PaymentPlanValidationException("Yalnız .xlsx uzantılı Excel dosyası yüklenebilir.", codePrefix + "_FILE_TYPE");
        }

        if (file.Length == 0)
        {
            throw new PaymentPlanValidationException("Yüklenen dosya boş.", codePrefix + "_FILE_EMPTY");
        }

        if (file.Length > settings.MaxFileSizeBytes)
        {
            throw new PaymentPlanValidationException(
                $"Dosya en fazla {settings.MaxFileSizeMb} MB olabilir.", codePrefix + "_FILE_TOO_LARGE");
        }

        return file;
    }

    public static Stream OpenSeekable(PaymentPlanUpload file)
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

    public static string ValidRequestNo(string? requestNo, string codePrefix)
    {
        string ticket = (requestNo ?? string.Empty).Trim();
        if (!RequestNoPattern().IsMatch(ticket))
        {
            throw new PaymentPlanValidationException(
                "Talep no yalnız harf, rakam ve tire içerebilir (en fazla 20 karakter).", codePrefix + "_REQUEST_NO_INVALID");
        }

        return ticket;
    }

    [GeneratedRegex("^[A-Za-z0-9-]{1,20}$")]
    private static partial Regex RequestNoPattern();
}
