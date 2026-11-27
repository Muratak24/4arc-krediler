using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.RazorPages;

namespace PaymentPlanScript.Pages;

[AllowAnonymous]
[IgnoreAntiforgeryToken]
[ResponseCache(Duration = 0, Location = ResponseCacheLocation.None, NoStore = true)]
public class StatusCodeModel : PageModel
{
    public string Title { get; private set; } = "Hata";

    public string Message { get; private set; } = string.Empty;

    public void OnGet(int code)
    {
        (Title, Message) = code switch
        {
            401 => ("Oturum açılamadı", "Windows hesabınızla oturum açmanız gerekiyor. Tarayıcınızın Windows kimlik doğrulamasına izin verdiğinden emin olun."),
            403 => ("Yetkiniz yok", $"{User.Identity?.Name} kullanıcısının bu uygulamaya erişim izni yok. Erişim için sistem yöneticisine başvurun."),
            404 => ("Sayfa bulunamadı", "Aradığınız sayfa yok."),
            413 => ("Dosya çok büyük", "Yüklenen dosya izin verilen boyutu aşıyor (en fazla 10 MB)."),
            _ => ("Hata", $"İstek tamamlanamadı (HTTP {code}).")
        };
    }
}
