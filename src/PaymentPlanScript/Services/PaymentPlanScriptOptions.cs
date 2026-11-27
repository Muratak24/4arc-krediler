namespace PaymentPlanScript.Services;

public sealed class PaymentPlanScriptOptions
{
    public const string SectionName = "PaymentPlanScript";

    public const int DefaultMaxFileSizeMb = 10;

    // Form alanları ve multipart sınırları için dosya sınırının üstünde biraz pay: 10 MB'yi biraz aşan dosya sunucuya
    // ulaşsın ve kullanıcı anlaşılır bir mesaj görsün. Bunun da üstündeki istek sunucu tarafından reddedilir.
    public const long RequestBodyLimitBytes = 12L * 1024 * 1024;

    // Boşsa domain'de oturum açmış herkes girer; doluysa yalnız listedekiler (DOMAIN\kullanici, büyük/küçük harf duyarsız).
    public List<string> AllowedUsers { get; set; } = [];

    public int MaxFileSizeMb { get; set; } = DefaultMaxFileSizeMb;

    public long MaxFileSizeBytes => (long)MaxFileSizeMb * 1024 * 1024;
}
