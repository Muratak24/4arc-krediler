using Microsoft.AspNetCore.Authentication.Negotiate;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Http.Features;
using PaymentPlanScript.Auth;
using PaymentPlanScript.Services;

WebApplicationBuilder builder = WebApplication.CreateBuilder(args);

builder.Services.Configure<PaymentPlanScriptOptions>(builder.Configuration.GetSection(PaymentPlanScriptOptions.SectionName));

builder.Services.AddAuthentication(NegotiateDefaults.AuthenticationScheme).AddNegotiate();
builder.Services.AddSingleton<IAuthorizationHandler, AllowedUsersHandler>();
builder.Services.AddAuthorization(options =>
{
    options.FallbackPolicy = new AuthorizationPolicyBuilder()
        .RequireAuthenticatedUser()
        .AddRequirements(new AllowedUsersRequirement())
        .Build();
});

builder.Services.Configure<FormOptions>(options => options.MultipartBodyLengthLimit = PaymentPlanScriptOptions.RequestBodyLimitBytes);
builder.WebHost.ConfigureKestrel(options => options.Limits.MaxRequestBodySize = PaymentPlanScriptOptions.RequestBodyLimitBytes);

builder.Services.AddSingleton(TimeProvider.System);
builder.Services.AddSingleton<PaymentPlanScriptService>();
builder.Services.AddRazorPages();

WebApplication app = builder.Build();

if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Error");
}

app.UseStaticFiles();

// Durum sayfası kimlik doğrulamadan SONRA: yeniden çalıştırma Negotiate el sıkışmasını tekrar başlatmasın
// ("incomplete authentication context"). El sıkışmanın kendi 401'leri buraya hiç uğramaz.
app.UseAuthentication();
app.UseStatusCodePagesWithReExecute("/StatusCode", "?code={0}");
app.UseRouting();
app.UseAuthorization();
app.MapRazorPages();

app.Run();
