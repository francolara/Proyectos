// Firma: FRANCO LARA - 05/11/2026 | Registra captcha manual acotado y separa límite de imágenes/renovación de los intentos de acceso.
using System.Globalization;
using Microsoft.AspNetCore.Localization;
using System.Threading.RateLimiting;
using AdmFralsetech.Application.Security;
using AdmFralsetech.Infrastructure;
using AdmFralsetech.Infrastructure.Security;
using AdmFralsetech.Web.Security;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Identity;

var builder = WebApplication.CreateBuilder(args);
ReverseProxyConfiguration.Configure(builder);
builder.Services.AddControllersWithViews(options => options.Filters.Add(new Microsoft.AspNetCore.Mvc.AutoValidateAntiforgeryTokenAttribute()));
builder.Services.Configure<Microsoft.AspNetCore.Mvc.MvcOptions>(options => options.Filters.Add<AdmFralsetech.Web.MaintenanceUnavailableFilter>());
builder.Services.Configure<RequestLocalizationOptions>(options =>
{
    var culture = new CultureInfo("es-PE");
    options.DefaultRequestCulture = new RequestCulture(culture);
    options.SupportedCultures = [culture];
    options.SupportedUICultures = [culture];
});
builder.Services.AddSingleton<TimeProvider>(TimeProvider.System);
builder.Services.AddScoped(_ => new SqlConnectionFactory(builder.Configuration.GetConnectionString("AdmFralsetech") ?? ""));
builder.Services.AddScoped<IAccessRepository, SqlAccessRepository>();
builder.Services.AddScoped<ISecurityAdministrationRepository, SqlSecurityAdministrationRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Maintenance.IMaintenanceRepository, AdmFralsetech.Infrastructure.Maintenance.SqlMaintenanceRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Maintenance.ITaxRateRepository, AdmFralsetech.Infrastructure.Maintenance.SqlTaxRateRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Maintenance.ICompanySettingsRepository, AdmFralsetech.Infrastructure.Maintenance.SqlCompanySettingsRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Commercial.ICommercialParametersRepository, AdmFralsetech.Infrastructure.Commercial.SqlCommercialParametersRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Commercial.IQuotationRepository, AdmFralsetech.Infrastructure.Commercial.SqlQuotationRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Commercial.IInvoiceRepository, AdmFralsetech.Infrastructure.Commercial.SqlInvoiceRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Commercial.ISunatRepository, AdmFralsetech.Infrastructure.Commercial.SqlSunatRepository>();
builder.Services.AddScoped<AdmFralsetech.Application.Commercial.IDashboardRepository, AdmFralsetech.Infrastructure.Commercial.SqlDashboardRepository>();
// Facturación electrónica: certificado y usuario SOL desde user-secrets o variables de entorno (Sunat__CertificatePath, Sunat__SolUser...).
var sunatOptions = builder.Configuration.GetSection("Sunat").Get<AdmFralsetech.Infrastructure.Sunat.SunatOptions>() ?? new();
builder.Services.AddSingleton(sunatOptions);
builder.Services.AddHttpClient<AdmFralsetech.Infrastructure.Sunat.SunatSoapClient>(client => client.Timeout = TimeSpan.FromSeconds(sunatOptions.TimeoutSeconds));
builder.Services.AddScoped<AdmFralsetech.Application.Commercial.IElectronicInvoicing, AdmFralsetech.Infrastructure.Sunat.ElectronicInvoicingService>();
builder.Services.Configure<AdmFralsetech.Web.Services.CloudflareR2Settings>(builder.Configuration.GetSection("CloudflareR2"));
builder.Services.AddScoped<AdmFralsetech.Web.Services.IR2ObjectClient,AdmFralsetech.Web.Services.CloudflareR2ObjectClient>();
// Firma: FRANCO LARA - 05/12/2026 | Sin credenciales de R2 (desarrollo local) la firma se guarda en una carpeta privada fuera de wwwroot.
if (string.IsNullOrWhiteSpace(builder.Configuration["CloudflareR2:AccessKeyId"]))
    builder.Services.AddScoped<AdmFralsetech.Web.Services.IDocumentFileStore,AdmFralsetech.Web.Services.PrivateDocumentFileStore>();
else
    builder.Services.AddScoped<AdmFralsetech.Web.Services.IDocumentFileStore,AdmFralsetech.Web.Services.R2DocumentFileStore>();
builder.Services.AddScoped<IPasswordHasher<AccessAccount>, PasswordHasher<AccessAccount>>();
builder.Services.Configure<CloudflareTurnstileSettings>(builder.Configuration.GetSection("CloudflareTurnstile"));
builder.Services.AddHttpClient<ITurnstileVerifier,CloudflareTurnstileVerifier>(client=>client.Timeout=TimeSpan.FromSeconds(10));
builder.Services.AddSingleton<ManualCaptchaService>();
builder.Services.AddScoped<AccessService>();
builder.Services.AddScoped<AdmCookieEvents>();
builder.Services.AddAuthentication("AdmCookie").AddCookie("AdmCookie", options =>
{
    options.Cookie.Name = "__Host-Adm.Session";
    options.Cookie.SecurePolicy = CookieSecurePolicy.Always;
    options.Cookie.HttpOnly = true;
    options.Cookie.SameSite = SameSiteMode.Lax;
    options.LoginPath = "/Acceso";
    options.AccessDeniedPath = "/Denegado";
    options.ExpireTimeSpan = TimeSpan.FromMinutes(30);
    options.SlidingExpiration = true;
    options.EventsType = typeof(AdmCookieEvents);
});
builder.Services.AddAuthorization(options =>
{
    options.FallbackPolicy = new AuthorizationPolicyBuilder().RequireAuthenticatedUser().Build();
    foreach (var permission in new[] { "CLIENTES.CONSULTAR", "CONTACTOS.CONSULTAR", "TIPO_CAMBIO.CONSULTAR", "PRODUCTOS.CONSULTAR", "COTIZACIONES.CONSULTAR", "COMPROBANTES.CONSULTAR", "USUARIOS.CONSULTAR", "CONFIGURACION.CONSULTAR", "AUDITORIA.CONSULTAR" })
        options.AddPolicy(permission, policy => policy.RequireClaim(AccessService.PermissionClaim, permission));
});
builder.Services.AddSingleton<IAuthorizationPolicyProvider, PermissionPolicyProvider>();
builder.Services.AddRateLimiter(options =>
{
    options.RejectionStatusCode = StatusCodes.Status429TooManyRequests;
    options.OnRejected = async (context, cancellationToken) =>
    {
        context.HttpContext.Response.Headers.RetryAfter = "60";
        context.HttpContext.Response.ContentType = "text/plain; charset=utf-8";
        await context.HttpContext.Response.WriteAsync("Demasiados intentos de acceso. Espera un minuto e inténtalo nuevamente.", cancellationToken);
    };
    options.AddPolicy("captcha", context => RateLimitPartition.GetFixedWindowLimiter(
        context.Connection.RemoteIpAddress?.ToString() ?? "local", _ => new FixedWindowRateLimiterOptions
        { PermitLimit = 120, Window = TimeSpan.FromMinutes(1), QueueLimit = 0 }));
    options.AddPolicy("access", context => RateLimitPartition.GetFixedWindowLimiter(
        context.Connection.RemoteIpAddress?.ToString() ?? "local", _ => new FixedWindowRateLimiterOptions
        { PermitLimit = 20, Window = TimeSpan.FromMinutes(1), QueueLimit = 0 }));
});
var protection = builder.Services.AddDataProtection().SetApplicationName("SistemaWebAdmFralsetech");
var keysPath = builder.Configuration["Security:DataProtectionPath"];
if (!string.IsNullOrWhiteSpace(keysPath)) protection.PersistKeysToFileSystem(new DirectoryInfo(keysPath));
else if (!builder.Environment.IsDevelopment())
    throw new InvalidOperationException("Configure Security:DataProtectionPath para conservar las claves de sesión.");

var app = builder.Build();
if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Error", createScopeForErrors: true);
    app.UseHsts();
}
app.UseForwardedHeaders();
app.UseHttpsRedirection();
app.Use(async (context, next) =>
{
    context.Response.OnStarting(() =>
    {
        if (context.Response.ContentType?.StartsWith("text/html", StringComparison.OrdinalIgnoreCase) == true)
            context.Response.Headers.CacheControl = "no-store";
        context.Response.Headers["X-Content-Type-Options"] = "nosniff";
        return Task.CompletedTask;
    });
    await next();
});
app.UseRequestLocalization();
app.UseRouting();
app.UseAuthentication();
app.Use(async (context, next) =>
{
    if (context.User.HasClaim(AccessService.MandatoryPasswordClaim, "true") &&
        context.GetEndpoint()?.Metadata.GetMetadata<AdmFralsetech.Web.Security.PasswordChangeAllowedAttribute>() is null)
    {
        if (HttpMethods.IsGet(context.Request.Method) && context.Request.Headers.Accept.ToString().Contains("text/html", StringComparison.OrdinalIgnoreCase))
            context.Response.Redirect("/Cuenta/CambiarClave");
        else
            context.Response.StatusCode = StatusCodes.Status403Forbidden;
        return;
    }
    await next();
});
app.UseAuthorization();
app.UseRateLimiter();
app.UseAntiforgery();
app.MapGet("/health/live",()=>Results.Text("ok","text/plain")).AllowAnonymous();
app.MapStaticAssets().WithMetadata(new PasswordChangeAllowedAttribute()).AllowAnonymous();
app.MapControllerRoute(name: "default", pattern: "{controller=Home}/{action=Index}/{id?}");
app.Run();

public partial class Program;
