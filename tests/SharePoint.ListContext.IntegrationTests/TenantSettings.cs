using System.Security.Cryptography.X509Certificates;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using PnP.Core.Auth;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// The tenant that the integration tests and the benchmarks run on: how to sign in, and the addresses of its Sites. Git ignores the file they
/// are in, so the repository names no tenant; README.md says what to put in it.
/// </summary>
internal static class TenantSettings
{
    private const string FileName = "appsettings.local.json";

    /// <summary>Adds the settings, and PnP.Core, which signs in as the app itself with the certificate they name.</summary>
    public static void AddTenant(this IHostApplicationBuilder builder)
    {
        builder.Configuration.AddJsonFile(FileName, optional: true);
        var signIn = builder.Configuration.GetSection("SignIn");
        if (signIn["CertificateThumbprint"] is not { Length: > 0 } thumbprint)
        {
            throw new InvalidOperationException(
                $"There is no tenant to run on: put yours in tests/SharePoint.ListContext.IntegrationTests/{FileName}, as README.md there says.");
        }

        builder.Services.AddPnPCore(options =>
        {
            options.DefaultAuthenticationProvider = new X509CertificateAuthenticationProvider(
                signIn["ClientId"], signIn["TenantId"], StoreName.My, StoreLocation.CurrentUser, thumbprint);
            options.DisableTelemetry = true;
        });
    }
}
