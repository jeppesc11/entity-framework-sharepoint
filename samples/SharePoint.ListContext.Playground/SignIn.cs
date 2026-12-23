using System.Security.Cryptography.X509Certificates;
using Microsoft.Extensions.Configuration;
using PnP.Core.Auth;
using PnP.Core.Services;

namespace SharePoint.Lists.Playground;

/// <summary>Signs in as you, in the browser, or as the app itself, if the settings name a certificate.</summary>
internal static class SignIn
{
    public static IAuthenticationProvider From(IConfiguration settings) =>
        settings["CertificateThumbprint"] is { Length: > 0 } thumbprint
            ? new X509CertificateAuthenticationProvider(settings["ClientId"], settings["TenantId"], StoreName.My, StoreLocation.CurrentUser, thumbprint)
            : new InteractiveAuthenticationProvider(settings["ClientId"], settings["TenantId"], new Uri("http://localhost"));
}
