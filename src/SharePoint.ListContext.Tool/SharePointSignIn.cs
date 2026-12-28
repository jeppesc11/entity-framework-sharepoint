using System.Security.Cryptography.X509Certificates;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Auth;
using PnP.Core.Services;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.Tool;

/// <summary>
/// Signs in to SharePoint with PnP.Core.Auth (ADR 0006). Tokens are kept in memory only, by PnP.Core.Auth, for as long as
/// the tool runs.
/// </summary>
internal static class SharePointSignIn
{
    /// <summary>Long enough to change a password or answer a multi-factor prompt, as MSAL's documentation recommends.</summary>
    private static readonly TimeSpan BrowserPatience = TimeSpan.FromMinutes(5);

    /// <summary>A scaffolder that signs in with its first request; none is sent, and no browser opened, until it reads.</summary>
    /// <exception cref="ScaffoldingException">The certificate cannot be used.</exception>
    public static Scaffolder With(SignIn signIn) => ScaffolderWith(signIn switch
    {
        CertificateSignIn certificate =>
            new X509CertificateAuthenticationProvider(certificate.ClientId, certificate.TenantId, FindCertificate(certificate.Thumbprint)),
        BrowserSignIn browser => new BrowserAuthentication(
            new InteractiveAuthenticationProvider(browser.ClientId, browser.TenantId, new Uri("http://localhost")),
            BrowserPatience),
        _ => throw new NotSupportedException($"{signIn.GetType().Name} is not a way to sign in that this tool knows."),
    });

    /// <summary>A scaffolder that signs in with this provider.</summary>
    /// <param name="authentication">The provider.</param>
    /// <param name="register">What a test has in place of the connection to SharePoint.</param>
    internal static Scaffolder ScaffolderWith(IAuthenticationProvider authentication, Action<IServiceCollection>? register = null)
    {
        var services = new ServiceCollection()
            .AddPnPCore(options =>
            {
                options.DefaultAuthenticationProvider = authentication;
                options.HttpRequests.UserAgent = $"NONISV|SharePoint.ListContext|Tool/{ScaffoldCommand.Version}";
                options.DisableTelemetry = true;
            })
            .Services;
        services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new WholeAnswers());
        register?.Invoke(services);

        // Lives as long as the process, as the authentication does: the tool reads once and ends.
        return new Scaffolder(services.BuildServiceProvider().GetRequiredService<IPnPContextFactory>());
    }

    /// <summary>The certificate with this thumbprint, from the user's personal store or the machine's.</summary>
    private static X509Certificate2 FindCertificate(string thumbprint)
    {
        // On Linux, the machine has no personal store, and .NET throws at opening one.
        StoreLocation[] locations = OperatingSystem.IsLinux() ? [StoreLocation.CurrentUser] : [StoreLocation.CurrentUser, StoreLocation.LocalMachine];
        foreach (var location in locations)
        {
            using var store = new X509Store(StoreName.My, location);
            store.Open(OpenFlags.ReadOnly);
            if (store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, validOnly: false) is [{ HasPrivateKey: true } certificate, ..])
            {
                return certificate;
            }
        }

        throw new ScaffoldingException(
            $"No certificate with thumbprint {thumbprint} and a private key is in the personal certificate store of {string.Join(" or ", locations)}.");
    }
}
