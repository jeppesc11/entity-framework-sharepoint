# Signing in

The scaffolding tool and your application each sign in to SharePoint through an app registration in Microsoft Entra ID. They can use the same one
while you try things out. In production, give each application [one of its own](#more-settings).

There are two ways to do it:

| | In the browser | With a certificate |
|---|---|---|
| Who reads and writes | You: only what you have access to yourself | The app itself |
| Good for | Scaffolding, and trying things out | A server or a nightly job, where nobody signs in |
| Kind of permission | Delegated | Application |
| Who consents | You, or an administrator | An administrator |

A web application can also sign in [as each of its users](#as-each-of-your-users), and an application can serve [several tenants](#several-tenants).
All of this is for Microsoft's worldwide cloud: those of the US government and of China [sign in elsewhere](#in-another-cloud).

## In the browser

This [PnP PowerShell](https://pnp.github.io/powershell/) command makes an app registration for it. It has you sign in, asks for your consent, and prints
the client id. The tool only reads, so `AllSites.Read` is enough for it. If your application is to save with the same app registration, write `AllSites.Write` instead:

```powershell
Register-PnPEntraIDAppForInteractiveLogin `
  -ApplicationName "SharePoint.ListContext" `
  -Tenant contoso.onmicrosoft.com `
  -SharePointDelegatePermissions AllSites.Read
```

Keep the last parameter: without it, the app also asks for full control of every Site, and more.

To make one by hand, go to the [Microsoft Entra admin center](https://entra.microsoft.com):

1. Under **App registrations**, make a **New registration**. Give it any name, and leave the rest as it is.
2. Under **Authentication**, add the platform **Mobile and desktop applications**, with the redirect URI `http://localhost`.
3. Under **API permissions**, add **SharePoint**, **Delegated permissions**, `AllSites.Read`, or `AllSites.Write` for an application that saves. You
   consent to it when you sign in, or an administrator does it there for everybody.
4. Copy the **Application (client) ID** from the overview.

**The tool** finds the client id in the environment variable `ENTRAID_APP_ID` or `ENTRAID_CLIENT_ID`, which PnP PowerShell uses too. It gets the tenant from the
address of your Site: `contoso.onmicrosoft.com` for `contoso.sharepoint.com`. It says which it uses before the browser opens. To use others, give `--client-id` and
`--tenant-id`.

**Your application** signs in with this. To save, it needs `AllSites.Write`. The rest is as with [a certificate](#with-a-certificate):

```csharp
using PnP.Core.Auth;

var signIn = new InteractiveAuthenticationProvider(
    clientId: Environment.GetEnvironmentVariable("ENTRAID_APP_ID"),
    tenantId: "contoso.onmicrosoft.com",
    redirectUri: new Uri("http://localhost"));
```

If a user closes that window, nobody tells your application, and a query waits for them. So let them [cancel it](querying.md#cancelling-a-query), and the next one asks them again. Others who
need the same Site at that moment wait for them no longer than [a request may take](querying.md#when-sharepoint-is-busy).

## With a certificate

This is for a server or a nightly job. The app has access by itself, whoever starts it, so give it only the Sites that it needs. That takes two steps.

**Make the app registration.** This PnP PowerShell command, on Windows, makes one and a certificate, and puts the certificate in your certificate store. It ends by asking for the
consent of an administrator. [Its documentation](https://pnp.github.io/powershell/cmdlets/Register-PnPEntraIDApp.html) has more:

```powershell
Register-PnPEntraIDApp `
  -ApplicationName "Contoso.Sales" `
  -Tenant contoso.onmicrosoft.com `
  -Store CurrentUser `
  -SharePointApplicationPermissions Sites.Selected
```

It also writes the certificate to the folder that you are in, as a `.cer` and a `.pfx` file. The `.pfx` has the private key, and no password unless you gave one with
`-CertificatePassword`. Whoever has that file can sign in as your app, so delete it, or keep it where secrets are kept.

**Give the app a Site.** With `Sites.Selected`, it has access to none until you do. [This command](https://pnp.github.io/powershell/cmdlets/Grant-PnPEntraIDAppSitePermission.html) gives
it one, and `-AppId` is the client id that the first command printed. Run it again for each Site:

- By [Microsoft's documentation](https://learn.microsoft.com/graph/api/site-post-permissions), it takes a SharePoint administrator, or a higher role, who is also a member of the Site.
  They sign in in the browser: the command does not work with a certificate.
- They do so through an app registration for PnP PowerShell, whose client id goes in the first line. It needs Microsoft Graph's delegated permission `Sites.FullControl.All`,
  with an administrator's consent. Do not give that to your application's own.

```powershell
Connect-PnPOnline -Url https://contoso.sharepoint.com/sites/sales-denmark -Interactive -ClientId 11111111-1111-1111-1111-111111111111
Grant-PnPEntraIDAppSitePermission `
  -AppId 00000000-0000-0000-0000-000000000000 `
  -DisplayName "Contoso.Sales" `
  -Permissions Write `
  -Site https://contoso.sharepoint.com/sites/sales-denmark
```

**The tool** uses the certificate if you give its thumbprint, together with the tenant and the client id. It looks for the certificate, with its private key, in your personal
certificate store and the machine's:

```sh
dotnet listcontext scaffold \
  --site Sales=https://contoso.sharepoint.com/sites/sales-denmark \
  --namespace Contoso.Sales --output Model \
  --tenant-id contoso.onmicrosoft.com \
  --client-id 00000000-0000-0000-0000-000000000000 \
  --certificate-thumbprint 0000000000000000000000000000000000000000
```

**Your application** gives the certificate to PnP.Core, whose default authentication provider the library uses. This is a whole console application. It needs one package more than
[the README installs](../README.md#get-started):

```sh
dotnet add package Microsoft.Extensions.Hosting
```

On .NET 8, put `--version "8.*"` after it. The newest version does not support .NET 8, and every build then warns of that.

```csharp
using System.Security.Cryptography.X509Certificates;
using Contoso.Sales;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using PnP.Core.Auth;
using SharePoint.Lists;

var builder = Host.CreateApplicationBuilder(args);
builder.Logging.AddFilter("System.Net.Http.HttpClient", LogLevel.Warning); // Otherwise .NET logs every request. The library logs a line for each query and each save.

var settings = builder.Configuration.GetSection("SignIn");
var signIn = new X509CertificateAuthenticationProvider(
    settings["ClientId"], settings["TenantId"], StoreName.My, StoreLocation.CurrentUser, settings["CertificateThumbprint"]);
builder.Services.AddPnPCore(options =>
{
    options.DefaultAuthenticationProvider = signIn;
    options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0"; // Tells SharePoint which application this is.
    options.DisableTelemetry = true; // Otherwise PnP.Core sends usage data to its makers.
});
builder.Services.AddListContext<SalesContext>();

using var host = builder.Build();
var factory = host.Services.GetRequiredService<IListContextFactory<SalesContext>>();
await using var context = factory.Create();

// Tells at once whether the app gets in, and whether the Lists still fit the model.
await context.ValidateModelAsync();
```

This is its `appsettings.json`, which holds no secret: the private key stays in the certificate store. It is read from the folder that the program is started in, which with
`dotnet run` is the project's:

```json
{
  "SignIn": {
    "TenantId": "contoso.onmicrosoft.com",
    "ClientId": "00000000-0000-0000-0000-000000000000",
    "CertificateThumbprint": "0000000000000000000000000000000000000000"
  }
}
```

A client secret does not work: SharePoint refuses an app that signs in with one.

### A certificate from somewhere else

The program above finds the certificate in the certificate store of the user it runs as. On a server, it often comes from somewhere else, such as files or a key vault. PnP.Core takes
any `X509Certificate2` that has its private key. This one is in two PEM files, which the settings name, and takes the place of `signIn` and `AddPnPCore` above:

```csharp
using System.Security.Cryptography.X509Certificates;
using PnP.Core.Auth;

var settings = builder.Configuration.GetSection("SignIn");
builder.Services.AddPnPCore(options =>
{
    var certificate = X509Certificate2.CreateFromPemFile(settings["CertificateFile"]!, settings["KeyFile"]);
    options.DefaultAuthenticationProvider = new X509CertificateAuthenticationProvider(settings["ClientId"], settings["TenantId"], certificate);
    options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0";
    options.DisableTelemetry = true;
});
```

For a certificate in Azure Key Vault, Microsoft's package `Azure.Security.KeyVault.Certificates` has
[`DownloadCertificateAsync`](https://learn.microsoft.com/dotnet/api/azure.security.keyvault.certificates.certificateclient.downloadcertificateasync), which gives an
`X509Certificate2`. That has not been tried here.

## As each of your users

A web application can read and save as whoever uses it. They then see only what they have access to, and what they save has their name.

**One provider signs in all of them, so it has to ask for each request whose it is.** PnP.Core has one default provider for the whole application, and the library hands a connection
on from one web request to the next, whoever that is from. Never make the default provider for one user: it would sign in everybody as them.

This one is for a web API that gets a token of the user's with each call, and exchanges it for one to SharePoint:

```csharp
using System.Net.Http.Headers;
using System.Security.Cryptography.X509Certificates;
using Microsoft.AspNetCore.Http;
using PnP.Core.Auth;
using PnP.Core.Services.Builder.Configuration;

var settings = builder.Configuration.GetSection("SignIn");
builder.Services.AddHttpContextAccessor();
builder.Services.AddPnPCore(options =>
{
    options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0";
    options.DisableTelemetry = true;
});
builder.Services.AddOptions<PnPCoreOptions>().Configure<IHttpContextAccessor>((options, web) =>
    options.DefaultAuthenticationProvider = new OnBehalfOfAuthenticationProvider(
        settings["ClientId"], settings["TenantId"], StoreName.My, StoreLocation.CurrentUser, settings["CertificateThumbprint"],
        userTokenProvider: () => AuthenticationHeaderValue.Parse(web.HttpContext!.Request.Headers.Authorization!).Parameter));
builder.Services.AddListContext<SalesContext>();
```

- The last argument is called for every request to SharePoint, and gives the token of the web request that is being answered. Where there is none, as in a job at night, a query or a
  save fails, and nothing is sent.
- What this takes in Microsoft Entra ID is in [Microsoft's guide to the on-behalf-of flow](https://learn.microsoft.com/entra/identity-platform/v2-oauth2-on-behalf-of-flow).
  For SharePoint, the app needs [a delegated permission](#which-permission).
- **When SharePoint throttles one user, all of them wait.** [By Microsoft's documentation](https://learn.microsoft.com/sharepoint/dev/general-development/how-to-avoid-getting-throttled-or-blocked-in-sharepoint-online#user-throttling),
  it has a limit for your application and one for each user, whatever programs they use. Its answer does not say which one it was, so the library has every request to the tenant
  [wait](querying.md#when-sharepoint-is-busy).
- **This sample has not been tried on a tenant.** That each query and save has the token of its own user is tested with a simulated SharePoint, also with many users at the same time.

Your application can also register a provider for each web request: an `IPnPContextFactory`, or the `IOptions<PnPContextFactoryOptions>` that PnP.Core's own is made with, as a scoped
service. No connection is then handed on to anybody else, which costs two more requests for each Site that a web request uses, and one for each List. If you inject
`IListContextFactory<SalesContext>`, make it scoped as well, or it refuses to create a context:

```csharp
builder.Services.AddListContext<SalesContext>(factoryLifetime: ServiceLifetime.Scoped);
```

If you bind its Sites in code, that comes first, as in Entity Framework Core's `AddDbContextFactory`: `AddListContext<SalesContext>(options => ..., ServiceLifetime.Scoped)`.

## Several tenants

If each of your customers has a tenant of its own, one application can still serve them all. PnP.Core has one default provider, and gives it the address with every request. So let that
one go by the host, and hand the request on to the provider for that tenant:

```csharp
using PnP.Core.Services;

namespace Contoso.Sales;

public sealed class SignInByHost(IReadOnlyDictionary<string, IAuthenticationProvider> tenants) : IAuthenticationProvider
{
    public Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) => For(resource).AuthenticateRequestAsync(resource, request);

    public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) => For(resource).GetAccessTokenAsync(resource, scopes);

    public Task<string> GetAccessTokenAsync(Uri resource) => For(resource).GetAccessTokenAsync(resource);

    // Never the sign-in of another tenant instead: its token would go to a host that it is not for.
    private IAuthenticationProvider For(Uri resource) =>
        tenants.TryGetValue(resource.Host, out var signIn) ? signIn : throw new InvalidOperationException($"The application has no sign-in for {resource.Host}.");
}
```

In `AddPnPCore`, give it a provider for each tenant. This one signs in to both with the same app registration and [certificate](#a-certificate-from-somewhere-else):

```csharp
using System.Security.Cryptography.X509Certificates;
using PnP.Core.Auth;
using PnP.Core.Services;

var settings = builder.Configuration.GetSection("SignIn");
builder.Services.AddPnPCore(options =>
{
    var certificate = X509Certificate2.CreateFromPemFile(settings["CertificateFile"]!, settings["KeyFile"]);
    options.DefaultAuthenticationProvider = new SignInByHost(new Dictionary<string, IAuthenticationProvider>(StringComparer.OrdinalIgnoreCase)
    {
        ["contoso.sharepoint.com"] = new X509CertificateAuthenticationProvider(settings["ClientId"], "contoso.onmicrosoft.com", certificate),
        ["fabrikam.sharepoint.com"] = new X509CertificateAuthenticationProvider(settings["ClientId"], "fabrikam.onmicrosoft.com", certificate),
    });
    options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0";
    options.DisableTelemetry = true;
});
```

Then [bind each context](sites.md#one-model-many-sites) to the Site of its customer. The contexts can run at the same time.

- **A Site on a host that is not there is refused.** The first query or save on it fails, the error names the host, and nothing is sent. So an address that somebody else has changed gets
  no token either.
- **In Microsoft Entra ID**, either make the app registration one that other tenants can use, which is the account type *Accounts in any organizational directory*, or make one in each
  tenant, and give each provider its own client id. Both ways, an administrator of each tenant consents, since these are application permissions.
  [Microsoft's guide](https://learn.microsoft.com/entra/identity-platform/howto-convert-app-to-be-multi-tenant) has the first way. With `Sites.Selected`, the app is also to be
  [given its Sites](#with-a-certificate) in each tenant.
- **This is for SharePoint, not for Microsoft Graph.** Graph has one address for all tenants, so there the host does not tell which tenant is meant, and `SignInByHost` refuses. The library
  asks nothing of Graph. If your application does through PnP.Core, open that context with the provider for its tenant: `IPnPContextFactory.CreateAsync` takes one.
- **When SharePoint throttles your application in one tenant**, only the requests to that host [wait](querying.md#when-sharepoint-is-busy), and the others go on.

**A real sign-in to two tenants has not been tried.** That each request has the token for its own host is tested with a simulated SharePoint, with many contexts on two hosts at the same time.

## In another cloud

Microsoft 365 for the US government (GCC High and DoD) and in China is in clouds of its own. Their Sites are on `sharepoint.us`, `sharepoint-mil.us` and `sharepoint.cn`, and they
have other addresses to sign in at. Plain GCC is on `sharepoint.com`, and signs in as everybody else does.

**Signing in to another cloud has not been tried, nor has the library been used there.** Only the worldwide cloud has. What is tested is that a provider made as below goes to the address
that it is given.

**The tool** only signs in to the worldwide cloud, and refuses a Site in another one. [Write the classes by hand](scaffolding.md#what-you-get), or call `Scaffolder`
[from a program of your own](scaffolding.md#from-a-program-of-your-own), which signs in as below.

**Your application** gives PnP.Core's provider the address in `AuthorityUri`. That is in its options: the constructors in the samples above take no address, and always go to
`login.microsoftonline.com`. This is with [a certificate from two files](#a-certificate-from-somewhere-else):

```csharp
using System.Security.Cryptography.X509Certificates;
using PnP.Core.Auth;
using PnP.Core.Auth.Services.Builder.Configuration;

var settings = builder.Configuration.GetSection("SignIn");
builder.Services.AddPnPCore(options =>
{
    options.DefaultAuthenticationProvider = new X509CertificateAuthenticationProvider(
        settings["ClientId"], settings["TenantId"], new PnPCoreAuthenticationX509CertificateOptions
        {
            AuthorityUri = new Uri("https://login.microsoftonline.us"),
            Certificate = X509Certificate2.CreateFromPemFile(settings["CertificateFile"]!, settings["KeyFile"]),
        });
    options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0";
    options.DisableTelemetry = true;
});
```

- By [Microsoft's list](https://learn.microsoft.com/entra/identity-platform/authentication-national-cloud), the address is `https://login.microsoftonline.us` for the US government, and
  `https://login.partner.microsoftonline.cn` for China. The app registration has to be made in the same cloud, in the portal that the list names.
- In the browser, it is `PnPCoreAuthenticationInteractiveOptions`, with a `RedirectUri` besides, and [for each of your users](#as-each-of-your-users) `PnPCoreAuthenticationOnBehalfOfOptions`.

If you have a tenant in one of these clouds, [please say how it went](https://github.com/jeppesc11/entity-framework-sharepoint/issues).

## In other ways

PnP.Core has more authentication providers, which your application can use in the same place. One is `ExternalAuthenticationProvider`, for a token that you get yourself.
[PnP.Core's list of samples](https://github.com/pnp/pnpcore/tree/dev/samples) has an example of it, and you can
[write a provider of your own](https://pnp.github.io/pnpcore/using-the-sdk/custom-authentication-provider.html).

An Azure Function with a managed identity needs no certificate. PnP.Core's sample
[Demo.AzFunction.ManagedIdentityV2](https://github.com/pnp/pnpcore/tree/dev/samples/Demo.AzFunction.ManagedIdentityV2) has a provider for that. Nobody has tried it with this library.

With `ExternalAuthenticationProvider` or a provider of your own, look at the address that the token is for, which PnP.Core gives you each time. If its `Host` is not your
tenant's, give none: throw an exception, and nothing is sent. The library sends a token to [whatever host a Site Role is bound to](sites.md#addresses-that-others-can-change).

If a sign-in of your own waits for a token with `.Result`, it blocks the thread, and the query that it is for cannot be cancelled until it goes on. `await` the token instead.

While the library sends a request, a sign-in of your own sees the invariant culture as `CultureInfo.CurrentCulture`, not the user's, and so do your HTTP handlers and loggers:
under some cultures PnP.Core would send a batch to a wrong address. If one of them writes a number or a date for the user, give it the culture. That goes for
what they start too, such as a log that writes in the background: it goes on in the invariant culture for as long as it runs. `CurrentUICulture`, the language of texts, stays the user's,
and the rest of your code keeps its culture.

## More settings

These go in `AddPnPCore`, next to the default authentication provider:

- `options.HttpRequests.UserAgent = "NONISV|Contoso|Sales/1.0"` tells Microsoft which application sends the requests, as
  [it asks for](https://learn.microsoft.com/sharepoint/dev/general-development/how-to-avoid-getting-throttled-or-blocked-in-sharepoint-online). Without it, PnP.Core gives a
  name that is the same for every application that uses it. So give each application in production a name of its own, and an app registration of its own too: SharePoint's limits
  are for each app registration, so applications that share one slow each other down.
- `options.DisableTelemetry = true` stops PnP.Core from sending usage data to its makers, which it does otherwise. That is the tenant's id, the computer's name, the operating system,
  PnP.Core's version and the kind of each call, such as that it reads a List, but nothing from a List. This library sends nothing to anybody, and the tool has PnP.Core's turned off.
  From PnP.Core 1.20 on it does nothing, since that sends no usage data, and the compiler warns that it is obsolete: leave it out then.
- `options.HttpRequests.Timeout = 600` gives each request 600 seconds instead of 100, for a job that is to wait longer [when SharePoint is busy](querying.md#when-sharepoint-is-busy).
  Do not set it to `-1`, which is no limit at all: a request that hangs would never end.

## In a trimmed application

The library does not support trimming, and neither does PnP.Core. They find your List Context, your Entities and their properties while the application runs, and
`PublishTrimmed` takes out what .NET does not see used. A property that you set but never read can go too, and a save then leaves out its column without an error.

If you trim your application all the same, put these two settings in its project. They keep your own code and the library whole, and let PnP.Core read SharePoint's answers:

```xml
<PropertyGroup>
  <TrimMode>partial</TrimMode>
  <JsonSerializerIsReflectionEnabledByDefault>true</JsonSerializerIsReflectionEnabledByDefault>
</PropertyGroup>
```

.NET warns at the constructor of your List Context and where you call `AddListContext`, with the settings too. Native AOT, `PublishAot`, is not supported.

## Which permission

These are SharePoint's own permissions, not Microsoft Graph's:

| To | Delegated | Application |
|---|---|---|
| Scaffold and query | `AllSites.Read` | `Sites.Read.All`, or `Sites.Selected` for the Sites you choose |
| Save | `AllSites.Write` | `Sites.ReadWrite.All`, or `Sites.Selected` for the Sites you choose |

With a delegated permission, the user who signs in needs access to the Site as well. With `Sites.Selected`, the app has access to no Site until it is given it, one Site at
a time, [with a command](#with-a-certificate).

**Not all of this is tested.** The table goes by [PnP PowerShell's guide to permissions](https://pnp.github.io/powershell/articles/determinepermissions.html), which says what PnP PowerShell needs for the same. What has been tried here, on a real tenant and from
Windows, is signing in to the tool in the browser, and signing in with a certificate for an app that has full control of every Site. The commands that give an app
`Sites.Selected` and a Site go by PnP PowerShell's documentation too. If a smaller permission turns out not
to be enough, [please say so](https://github.com/jeppesc11/entity-framework-sharepoint/issues).

## What the tool keeps

Nothing. It only reads from SharePoint, takes no password or client secret, and keeps no token when it ends.
