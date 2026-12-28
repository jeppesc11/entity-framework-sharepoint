using System.Text.RegularExpressions;

namespace SharePoint.Lists.Tool;

/// <summary>Signing in as a user, in the browser.</summary>
/// <param name="TenantId">The tenant's id or domain.</param>
/// <param name="ClientId">The app registration's client id.</param>
internal sealed partial record BrowserSignIn(string TenantId, string ClientId) : SignIn(TenantId, ClientId)
{
    /// <summary>Where the browser returns to.</summary>
    public const string RedirectUriNeeded = "the redirect URI http://localhost on the platform 'Mobile and desktop applications'";

    /// <summary>What lets the tool read what the user can read.</summary>
    public const string PermissionNeeded =
        $"the delegated SharePoint permission {Permission}, accepted by you or by an administrator of the tenant";

    /// <summary>Said where the command for an app registration is: whoever makes one for the tool may well use it for their application too.</summary>
    public const string NeededToSave = $"An application that saves needs AllSites.Write instead of {Permission}.";

    /// <summary>
    /// What the app registration needs, said wherever a sign-in goes wrong: Microsoft Entra ID's error codes may change, so
    /// they are printed, never read.
    /// </summary>
    public const string AppRegistrationNeeds = $"The app registration needs {RedirectUriNeeded}, and {PermissionNeeded}.";

    /// <summary>
    /// The environment variables that may hold the client id, the first that does deciding. They are PnP PowerShell's, so an app
    /// registration set up for that serves the tool too.
    /// </summary>
    /// <remarks>
    /// PnP PowerShell falls back on AZURE_CLIENT_ID. The tool does not: the Azure SDK reads that for the identity an application
    /// runs as, which nobody signs in with in a browser.
    /// </remarks>
    public static readonly IReadOnlyList<string> ClientIdVariables = ["ENTRAID_APP_ID", "ENTRAID_CLIENT_ID"];

    /// <summary>
    /// What Microsoft's documentation gives for reading with SharePoint's REST API, and the lowest by PnP PowerShell's.
    /// Not yet verified on a tenant.
    /// </summary>
    private const string Permission = "AllSites.Read";

    /// <summary>
    /// The PnP PowerShell command that makes an app registration as <see cref="AppRegistrationNeeds"/> says, and prints its client id.
    /// </summary>
    /// <remarks>
    /// Taken from its source in PnP PowerShell 3.5.0. It names the permission because the command asks for full control of every
    /// Site, and more, when none is named.
    /// </remarks>
    /// <param name="tenant">The tenant's id or domain.</param>
    public static string RegisterAppCommand(string tenant) =>
        $"Register-PnPEntraIDAppForInteractiveLogin -ApplicationName \"SharePoint.ListContext\" -Tenant {tenant} -SharePointDelegatePermissions {Permission}";

    /// <summary>The client id to sign in with where none is given; <c>null</c> if no environment variable holds one.</summary>
    /// <param name="environment">Reads an environment variable: <c>null</c> for one that is not set.</param>
    public static string? DefaultClientId(Func<string, string?> environment) =>
        ClientIdVariables.Select(environment).FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));

    /// <summary>
    /// The tenant to sign in to where none is given: <c>contoso.onmicrosoft.com</c> for Sites on <c>contoso.sharepoint.com</c>, which
    /// PnP PowerShell goes by too (verified on a tenant). <c>null</c> if the addresses do not all tell the same one, or are of another
    /// cloud than Microsoft's public one.
    /// </summary>
    public static string? DefaultTenant(IEnumerable<Uri> sites)
    {
        var names = sites.Select(site => TenantAddress().Match(site.Host).Groups["tenant"].Value).Distinct().ToList();
        return names is [{ Length: > 0 } name] ? $"{name}.onmicrosoft.com" : null;
    }

    /// <summary>The address of a tenant's Sites, of its users' OneDrive (<c>-my</c>) or of its administration (<c>-admin</c>).</summary>
    [GeneratedRegex(@"^(?<tenant>[^.]+?)(-my|-admin)?\.sharepoint\.com$")]
    private static partial Regex TenantAddress();
}
