using System.Text.Encodings.Web;
using System.Text.Json;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.Tool;

/// <summary>
/// What the developer adds to their configuration when they had the Sites left out of the List Context: the code then names none, and
/// configuration binds each Site Role to its Site.
/// </summary>
internal static class ConfigurationSection
{
    private static readonly JsonSerializerOptions Readable = new() { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    /// <summary>How to bind the Site Roles to the Sites the Lists were scaffolded from.</summary>
    public static string Instructions(string contextName, IEnumerable<RequestedSite> sites)
    {
        var siteRoles = new { SiteRoles = sites.ToDictionary(s => s.SiteRole, s => s.Url.AbsoluteUri) };
        return $"""

            Add the Sites to your configuration, e.g. appsettings.json:

            "{contextName}": {JsonSerializer.Serialize(siteRoles, Readable)}

            Register the List Context with it:

            services.AddListContext<{contextName}>(configuration.GetSection("{contextName}"));

            A Site Role filled by another Site each time is left out of it, and bound when the List Context is created.
            """;
    }
}
