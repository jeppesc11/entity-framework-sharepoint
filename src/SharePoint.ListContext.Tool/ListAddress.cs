using System.Text.RegularExpressions;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.Tool;

/// <summary>
/// The address of a List, copied from the browser, in a <c>--list</c>, which takes the List's URL on its Site. The tool says what to write instead, and does not take the
/// address as it is: that often ends in something like <c>?env=WebViewList</c>, and what follows the last <c>=</c> of a <c>--list</c> names the Entity.
/// </summary>
internal static partial class ListAddress
{
    /// <summary>What to say of a <c>--list</c> that gives an address; <c>null</c> for one that can be a List's URL on its Site.</summary>
    /// <param name="value">The <c>--list</c>.</param>
    /// <param name="sites">The Sites that the command gives.</param>
    public static string? ProblemIn(string value, IReadOnlyList<RequestedSite> sites)
    {
        var parts = Parts().Match(value).Groups;
        if (!IsAddress(parts))
        {
            return null;
        }

        if (parts["library"].Success)
        {
            return $"--list {value} is the address of a document library, which cannot be scaffolded.";
        }

        var possible = SitesOf(parts, sites);
        if (possible.Count == 0)
        {
            return $"--list {value} is not the address of a List on any Site that --site gives: {string.Join(", ", sites.Select(s => s.Url))}. " +
                "Give its Site with a --site of its own, and the List by its URL there, e.g. --list CustomerSite:Lists/Orders=Order.";
        }

        // Every part of a query has a '=' of its own. A name comes after one more.
        var name = parts["query"].Value.Split('&', '#')[^1].Split('=') is [_, _, .., var last] ? last : parts["name"].Value;
        var list = $"{ListSelection.UrlToPaste(Uri.UnescapeDataString(parts["list"].Value))}{(name.Length == 0 ? "" : $"={name}")}";
        var asked = possible.Where(s => s.SiteRole == parts["siteRole"].Value).ToList();
        var instead = (asked.Count > 0 ? asked : possible).Select(s => Option($"{(sites.Count > 1 ? $"{s.SiteRole}:" : "")}{list}"));
        return $"--list {value} is not a List's URL on its Site. Write {string.Join(" or ", instead)} instead.";
    }

    /// <summary>The option as it can be pasted. What a shell reads as its own between quotes too is in no Site Role, and percent-encoded in the List's URL.</summary>
    private static string Option(string value) => ReadByShells().IsMatch(value) ? $"--list \"{value}\"" : $"--list {value}";

    [GeneratedRegex(@"[^\p{L}\p{Nd}/:_.=%-]")]
    private static partial Regex ReadByShells();

    /// <summary>The Sites that an address can be on: every one, if it does not say where the Site is.</summary>
    private static IReadOnlyList<RequestedSite> SitesOf(GroupCollection parts, IReadOnlyList<RequestedSite> sites)
    {
        var isWhole = parts["whole"].Success;
        if (!isWhole && !parts["site"].Success)
        {
            return sites;
        }

        var address = Uri.UnescapeDataString(parts["site"].Value);
        return sites.Where(IsThere).ToList();

        bool IsThere(RequestedSite site)
        {
            var path = Uri.UnescapeDataString(site.Url.AbsolutePath).Trim('/');
            return address.Equals($"{site.Url.Authority}/{path}".TrimEnd('/'), StringComparison.OrdinalIgnoreCase) ||
                (!isWhole && address.Equals(path, StringComparison.OrdinalIgnoreCase));
        }
    }

    /// <summary>
    /// Whether there is more than a List's URL on its Site: a page, or where the Site is. A path alone tells that if it begins at the root, or goes on to a folder of
    /// Lists, with which a List's URL on its Site begins.
    /// </summary>
    private static bool IsAddress(GroupCollection parts) =>
        parts["whole"].Success || parts["page"].Success || parts["query"].Success ||
        (parts["site"].Success && (parts["root"].Success || parts["folder"].Success));

    /// <summary>
    /// <c>[Role:]address[=Name]</c>. A Site's Lists are in its folder <c>Lists</c>, SharePoint's own in <c>_catalogs</c>, and those that were made so right on the Site.
    /// Each has its pages in its own folder, but a document library has them in <c>Forms</c>. The pages in <c>SitePages</c> and <c>_layouts</c> are no List's: what they
    /// show, their address does not tell.
    /// </summary>
    [GeneratedRegex(
        """
        ^((?<siteRole>[^:?]*):(?!//))?
        ((?<whole>https?://)|(?<root>/+))?
        ((?<site>[^?]+?)/+)??
        (?<list>(?<folder>(Lists|_catalogs)/)?(?!(SitePages|_layouts)/)[^/?]+?)
        ((?<library>/Forms)?(?<page>/[^/?]+\.aspx))?/*
        (=(?<name>[^=/]*)|(\?|(?<=\.aspx)\#)(?<query>.*))?$
        """,
        RegexOptions.IgnoreCase | RegexOptions.ExplicitCapture | RegexOptions.IgnorePatternWhitespace | RegexOptions.CultureInvariant)]
    private static partial Regex Parts();
}
