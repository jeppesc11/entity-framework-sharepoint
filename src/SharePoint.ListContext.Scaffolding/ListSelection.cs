using System.Text.RegularExpressions;

namespace SharePoint.Lists.Scaffolding;

/// <summary>Chooses which Lists of which Sites to scaffold, and reads them.</summary>
internal static partial class ListSelection
{
    /// <summary>Reads the Lists asked for: first which Lists every Site has, then the columns of those chosen.</summary>
    /// <param name="reader">Reads from SharePoint.</param>
    /// <param name="sites">The Sites, and which of their Lists.</param>
    /// <param name="cancellationToken">Cancels the read between requests.</param>
    /// <returns>
    /// The Lists, Site by Site: those named, in that order, or by URL where every visible one was asked for; and a warning, one
    /// sentence each, about those left out where every visible one was.
    /// </returns>
    /// <exception cref="ScaffoldingException">Sites or Lists cannot be scaffolded; it names every one found.</exception>
    public static async Task<(IReadOnlyList<SelectedList> Lists, IReadOnlyList<string> Warnings)> ReadAsync(
        ISchemaReader reader, IReadOnlyList<RequestedSite> sites, CancellationToken cancellationToken)
    {
        var problems = new List<string>();
        var warnings = new List<string>();
        var chosen = new List<(RequestedSite Site, IReadOnlyList<SiteList> Existing, List<(SiteList List, string? EntityName)> Lists)>();
        foreach (var site in sites)
        {
            await CollectAsync(problems, async () =>
            {
                var existing = await reader.FindListsAsync(site.Url, cancellationToken).ConfigureAwait(false);
                var named = Named(site, existing, problems);
                chosen.Add((site, existing, site.EveryVisibleList ? WithVisible(site, named, existing, problems, warnings) : named));
            }).ConfigureAwait(false);
        }

        ThrowIfAny(problems);
        var read = new List<SelectedList>();
        foreach (var (site, existing, lists) in chosen)
        {
            await CollectAsync(problems, async () =>
            {
                var schemas = await reader.ReadListsAsync(site.Url, lists.Select(l => l.List).ToList(), cancellationToken).ConfigureAwait(false);
                read.AddRange(schemas.Zip(lists, (schema, list) => new SelectedList(site.SiteRole, site.Url, schema)
                {
                    EntityName = list.EntityName,
                    SiteLists = existing,
                    EveryVisibleList = site.EveryVisibleList,
                }));
            }).ConfigureAwait(false);
        }

        ThrowIfAny(problems);
        return (read, warnings);
    }

    /// <summary>
    /// The options that add a List to those scaffolded. Where every visible List was, one <c>--list</c> alone would leave the
    /// others out, so they are asked for too.
    /// </summary>
    public static string OptionToAdd(string siteRole, SiteList list, bool everyVisibleList) =>
        $"{(everyVisibleList ? $"--list \"{siteRole}:*\" " : "")}--list \"{siteRole}:{UrlToPaste(list.Url)}\"";

    /// <summary>
    /// A List's URL for a <c>--list</c> that is printed to be pasted. Everything is percent-encoded that a shell may read as its own, also between quotes, and the
    /// <c>=</c>, after which the option has a name; and so is the <c>%</c>, since <see cref="Named"/> decodes the URL before it looks for the List.
    /// </summary>
    public static string UrlToPaste(string url) => NotPlain().Replace(url, text => Uri.EscapeDataString(text.Value));

    [GeneratedRegex(@"[^\p{L}\p{Nd} /_.-]+")]
    private static partial Regex NotPlain();

    /// <summary>The Lists named; what is wrong with the others is added to <paramref name="problems"/>.</summary>
    private static List<(SiteList List, string? EntityName)> Named(
        RequestedSite site, IReadOnlyList<SiteList> existing, List<string> problems)
    {
        var named = new List<(SiteList List, string? EntityName)>();
        foreach (var (url, entityName) in site.Lists)
        {
            // A URL copied from the browser is percent-encoded, and so is one that UrlToPaste wrote. That is tried first: where one List is called what the encoded address of another
            // is, that is the other's, as it is for the library.
            var found = existing.FirstOrDefault(l => IsAt(l, Uri.UnescapeDataString(url))) ?? existing.FirstOrDefault(l => IsAt(l, url));
            if (found is null)
            {
                problems.Add($"List {url} on Site {site.Url} was not found, or you have no access to it.");
            }
            else if (found.IsDocumentLibrary)
            {
                problems.Add($"List {found.Url} on Site {site.Url} is a document library, which cannot be scaffolded.");
            }
            else if (named.Exists(n => n.List.Id == found.Id))
            {
                problems.Add($"List {found.Url} on Site {site.Url} is named by more than one --list.");
            }
            else
            {
                named.Add((found, entityName));
            }
        }

        return named;

        static bool IsAt(SiteList list, string url) => string.Equals(list.Url, url.Trim('/'), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// The Lists named, and every other List users see that is not a document library, by URL, so that the same Lists give the
    /// same files. The calendar SharePoint puts on every new Site is one of them: nothing tells it from one a user made
    /// (verified on a tenant).
    /// </summary>
    private static List<(SiteList List, string? EntityName)> WithVisible(
        RequestedSite site, List<(SiteList List, string? EntityName)> named, IReadOnlyList<SiteList> existing, List<string> problems, List<string> warnings)
    {
        var entityNames = named.ToDictionary(n => n.List.Id, n => n.EntityName);
        var all = existing.OrderBy(l => l.Url, StringComparer.Ordinal).ToList();
        var visible = all.Where(l => (!l.Hidden && !l.IsSystem) || entityNames.ContainsKey(l.Id)).ToList();
        var lists = visible.Where(l => !l.IsDocumentLibrary).ToList();
        if (lists.Count == 0 && site.Lists.Count == 0)
        {
            problems.Add($"Site {site.Url} has no List to scaffold.");
        }

        if (visible.Count > lists.Count)
        {
            warnings.Add($"Site Role {site.SiteRole}: these document libraries are left out, since they cannot be scaffolded: {UrlsOf(visible.Except(lists))}.");
        }

        var hidden = all.Except(visible).ToList();
        if (hidden.Count > 0)
        {
            var advice = hidden.Find(l => !l.IsDocumentLibrary) is { } example
                ? $" Name one to scaffold it too, unless it is a document library, e.g. with {OptionToAdd(site.SiteRole, example, everyVisibleList: true)}."
                : "";
            warnings.Add($"Site Role {site.SiteRole}: these hidden and system Lists are left out: {UrlsOf(hidden)}.{advice}");
        }

        return lists.Select(l => (l, entityNames.GetValueOrDefault(l.Id))).ToList();

        static string UrlsOf(IEnumerable<SiteList> lists) => string.Join(", ", lists.Select(l => l.Url));
    }

    /// <summary>Goes on after a Site that fails, so that one run finds every problem.</summary>
    private static async Task CollectAsync(List<string> problems, Func<Task> read)
    {
        try
        {
            await read().ConfigureAwait(false);
        }
        catch (ScaffoldingException error)
        {
            problems.AddRange(error.Problems);
        }
    }

    private static void ThrowIfAny(List<string> problems)
    {
        if (problems.Count > 0)
        {
            throw new ScaffoldingException(problems);
        }
    }
}
