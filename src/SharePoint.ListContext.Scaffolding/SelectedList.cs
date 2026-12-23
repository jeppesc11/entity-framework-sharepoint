namespace SharePoint.Lists.Scaffolding;

/// <summary>A List to generate code for: its schema as it was read from SharePoint, and what the developer asked for.</summary>
/// <param name="SiteRole">The Site Role its Site fills. Together with it, the List's id is unique.</param>
/// <param name="Site">The Site it was read from.</param>
/// <param name="Schema">The List as it was read.</param>
internal sealed record SelectedList(string SiteRole, Uri Site, ListSchema Schema)
{
    /// <summary>The name asked for the List's Entity; <c>null</c> to name it after the last part of its URL.</summary>
    public string? EntityName { get; init; }

    /// <summary>Whether every visible List of its Site was asked for, which advice on naming another one must keep.</summary>
    public bool EveryVisibleList { get; init; }

    /// <summary>
    /// Every List of its Site, scaffolded or not, so that a warning can name the one a lookup column points at; empty if unknown.
    /// </summary>
    public IReadOnlyList<SiteList> SiteLists { get; init; } = [];

    /// <summary>
    /// Whether a lookup column of this List points at another. By Site Role too: a List's id is unique within its Site only, and the library
    /// follows a lookup within one Site Role.
    /// </summary>
    public bool PointsAt(SelectedList other, ColumnSchema lookup) => other.SiteRole == SiteRole && other.Schema.Id == lookup.LookupList;
}
