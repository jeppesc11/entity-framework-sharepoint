namespace SharePoint.Lists.Scaffolding;

/// <summary>A Site to scaffold, and which of its Lists.</summary>
/// <param name="SiteRole">The Site Role it fills in the generated model, e.g. <c>CustomerSite</c>.</param>
/// <param name="Url">The Site's absolute URL, with https only, since every request to it carries the access token.</param>
/// <param name="Lists">The Lists to scaffold; empty for every visible List that is not a document library.</param>
public sealed record RequestedSite(string SiteRole, Uri Url, IReadOnlyList<RequestedList> Lists)
{
    private readonly bool _everyVisibleList;

    /// <summary>
    /// Whether every visible List that is not a document library is scaffolded, besides <see cref="Lists"/>, which may then add
    /// hidden ones, and name the Entity of any. Always so if <see cref="Lists"/> is empty.
    /// </summary>
    public bool EveryVisibleList
    {
        get => _everyVisibleList || Lists.Count == 0;
        init => _everyVisibleList = value;
    }
}

/// <summary>A List to scaffold.</summary>
/// <param name="Url">
/// The List's web-relative URL, e.g. <c>Lists/Orders</c>, in any casing. It may be percent-encoded, as the browser gives it. So a <c>%</c> that is part of the URL itself, with the code of a
/// character after it, is written <c>%25</c>.
/// </param>
/// <param name="EntityName">The name of its Entity; <c>null</c> to name it after the last part of the URL.</param>
public sealed record RequestedList(string Url, string? EntityName = null);
