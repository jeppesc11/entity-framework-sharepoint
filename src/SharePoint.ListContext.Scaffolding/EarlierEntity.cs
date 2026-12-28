namespace SharePoint.Lists.Scaffolding;

/// <summary>An Entity in the files that were generated earlier.</summary>
/// <param name="ContextName">The name of the List Context that maps it.</param>
/// <param name="Name">The class's name.</param>
/// <param name="SetName">The name of its <c>ListSet</c> property on the List Context.</param>
/// <param name="SiteRole">The Site Role its List is in.</param>
/// <param name="Site">The Site that the List Context binds the Site Role to; <c>null</c> if it leaves that to the application.</param>
/// <param name="ListUrl">The web-relative URL of its List, as the List Context has it.</param>
/// <param name="Properties">What its properties stand for.</param>
internal sealed record EarlierEntity(
    string ContextName, string Name, string SetName, string SiteRole, string? Site, string ListUrl, IReadOnlyList<EarlierProperty> Properties)
{
    /// <summary>
    /// Whether no Site has its Site Role any more. The same Site under another Site Role is then that one renamed. As long as a Site has it, that is the one: a Site Role is what the
    /// model calls a Site, whichever it is bound to.
    /// </summary>
    public bool IsSiteRoleGone { get; init; }

    /// <summary>Whether it is the Entity of this List. SharePoint tells no casings apart in a URL, nor does configuration in a Site Role. Version 0.1.1 wrote every URL as it is.</summary>
    public bool IsOf(SelectedList list) =>
        (IsSiteRoleGone ? IsOn(list.Site) : SiteRole.Equals(list.SiteRole, StringComparison.OrdinalIgnoreCase)) &&
        (ListUrl.Equals(ListContextFile.AddressOf(list.Schema.Url), StringComparison.OrdinalIgnoreCase) || ListUrl.Equals(list.Schema.Url, StringComparison.OrdinalIgnoreCase));

    /// <summary>Whether it stands for the same List as the Entity of another List Context.</summary>
    public bool IsOfTheListOf(EarlierEntity other) =>
        SiteRole.Equals(other.SiteRole, StringComparison.OrdinalIgnoreCase) && ListUrl.Equals(other.ListUrl, StringComparison.OrdinalIgnoreCase);

    /// <summary>Whether the List Context binds its Site Role to this Site.</summary>
    public bool IsOn(Uri site) => Site is not null && Site.TrimEnd('/').Equals(site.AbsoluteUri.TrimEnd('/'), StringComparison.OrdinalIgnoreCase);
}

/// <summary>A property of an <see cref="EarlierEntity"/>.</summary>
/// <param name="Name">The property's name.</param>
/// <param name="Column">The internal name of its column.</param>
/// <param name="HoldsIds">Whether it is the property next to a navigation that holds the lookup's id or ids.</param>
internal sealed record EarlierProperty(string Name, string Column, bool HoldsIds);
