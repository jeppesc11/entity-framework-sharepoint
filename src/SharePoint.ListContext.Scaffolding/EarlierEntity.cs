namespace SharePoint.Lists.Scaffolding;

/// <summary>An Entity in the files that were generated earlier.</summary>
/// <param name="ContextName">The name of the List Context that maps it.</param>
/// <param name="Name">The class's name.</param>
/// <param name="SetName">The name of its <c>ListSet</c> property on the List Context.</param>
/// <param name="SiteRole">The Site Role its List is in.</param>
/// <param name="ListUrl">The web-relative URL of its List, as the List Context has it.</param>
/// <param name="Properties">What its properties stand for.</param>
internal sealed record EarlierEntity(
    string ContextName, string Name, string SetName, string SiteRole, string ListUrl, IReadOnlyList<EarlierProperty> Properties)
{
    /// <summary>Whether it is the Entity of this List. SharePoint tells no casings apart in a URL, nor does configuration in a Site Role. Version 0.1.1 wrote every URL as it is.</summary>
    public bool IsOf(SelectedList list) =>
        SiteRole.Equals(list.SiteRole, StringComparison.OrdinalIgnoreCase) &&
        (ListUrl.Equals(ListContextFile.AddressOf(list.Schema.Url), StringComparison.OrdinalIgnoreCase) || ListUrl.Equals(list.Schema.Url, StringComparison.OrdinalIgnoreCase));
}

/// <summary>A property of an <see cref="EarlierEntity"/>.</summary>
/// <param name="Name">The property's name.</param>
/// <param name="Column">The internal name of its column.</param>
/// <param name="HoldsIds">Whether it is the property next to a navigation that holds the lookup's id or ids.</param>
internal sealed record EarlierProperty(string Name, string Column, bool HoldsIds);
