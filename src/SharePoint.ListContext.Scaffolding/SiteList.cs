namespace SharePoint.Lists.Scaffolding;

/// <summary>A List as its Site lists it, before its columns are read.</summary>
/// <param name="Id">The List's id, unique within its Site only: Sites made from the same template share the ids of its Lists.</param>
/// <param name="Url">The List's web-relative URL as SharePoint spells it, e.g. <c>Lists/Orders</c>.</param>
internal sealed record SiteList(Guid Id, string Url)
{
    /// <summary>Whether the List is hidden from the Site's contents.</summary>
    public bool Hidden { get; init; }

    /// <summary>Whether the List is one SharePoint keeps for itself, e.g. the Site's pages or a gallery.</summary>
    public bool IsSystem { get; init; }

    /// <summary>Whether it is a document library, which the scaffolding does not support.</summary>
    public bool IsDocumentLibrary { get; init; }
}
