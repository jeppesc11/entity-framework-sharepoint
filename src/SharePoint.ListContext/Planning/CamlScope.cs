using System.Xml.Linq;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Which folders of a List a view reads. Without a <c>Scope</c> SharePoint reads only the List's root, leaves out the items
/// in folders without a word, and returns the root's folders as items (verified on a tenant), so every view
/// carries one.
/// </summary>
internal static class CamlScope
{
    /// <summary>The items at every level, without the folders: what a query on a List promises.</summary>
    public static XAttribute Items => new("Scope", "Recursive");

    /// <summary>
    /// The items at every level and the folders too: for an Entity of <see cref="ListScope.ItemsAndFolders"/>, and wherever a lookup is
    /// followed, since a lookup can point at a folder.
    /// </summary>
    public static XAttribute ItemsAndFolders => new("Scope", "RecursiveAll");

    /// <summary>What a query on an Entity's own List reads.</summary>
    public static XAttribute Of(Modeling.EntityModel entity) => entity.Scope is ListScope.ItemsAndFolders ? ItemsAndFolders : Items;
}
