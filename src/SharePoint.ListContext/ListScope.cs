namespace SharePoint.Lists;

/// <summary>What a query on a List returns. Either way it looks in every folder of the List.</summary>
/// <remarks>
/// These are the two of SharePoint's view scopes that look in every folder: <c>Recursive</c> and <c>RecursiveAll</c>. The other
/// two, <c>FilesOnly</c> and the default, read only the root of the List and leave out the items in folders without an error, so
/// the library does not offer them.
/// </remarks>
public enum ListScope
{
    /// <summary>
    /// The items, wherever in the List they lie, but no folders: what a query returns unless the model says otherwise.
    /// SharePoint calls it <c>Recursive</c>, and counts document sets among the items (verified on a tenant), though they are folders too.
    /// </summary>
    Items,

    /// <summary>
    /// The items, wherever in the List they lie, and the folders themselves. SharePoint calls it <c>RecursiveAll</c>. A folder looks like any item:
    /// map <c>ContentTypeId</c>, which starts with <c>0x0120</c> for a folder, and with <c>0x0120D520</c> for a document set, to tell them apart.
    /// </summary>
    ItemsAndFolders,
}
