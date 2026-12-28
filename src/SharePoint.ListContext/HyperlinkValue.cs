namespace SharePoint.Lists;

/// <summary>
/// What a hyperlink column holds: an address, and the text shown for it. A property that holds one is <c>null</c> where the column is empty, and a save empties the column where
/// the property is <c>null</c>.
/// </summary>
/// <param name="Url">The address, an absolute one: SharePoint refuses any other.</param>
/// <param name="Description">The text. Without one, SharePoint takes the address for it, and that is what is read then.</param>
public sealed record HyperlinkValue(string Url, string? Description = null);
