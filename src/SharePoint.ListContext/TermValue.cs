namespace SharePoint.Lists;

/// <summary>
/// What a managed metadata column holds: a term, by its id in the term store, and its label. A property that holds one is <c>null</c> where the column is empty, and a save empties
/// the column where the property is <c>null</c>. For a column with several terms it holds a list, such as an <see cref="IReadOnlyList{T}"/>, which is read but not saved.
/// </summary>
/// <param name="TermId">The term's id. A save goes by this alone.</param>
/// <param name="Label">The term's label. A save needs none: SharePoint takes the one that the term has, whatever this says.</param>
public sealed record TermValue(Guid TermId, string? Label = null);
