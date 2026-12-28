namespace SharePoint.Lists;

/// <summary>
/// An item that a lookup column points at: its id, and what the lookup shows of it. It is for a lookup that the model has no Relationship for, such as one to a List that is not
/// scaffolded. It is also for a Person column, of which it has the user id and the name. A property that holds one is <c>null</c> where the column is empty; for a column with several
/// values it holds a list, such as an <see cref="IReadOnlyList{T}"/>. Either is only read: a save writes a lookup through the id property of its Relationship, and a person through
/// an <c>int?</c> with the user id.
/// </summary>
/// <param name="LookupId">The item's id, or the user id of a person.</param>
/// <param name="LookupValue">What the lookup shows, mostly the item's title, or a person's name; <c>null</c> for nothing, as where the item is deleted or in the recycle bin.</param>
public sealed record LookupItemValue(int LookupId, string? LookupValue = null);
