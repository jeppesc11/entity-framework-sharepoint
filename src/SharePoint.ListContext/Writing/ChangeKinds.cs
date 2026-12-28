namespace SharePoint.Lists.Writing;

/// <summary>What each kind of change is called in messages.</summary>
internal static class ChangeKinds
{
    /// <summary>The change as a verb, e.g. <c>Cannot permanently delete Note item 3</c>.</summary>
    public static string Verb(this ChangeKind kind) =>
        kind switch
        {
            ChangeKind.Add => "add",
            ChangeKind.Update => "update",
            ChangeKind.Recycle => "recycle",
            ChangeKind.Delete => "permanently delete",
            _ => throw Unknown(kind),
        };

    /// <summary>The change as a noun, e.g. <c>refuse the permanent Delete</c>.</summary>
    public static string Noun(this ChangeKind kind) =>
        kind switch
        {
            ChangeKind.Delete => "permanent Delete",
            ChangeKind.Add or ChangeKind.Update or ChangeKind.Recycle => kind.ToString(),
            _ => throw Unknown(kind),
        };

    /// <summary>A change in a list of several, e.g. <c>Update of Note item 3 to List Lists/Notes</c>. What comes after it is its reader's to say.</summary>
    /// <param name="kind">What the change does.</param>
    /// <param name="entity">What the Entity is called.</param>
    /// <param name="itemId">The id of the item; <c>null</c> for one that has none yet.</param>
    /// <param name="list">The List.</param>
    public static string Line(this ChangeKind kind, string entity, int? itemId, string list) =>
        $"{kind} of {entity}{(itemId is { } id ? $" item {id}" : "")} to List {list}";

    private static InvalidOperationException Unknown(ChangeKind kind) => new($"Unknown kind of change: {kind}.");
}
