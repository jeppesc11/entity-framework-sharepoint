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

    /// <summary>The change as a noun, e.g. <c>a Recycle and a permanent Delete</c>.</summary>
    public static string Noun(this ChangeKind kind) =>
        kind switch
        {
            ChangeKind.Delete => "permanent Delete",
            ChangeKind.Add or ChangeKind.Update or ChangeKind.Recycle => kind.ToString(),
            _ => throw Unknown(kind),
        };

    private static InvalidOperationException Unknown(ChangeKind kind) => new($"Unknown kind of change: {kind}.");
}
