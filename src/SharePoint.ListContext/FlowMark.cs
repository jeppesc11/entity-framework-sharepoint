namespace SharePoint.Lists;

/// <summary>
/// Something that the library does, marked in the async flow that does it, so that code further in finds out without being told, such as an HTTP handler that PnP.Core calls.
/// </summary>
/// <remarks>
/// It ends wherever it has flowed to, and not only where it began: what the application starts in the meantime, such as a log that writes in the background, goes on in the same flow, and may
/// do so long after it. While it lasts it says nothing of whose code runs. The application's does too, such as a sign-in and a logger.
/// </remarks>
/// <typeparam name="TSelf">The type that derives from it. Each has a mark of its own.</typeparam>
internal abstract class FlowMark<TSelf>
    where TSelf : FlowMark<TSelf>
{
    private static readonly AsyncLocal<TSelf?> Latest = new();

    private volatile bool _hasEnded;

    /// <summary>What this async flow is part of, if that has not ended.</summary>
    public static TSelf? Current => Latest.Value is { _hasEnded: false } mark ? mark : null;

    protected bool HasEnded => _hasEnded;

    /// <summary>Marks the rest of the calling async flow as part of it.</summary>
    protected void Mark() => Latest.Value = (TSelf)this;

    /// <summary>Marks the rest of the calling async flow as part of none.</summary>
    protected static void MarkNone() => Latest.Value = null;

    protected void End() => _hasEnded = true;
}
