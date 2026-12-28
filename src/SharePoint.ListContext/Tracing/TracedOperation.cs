using System.Diagnostics;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tracing;

/// <summary>
/// The activity of one query or one save, of the source <c>SharePoint.ListContext</c>: .NET's own trace of an HTTP request does not say which List it was for. The names of its tags are
/// OpenTelemetry's where it has one that fits, and begin with <c>sharepoint.</c> elsewhere. None has a value that is saved or filtered on, so of an exception there is the type, and not the
/// message, which may quote one.
/// </summary>
internal sealed class TracedOperation
{
    private static readonly ActivitySource Source = new("SharePoint.ListContext");
    private static readonly AsyncLocal<TracedOperation?> Latest = new();

    private readonly Activity _activity;
    private readonly ThrottledTime _throttled = new();

    private TracedOperation(Activity activity) => _activity = activity;

    /// <summary>Whether anybody has turned the activities on. If not, there is nothing to work out for them.</summary>
    public static bool IsListenedTo => Source.HasListeners();

    /// <summary>How long the requests of the query or save that this async flow is part of wait because of throttling; <c>null</c> if it is part of none that is traced.</summary>
    public static ThrottledTime? ThrottledInFlow => Latest.Value?._throttled;

    /// <summary>Begins one, and marks the rest of the calling async flow as part of it. Only an async method may call it: .NET gives whoever called that their own activity back.</summary>
    /// <param name="operation">What it is, such as <c>query</c>.</param>
    /// <param name="target">What it is done to, by which its name tells it from others.</param>
    /// <param name="tags">What is known of it already, by which an application may choose what to trace.</param>
    /// <returns>The operation; <c>null</c> if nobody wants to know of it.</returns>
    public static TracedOperation? Start(string operation, string target, IEnumerable<KeyValuePair<string, object?>> tags)
    {
        KeyValuePair<string, object?>[] all = [new("db.system.name", "sharepoint"), new("db.operation.name", operation), .. tags];
        if (Source.StartActivity($"{operation} {target}", ActivityKind.Client, parentContext: default, all) is not { } activity)
        {
            return null;
        }

        var started = new TracedOperation(activity);
        started.Resume();
        return started;
    }

    /// <summary>Marks the rest of the calling async flow as part of it once more, after its caller has done something else. As with <see cref="Start"/>, only an async method may call it.</summary>
    public void Resume()
    {
        Activity.Current = _activity;
        Latest.Value = this;
    }

    public void Tell(string tag, object? value) => _activity.SetTag(tag, value);

    /// <summary>It has failed.</summary>
    public void Failed(Exception error)
    {
        _activity.SetStatus(ActivityStatusCode.Error);
        Tell("error.type", error.GetType().FullName);
        if (SharePointAnswer.In(error) is { } answer)
        {
            Tell("db.response.status_code", answer.Status?.ToString(null, null));
            Tell("sharepoint.request_id", answer.RequestId);
        }
    }

    /// <summary>Ends it.</summary>
    /// <param name="outcome">What came of it, in the words of the log.</param>
    /// <param name="requests">How many requests it took, as the log counts them.</param>
    public void End(string outcome, int requests)
    {
        Tell("sharepoint.outcome", outcome);
        Tell("sharepoint.requests", requests);
        Tell("sharepoint.throttled_ms", (long)_throttled.Total.TotalMilliseconds);
        _activity.Stop();
    }
}
