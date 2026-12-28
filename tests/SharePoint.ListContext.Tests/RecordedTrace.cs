using System.Diagnostics;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The activities of the library that end within one of the caller's, as an application gets them that has turned them on. Every test in the process that has a caller listens at the same time,
/// so it keeps only what belongs to its own.
/// </summary>
internal sealed class RecordedTrace : IDisposable
{
    private readonly ActivityListener _listener;
    private readonly List<Activity> _ended = [];

    /// <summary>Begins the caller's activity, in which the rest of the calling method runs.</summary>
    public RecordedTrace()
    {
        Caller = new Activity("Caller").Start();
        _listener = new ActivityListener
        {
            ShouldListenTo = source => source.Name == "SharePoint.ListContext",
            Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllDataAndRecorded,
            ActivityStopped = Keep,
        };
        ActivitySource.AddActivityListener(_listener);
    }

    /// <summary>The activity that the application has around what the test does.</summary>
    public Activity Caller { get; }

    /// <summary>Those that have ended, in that order.</summary>
    public IReadOnlyList<Activity> Ended
    {
        get
        {
            lock (_ended)
            {
                return [.. _ended];
            }
        }
    }

    /// <summary>What an activity tells, by tag, with several values of one in a row.</summary>
    public static Dictionary<string, string> TagsOf(Activity activity) =>
        activity.TagObjects.ToDictionary(tag => tag.Key, tag => tag.Value is string[] several ? string.Join(' ', several) : $"{tag.Value}");

    public void Dispose()
    {
        _listener.Dispose();
        Caller.Dispose();
    }

    /// <summary>.NET 8 tells of an activity once more if somebody else begins or ends listening meanwhile, as other tests do.</summary>
    private void Keep(Activity activity)
    {
        if (activity.TraceId == Caller.TraceId)
        {
            lock (_ended)
            {
                if (!_ended.Contains(activity))
                {
                    _ended.Add(activity);
                }
            }
        }
    }
}
