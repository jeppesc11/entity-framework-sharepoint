using System.Diagnostics;

namespace SharePoint.Lists.Tests;

/// <summary>What the tests of the activities go by.</summary>
public sealed class RecordedTraceTests
{
    [Fact]
    public void An_activity_is_kept_once_though_somebody_else_begins_to_listen_when_it_ends()
    {
        using var trace = new RecordedTrace();
        using var source = new ActivitySource("SharePoint.ListContext");
        using var late = new ActivityListener();
        using var other = new ActivityListener
        {
            ShouldListenTo = asked => ReferenceEquals(asked, source),
            Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllData,
        };
        late.ShouldListenTo = other.ShouldListenTo;
        other.ActivityStopped = _ => ActivitySource.AddActivityListener(late);
        ActivitySource.AddActivityListener(other);

        source.StartActivity("query")!.Stop();

        Assert.Single(trace.Ended);
    }
}
