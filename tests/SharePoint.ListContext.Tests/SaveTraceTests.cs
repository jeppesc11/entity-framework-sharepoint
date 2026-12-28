using System.Collections.Concurrent;
using System.Diagnostics;
using System.Net;

namespace SharePoint.Lists.Tests;

/// <summary>The activity that each save is in a trace: what it tells, and which requests belong to it.</summary>
public sealed class SaveTraceTests
{
    private const string Changes = "sharepoint.changes.";

    [Fact]
    public async Task A_save_is_one_activity_that_tells_its_Sites_its_changes_by_kind_and_what_came_of_them()
    {
        using var trace = new RecordedTrace();
        var (gateway, list) = Notes.Fake();
        foreach (var id in new[] { 1, 2, 3 })
        {
            list.Row(id, ("Title", $"Note {id}"), ("owshiddenversion", 1));
        }

        await using var context = Notes.Context(gateway);
        var notes = await context.Notes.ToListAsync();
        context.Notes.Add(new Note { Title = "D" });
        context.Notes.Add(new Note { Title = "E" });
        context.Notes.Update(notes[0]);
        context.Notes.Remove(notes[1]);
        context.Notes.Remove(notes[2], permanently: true);

        await context.SaveChangesAsync();

        var save = trace.Ended[^1];
        Assert.Equal(("save NotesContext", ActivityKind.Client, ActivityStatusCode.Unset), (save.DisplayName, save.Kind, save.Status));
        Assert.Same(trace.Caller, save.Parent);
        Assert.Same(trace.Caller, Activity.Current);
        AssertTells(
            save,
            ("db.operation.name", "save"),
            ("db.system.name", "sharepoint"),
            ("sharepoint.changes.add", "2"),
            ("sharepoint.changes.delete", "1"),
            ("sharepoint.changes.failed", "0"),
            ("sharepoint.changes.not_sent", "0"),
            ("sharepoint.changes.recycle", "1"),
            ("sharepoint.changes.succeeded", "5"),
            ("sharepoint.changes.unknown", "0"),
            ("sharepoint.changes.update", "1"),
            ("sharepoint.changes.version_conflicts", "0"),
            ("sharepoint.outcome", "Ended"),
            ("sharepoint.requests", "1"),
            ("sharepoint.sites", Notes.CustomerSiteUrl),
            ("sharepoint.throttled_ms", "0"));
    }

    [Fact]
    public async Task A_save_to_two_Sites_has_the_requests_of_both()
    {
        using var trace = new RecordedTrace();
        var gateway = Engagements.Fake().Gateway;
        var sentIn = new ConcurrentQueue<Activity?>();
        gateway.OnWriteBatch = _ => sentIn.Enqueue(Activity.Current);
        await using var context = Engagements.Context(gateway);
        context.Engagements.Add(new Engagement { Title = "E1" });
        context.Clients.AddRange(Enumerable.Range(1, 101).Select(i => new HubClient { Title = $"C{i}" }));

        await context.SaveChangesAsync();

        var save = Assert.Single(trace.Ended);
        Assert.Equal([save, save, save], sentIn);
        Assert.Equal("3", TagsOf(save)["sharepoint.requests"]);
        Assert.Equal([Engagements.HubUrl, Engagements.CustomerSiteUrl], TagsOf(save)["sharepoint.sites"].Split(' ').OrderDescending());
    }

    [Fact]
    public async Task One_of_which_SharePoint_refuses_a_change_is_an_error_that_counts_them_and_quotes_nothing()
    {
        using var trace = new RecordedTrace();
        var (gateway, list) = Notes.Fake();
        list.RefusesAdd = values => (string?)values["Title"] == "Secret" ? new SharePointError(409, "-1", "'Secret' already exists.") : null;
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "Secret" });
        context.Notes.Add(new Note { Title = "Another secret" });

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var save = AssertFailed(trace, typeof(SaveChangesException));
        Assert.Equal(("1", "1", "0"), (save[$"{Changes}succeeded"], save[$"{Changes}failed"], save[$"{Changes}unknown"]));
        Assert.All(save.Values, value => Assert.DoesNotContain("secret", value, StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public async Task One_that_gets_no_answer_is_an_error_whose_batch_counts_as_sent_and_the_next_one_does_not()
    {
        using var trace = new RecordedTrace();
        var (gateway, _) = Notes.Fake();
        gateway.OnWriteBatch = _ => throw new HttpRequestException("The connection to Secret was reset.");
        await using var context = Notes.Context(gateway);
        context.Notes.AddRange(Enumerable.Range(1, 101).Select(i => new Note { Title = $"{i}" }));

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var save = AssertFailed(trace, typeof(SaveChangesException));
        Assert.Equal(("100", "1", "1"), (save[$"{Changes}unknown"], save[$"{Changes}not_sent"], save["sharepoint.requests"]));
    }

    [Fact]
    public async Task One_that_the_library_refuses_or_whose_Site_does_not_open_is_an_error_that_sent_nothing()
    {
        using var trace = new RecordedTrace();
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var note = new Note { Id = 7, Title = "Secret" };
        context.Notes.Add(note);
        await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        AssertSentNothing(AssertFailed(trace, typeof(InvalidChangeException)));

        note.Id = 0;
        await using var other = Notes.Context(gateway);
        other.Notes.Add(note);
        gateway.FailNextConnect = true;
        await Assert.ThrowsAsync<SaveChangesException>(() => other.SaveChangesAsync());
        AssertSentNothing(AssertFailed(trace, typeof(SaveChangesException)));

        static void AssertSentNothing(Dictionary<string, string> save) =>
            Assert.Equal(("0", "1", "1"), (save["sharepoint.requests"], save[$"{Changes}not_sent"], save[$"{Changes}add"]));
    }

    /// <summary>What did not get through before it was cancelled is an error all the same: nobody has cancelled that.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task One_that_is_cancelled_is_an_error_only_if_a_change_failed_before(bool isRefused)
    {
        using var trace = new RecordedTrace();
        using var leaves = new CancellationTokenSource();
        var (gateway, list) = Notes.Fake();
        list.RefusesAdd = values => isRefused && (string?)values["Title"] == "1" ? new SharePointError(403, null, "Access denied.") : null;
        gateway.OnWriteBatch = _ => leaves.Cancel();
        await using var context = Notes.Context(gateway);
        context.Notes.AddRange(Enumerable.Range(1, 101).Select(i => new Note { Title = $"{i}" }));

        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(leaves.Token));

        var save = Assert.Single(trace.Ended);
        Assert.Equal(isRefused ? ActivityStatusCode.Error : ActivityStatusCode.Unset, save.Status);
        Assert.Equal(("Cancelled", isRefused ? "99" : "100", "1"), (TagsOf(save)["sharepoint.outcome"], TagsOf(save)[$"{Changes}succeeded"], TagsOf(save)[$"{Changes}not_sent"]));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    public async Task One_that_is_cancelled_before_it_begins_is_no_error(int changes)
    {
        using var trace = new RecordedTrace();
        await using var context = Notes.Context(Notes.Fake().Gateway);
        context.Notes.AddRange(Enumerable.Range(1, changes).Select(i => new Note { Title = $"{i}" }));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => context.SaveChangesAsync(new CancellationToken(canceled: true)));

        var save = Assert.Single(trace.Ended);
        Assert.Equal((ActivityStatusCode.Unset, "Cancelled", $"{changes}"), (save.Status, TagsOf(save)["sharepoint.outcome"], TagsOf(save)[$"{Changes}not_sent"]));
    }

    [Fact]
    public async Task One_that_has_nothing_to_save_ends_too()
    {
        using var trace = new RecordedTrace();
        await using var context = Notes.Context(Notes.Fake().Gateway);

        await context.SaveChangesAsync();

        var save = TagsOf(Assert.Single(trace.Ended));
        Assert.Equal(("Ended", "0", "0", ""), (save["sharepoint.outcome"], save[$"{Changes}succeeded"], save["sharepoint.requests"], save["sharepoint.sites"]));
    }

    [Fact]
    public async Task One_that_SharePoint_throttles_has_the_time_that_it_waited_and_the_HTTP_requests()
    {
        using var trace = new RecordedTrace();
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = sharePoint.CreateListContext();
        var sentIn = new ConcurrentQueue<Activity?>();
        var asked = 0;
        sharePoint.Arrives = _ =>
        {
            sentIn.Enqueue(Activity.Current);
            return Arrival.Whole;
        };
        sharePoint.Refuses = url => url == "_api/$batch" && sharePoint.Batched.Count > 0 && ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(1)) : null;
        await context.Notes.ToListAsync();
        sentIn.Clear();
        context.Notes.Add(new Note { Title = "B" });

        await context.SaveChangesAsync();

        var save = trace.Ended[^1];
        Assert.True(sentIn.Count >= 2);
        Assert.All(sentIn, activity => Assert.Same(save, activity));
        Assert.InRange(int.Parse(TagsOf(save)["sharepoint.throttled_ms"], null), 900, 10_000);
    }

    /// <summary>The tags of the last one, which has to be an error with this exception, in words that quote nothing.</summary>
    private static Dictionary<string, string> AssertFailed(RecordedTrace trace, Type error)
    {
        var save = trace.Ended[^1];
        Assert.Equal((ActivityStatusCode.Error, null), (save.Status, save.StatusDescription));
        Assert.Equal(("Failed", error.FullName), (TagsOf(save)["sharepoint.outcome"], TagsOf(save)["error.type"]));
        return TagsOf(save);
    }

    private static Dictionary<string, string> TagsOf(Activity activity) => RecordedTrace.TagsOf(activity);

    private static void AssertTells(Activity activity, params (string Name, string Value)[] tags) =>
        Assert.Equal(tags, TagsOf(activity).Select(tag => (tag.Key, tag.Value)).OrderBy(tag => tag.Key, StringComparer.Ordinal));
}
