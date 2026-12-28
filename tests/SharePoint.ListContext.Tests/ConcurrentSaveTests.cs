namespace SharePoint.Lists.Tests;

/// <summary>
/// A List Context is not thread-safe, but a save never sends a change twice (ADR 0005): a second save while one is
/// running is refused, and a change registered meanwhile waits for the next save.
/// </summary>
public sealed class ConcurrentSaveTests
{
    [Fact]
    public async Task A_second_save_while_one_is_running_is_refused_and_each_change_is_sent_once()
    {
        var (gateway, list) = Notes.Fake();
        var answer = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        gateway.ResolvesListsAfter = answer.Task;
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "Once" });

        var first = context.SaveChangesAsync();
        var second = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        answer.SetResult();

        Assert.Contains("SaveChangesAsync", second.Message);
        Assert.Contains("running", second.Message);
        Assert.Equal(1, await first);
        Assert.Equal(["Once"], list.Rows.Select(r => r.Values["Title"]));
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_change_registered_while_a_save_runs_is_sent_by_the_next_save()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var late = new Note { Title = "Late" };
        gateway.OnWriteBatch = _ =>
        {
            gateway.OnWriteBatch = null;
            context.Notes.Add(late);
        };
        context.Notes.Add(new Note { Title = "Early" });

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(0, late.Id);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["Early", "Late"], list.Rows.Select(r => r.Values["Title"]));
    }

    [Fact]
    public async Task Changes_discarded_while_a_save_runs_are_not_in_the_next_one_whether_or_not_that_save_began_with_them()
    {
        var (gateway, list) = Notes.Fake();
        list.RefusesAdd = _ => new SharePointError(400, null, "Refused.");
        await using var context = Notes.Context(gateway);
        Note begunWith = new() { Title = "Early" }, late = new() { Title = "Late" }, kept = new() { Title = "Kept" };
        gateway.OnWriteBatch = _ =>
        {
            context.Notes.Add(late);
            Assert.True(context.DiscardPendingChange(late));
            Assert.True(context.DiscardPendingChange(begunWith));
            Assert.False(context.DiscardPendingChange(begunWith));
        };
        context.Notes.Add(begunWith);
        context.Notes.Add(kept);
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        (gateway.OnWriteBatch, list.RefusesAdd) = (null, null);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["Kept"], list.Rows.Select(r => r.Values["Title"]));
    }

    /// <summary>The documentation of <see cref="ListContext.DiscardPendingChange"/> and the guide to saving say so: what stops a save is its token.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_change_discarded_before_its_batch_leaves_is_still_saved_unless_the_save_is_cancelled(bool isCancelled)
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        using var cancellation = new CancellationTokenSource();
        var last = new Note { Title = "Last" };
        context.Notes.AddRange([.. Enumerable.Range(1, 100).Select(i => new Note { Title = $"Note {i}" }), last]);
        gateway.OnWriteBatch = _ =>
        {
            gateway.OnWriteBatch = null;
            Assert.True(context.DiscardPendingChange(last));
            if (isCancelled)
            {
                cancellation.Cancel();
            }
        };

        var error = await Record.ExceptionAsync(() => context.SaveChangesAsync(cancellation.Token));

        Assert.Equal(isCancelled ? 100 : 101, list.Rows.Count);
        Assert.Equal(isCancelled ? ChangeOutcome.NotSent : null, (error as SaveChangesException)?.Changes[^1].Outcome);
        Assert.Equal(0, await context.SaveChangesAsync());
    }

    [Fact]
    public async Task A_save_after_one_that_was_refused_or_failed_runs()
    {
        var (gateway, list) = Notes.Fake();
        list.RefusesAdd = values => (string?)values["Title"] == "Refused" ? new SharePointError(400, null, "Refused.") : null;
        await using var context = Notes.Context(gateway);
        var invalid = new Note { Id = 3, Title = "Has an id" };
        context.Notes.Add(invalid);
        await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        context.DiscardPendingChange(invalid);
        var refused = new Note { Title = "Refused" };
        context.Notes.Add(refused);
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        refused.Title = "Fixed";
        Assert.Equal(1, await context.SaveChangesAsync());
    }
}
