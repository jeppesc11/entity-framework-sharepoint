namespace SharePoint.Lists.Tests;

/// <summary>
/// Queries started at the same time on one List Context. PnP.Core keeps the items of a list on the list, so two
/// queries on one would read each other's: a List Context sends a Site one request at a time.
/// </summary>
public sealed class ConcurrentQueryTests
{
    [Fact]
    public async Task Queries_started_at_the_same_time_on_one_Site_are_sent_one_after_another()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(1, ("Title", "First"), ("Amount", 1d));
        gateway.Latency = TimeSpan.FromMilliseconds(20);
        await using var context = Notes.Context(gateway);

        var results = await Task.WhenAll(Enumerable.Range(0, 5).Select(_ => context.Notes.ToListAsync()));

        Assert.All(results, notes => Assert.Equal("First", Assert.Single(notes).Title));
        Assert.Equal(5, gateway.CamlRequests.Count());
        Assert.Equal(1, gateway.MostRequestsInFlightToOneSite);
    }

    [Fact]
    public async Task A_save_and_a_query_started_at_the_same_time_are_sent_one_after_another()
    {
        var (gateway, _) = Notes.Fake();
        gateway.Latency = TimeSpan.FromMilliseconds(20);
        await using var context = Notes.Context(gateway);
        context.Notes.Add(new Note { Title = "New" });

        await Task.WhenAll(context.SaveChangesAsync(), context.Notes.ToListAsync(), context.Notes.ToListAsync());

        Assert.Equal(1, gateway.MostRequestsInFlightToOneSite);
    }

    [Fact]
    public async Task A_query_started_while_another_is_streamed_does_not_wait_for_its_end()
    {
        var (gateway, list) = Notes.Fake();
        for (var i = 1; i <= 3; i++)
        {
            list.Row(i, ("Title", $"Note {i}"), ("Amount", 1d));
        }

        list.PageSize = 1;
        await using var context = Notes.Context(gateway);

        var pairs = new List<(string?, int)>();
        await foreach (var note in context.Notes.AsAsyncEnumerable())
        {
            pairs.Add((note.Title, (await context.Notes.ToListAsync()).Count));
        }

        Assert.Equal([("Note 1", 3), ("Note 2", 3), ("Note 3", 3)], pairs);
    }

    [Fact]
    public async Task A_query_that_fails_or_is_cancelled_while_it_waits_does_not_block_the_next()
    {
        var (gateway, _) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        await context.Notes.ToListAsync();
        var answer = new TaskCompletionSource();
        gateway.AnswersQueriesAfter = answer.Task;
        using var cancellation = new CancellationTokenSource();

        var failing = context.Notes.ToListAsync();
        var waiting = context.Notes.ToListAsync(cancellation.Token);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => waiting.WaitAsync(TimeSpan.FromSeconds(10)));
        answer.SetException(new HttpRequestException("SharePoint is unavailable."));
        await Assert.ThrowsAsync<HttpRequestException>(() => failing);

        gateway.AnswersQueriesAfter = null;
        Assert.Empty(await context.Notes.ToListAsync().WaitAsync(TimeSpan.FromSeconds(10)));
    }
}
