using System.Diagnostics;
using System.Net;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What a save ends with when SharePoint throttles the application for longer than a request may take, or more often than PnP.Core tries, with PnP.Core over a stubbed
/// connection. SharePoint refuses before it does anything, so nothing is in doubt, and the next save can send the same changes.
/// </summary>
public sealed class ThrottledSaveTests
{
    private const string Batch = "_api/$batch";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    [Fact]
    public async Task A_save_that_is_refused_until_the_limit_is_Failed_with_429_and_the_next_one_sends_its_changes()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 3);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(8));
        context.Notes.Add(new Note { Title = "B" });
        var begun = Stopwatch.GetTimestamp();

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var change = Assert.Single(error.Changes);
        Assert.Equal((ChangeOutcome.Failed, 429), (change.Outcome, change.Error?.StatusCode));
        var throttled = Assert.IsType<ThrottledException>(error.InnerException);
        ThrottledTests.AssertIsWhatIsLeftOf(TimeSpan.FromSeconds(8), begun, throttled.RetryAfter);

        sharePoint.Refuses = _ => null;
        await Task.Delay(throttled.RetryAfter!.Value);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal([Batch, Batch], sharePoint.Sent);
        Assert.Contains("\"Title\":\"B\"", Assert.Single(sharePoint.Batched, request => request.Method == "POST").Body);
    }

    [Fact]
    public async Task A_save_that_waits_at_the_gate_until_the_limit_is_NotSent_and_the_next_one_sends_its_changes()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 3);
        await using var refused = await TimeLimitTests.OpenAsync(sharePoint);
        await using var waits = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(8)) : null;
        waits.Notes.Add(new Note { Title = "B" });
        var begun = Stopwatch.GetTimestamp();

        var isRefused = refused.Notes.ToListAsync();
        await ThrottledTests.HeldAsync(sharePoint);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => waits.SaveChangesAsync());
        await Assert.ThrowsAsync<ThrottledException>(() => isRefused);

        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(error.Changes).Outcome);
        var throttled = Assert.IsType<ThrottledException>(error.InnerException);
        ThrottledTests.AssertIsWhatIsLeftOf(TimeSpan.FromSeconds(8), begun, throttled.RetryAfter);
        Assert.Equal([Query], sharePoint.Sent);

        await Task.Delay(throttled.RetryAfter!.Value);
        Assert.Equal(1, await waits.SaveChangesAsync());
        Assert.Equal([Query, Batch], sharePoint.Sent);
    }

    [Fact]
    public async Task The_batches_after_one_that_is_refused_to_the_last_try_are_sent_and_the_next_save_sends_the_changes_of_that_one()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked <= 3 ? (HttpStatusCode.TooManyRequests, null) : null;
        context.Notes.AddRange(Enumerable.Range(1, 101).Select(i => new Note { Title = $"Note {i}" }));

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([.. Enumerable.Repeat(ChangeOutcome.Failed, 100), ChangeOutcome.Succeeded], error.Changes.Select(change => change.Outcome));
        Assert.IsType<ThrottledException>(error.InnerException);
        Assert.Equal(100, await context.SaveChangesAsync());
    }

    /// <summary>Each batch would take the whole limit, one after the other, and each try makes SharePoint throttle the application for longer.</summary>
    [Fact]
    public async Task A_batch_that_is_refused_until_the_limit_ends_the_save_of_its_Site_and_the_next_save_sends_all_changes()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 3);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(5));
        context.Notes.AddRange(Enumerable.Range(1, 201).Select(i => new Note { Title = $"Note {i}" }));

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([.. Enumerable.Repeat(ChangeOutcome.Failed, 100), .. Enumerable.Repeat(ChangeOutcome.NotSent, 101)], error.Changes.Select(change => change.Outcome));
        var throttled = Assert.IsType<ThrottledException>(error.InnerException);
        Assert.Equal([Batch], sharePoint.Sent);

        sharePoint.Refuses = _ => null;
        await Task.Delay(throttled.RetryAfter!.Value);
        Assert.Equal(201, await context.SaveChangesAsync());
    }

    /// <summary>SharePoint may have carried it out by then. To say that it throttles the application would be to say that it has not.</summary>
    [Fact]
    public async Task A_save_that_has_waited_and_gets_no_answer_in_the_time_that_is_left_has_an_Unknown_Outcome_and_says_that_there_was_no_answer()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 5);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(1)) : null;
        sharePoint.Takes = _ => asked == 0 ? TimeSpan.Zero : TimeLimitTests.ForEver;
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(error.Changes).Outcome);
        Assert.IsType<TimeoutException>(error.InnerException);
        Assert.Equal([Batch, Batch], sharePoint.Sent);
    }
}
