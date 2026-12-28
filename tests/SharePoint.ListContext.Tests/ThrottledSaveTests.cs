using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using static SharePoint.Lists.Tests.TimeLimitTests;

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
        await using var sharePoint = WithALimitOf(Seconds(3));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(Seconds(8)));
        context.Notes.Add(new Note { Title = "B" });
        var begun = Stopwatch.GetTimestamp();

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var change = Assert.Single(error.Changes);
        Assert.Equal((ChangeOutcome.Failed, 429), (change.Outcome, change.Error?.StatusCode));
        var throttled = Assert.IsType<ThrottledException>(error.InnerException);
        ThrottledTests.AssertIsWhatIsLeftOf(TimeSpan.FromSeconds(Seconds(8)), begun, throttled.RetryAfter);

        sharePoint.Refuses = _ => null;
        await Task.Delay(throttled.RetryAfter!.Value);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal([Batch, Batch], sharePoint.Sent);
        Assert.Contains("\"Title\":\"B\"", Assert.Single(sharePoint.Batched, request => request.Method == "POST").Body);
    }

    [Fact]
    public async Task A_save_that_waits_at_the_gate_until_the_limit_is_NotSent_and_the_next_one_sends_its_changes()
    {
        await using var sharePoint = WithALimitOf(Seconds(3));
        await using var refused = await TimeLimitTests.OpenAsync(sharePoint);
        await using var waits = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(Seconds(8))) : null;
        waits.Notes.Add(new Note { Title = "B" });
        var begun = Stopwatch.GetTimestamp();

        var isRefused = refused.Notes.ToListAsync();
        await ThrottledTests.HeldAsync(sharePoint);
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => waits.SaveChangesAsync());
        await Assert.ThrowsAsync<ThrottledException>(() => isRefused);

        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(error.Changes).Outcome);
        var throttled = Assert.IsType<ThrottledException>(error.InnerException);
        ThrottledTests.AssertIsWhatIsLeftOf(TimeSpan.FromSeconds(Seconds(8)), begun, throttled.RetryAfter);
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
        await using var sharePoint = WithALimitOf(Seconds(3));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(Seconds(5)));
        context.Notes.AddRange(Enumerable.Range(1, 201).Select(i => new Note { Title = $"Note {i}" }));

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([.. Enumerable.Repeat(ChangeOutcome.Failed, 100), .. Enumerable.Repeat(ChangeOutcome.NotSent, 101)], error.Changes.Select(change => change.Outcome));
        var throttled = Assert.IsType<ThrottledException>(error.InnerException);
        Assert.Equal([Batch], sharePoint.Sent);

        sharePoint.Refuses = _ => null;
        await Task.Delay(throttled.RetryAfter!.Value);
        Assert.Equal(201, await context.SaveChangesAsync());
    }

    /// <summary>SharePoint has done nothing of it, so there is no answer to wait for, and to send it once the wait is over would save what the caller no longer wants.</summary>
    [Fact]
    public async Task A_save_that_is_cancelled_after_a_refusal_ends_at_once_and_does_not_send_its_batch_again()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(60));
        context.Notes.Add(new Note { Title = "B" });

        var saving = context.SaveChangesAsync(cancellation.Token);
        await ThrottledTests.HeldAsync(sharePoint);
        await cancellation.CancelAsync();
        var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => saving.WaitAsync(TimeSpan.FromSeconds(30)));

        Assert.Equal(cancellation.Token, error.CancellationToken);
        Assert.Equal([Batch], sharePoint.Sent);
    }

    [Fact]
    public async Task A_save_that_is_cancelled_while_it_waits_at_the_gate_ends_at_once_and_says_what_it_had_saved_before()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        var gate = sharePoint.Services.GetRequiredService<ThrottleGate>();
        var asked = 0;
        sharePoint.AnswersAfter = _ =>
        {
            // SharePoint asks to wait while the first batch is under way, so the second does not leave.
            asked++;
            gate.Hold(HttpSharePoint.Site.Authority, TimeSpan.FromSeconds(60));
            cancellation.CancelAfter(TimeSpan.FromMilliseconds(500));
            return Task.CompletedTask;
        };
        context.Notes.AddRange(Enumerable.Range(1, 101).Select(i => new Note { Title = $"Note {i}" }));

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(cancellation.Token).WaitAsync(TimeSpan.FromSeconds(30)));

        Assert.Equal([.. Enumerable.Repeat(ChangeOutcome.Succeeded, 100), ChangeOutcome.NotSent], error.Changes.Select(change => change.Outcome));
        Assert.IsAssignableFrom<OperationCanceledException>(error.InnerException);
        Assert.Equal(1, asked);
    }

    /// <summary>A batch that has left is waited for, also if SharePoint had refused it before.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_save_that_is_cancelled_while_SharePoint_works_on_its_batch_waits_for_the_answer(bool isRefusedFirst)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100, services =>
            services.AddHttpClient(nameof(SharePointRestClient)).AddHttpMessageHandler(() => new LooksAtTheTokenOnTheWayBack()));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        var asked = 0;
        sharePoint.AnswersAfter = _ =>
        {
            if (++asked == (isRefusedFirst ? 2 : 1))
            {
                cancellation.Cancel();
            }

            return Task.CompletedTask;
        };
        sharePoint.Refuses = _ => isRefusedFirst && asked == 1 ? (HttpStatusCode.TooManyRequests, null) : null;
        var note = new Note { Title = "B" };
        context.Notes.Add(note);

        Assert.Equal(1, await context.SaveChangesAsync(cancellation.Token));

        Assert.Equal(2, note.Id);
        Assert.True(cancellation.IsCancellationRequested);
    }

    /// <summary>What SharePoint said of the others the first time stands, and nothing is in doubt.</summary>
    [Fact]
    public async Task A_save_that_is_cancelled_while_changes_wait_to_be_tried_once_more_reports_the_answer_that_they_had()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await AnswersInDoubtTests.WithOneChangeOfEachKindAsync(sharePoint);
        using var cancellation = new CancellationTokenSource();
        sharePoint.Answer = _ => (HttpStatusCode.InternalServerError, HttpSharePoint.Error("-2147467259, System.Runtime.InteropServices.COMException", "Try again."));
        var asked = 0;
        sharePoint.Refuses = url =>
        {
            if (url != Batch || ++asked == 1)
            {
                return null;
            }

            cancellation.CancelAfter(TimeSpan.FromMilliseconds(100));
            return (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(60));
        };

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync(cancellation.Token).WaitAsync(TimeSpan.FromSeconds(30)));

        Assert.All(error.Changes, change => Assert.Equal((ChangeOutcome.Failed, 500), (change.Outcome, change.Error?.StatusCode)));
        Assert.Equal(2, asked);
    }

    /// <summary>With only what is left of the limit, up to 100 changes would have an Unknown Outcome that a few more seconds avoid.</summary>
    [Fact]
    public async Task A_batch_that_leaves_after_a_wait_has_the_whole_limit_for_its_answer()
    {
        await using var sharePoint = WithALimitOf(Seconds(6));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(Seconds(3))) : null;
        sharePoint.Takes = _ => asked == 0 ? TimeSpan.Zero : TimeSpan.FromSeconds(Seconds(4));
        var note = new Note { Title = "B" };
        context.Notes.Add(note);

        Assert.Equal(1, await context.SaveChangesAsync());

        Assert.Equal(2, note.Id);
        Assert.Equal([Batch, Batch], sharePoint.Sent);
    }

    /// <summary>Each try has the whole limit for its answer, but there is no further one once the limit is up, also if that was while SharePoint worked on the last.</summary>
    [Fact]
    public async Task A_batch_that_is_refused_each_time_ends_at_the_limit_however_long_each_refusal_takes()
    {
        await using var sharePoint = WithALimitOf(Seconds(4));
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(Seconds(1)));
        sharePoint.Takes = _ => TimeSpan.FromSeconds(1.5 * Slower);
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var change = Assert.Single(error.Changes);
        Assert.Equal((ChangeOutcome.Failed, 429), (change.Outcome, change.Error?.StatusCode));
        Assert.True(Assert.IsType<ThrottledException>(error.InnerException).IsOutOfTime);
        Assert.InRange(sharePoint.Sent.Count, 1, 2); // A third would leave a second after the limit, or later.
    }

    [Fact]
    public async Task A_batch_whose_answer_is_lost_after_a_wait_says_how_long_SharePoint_had_for_it_without_the_wait()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => ++asked == 1 ? (HttpStatusCode.TooManyRequests, TimeSpan.FromSeconds(Seconds(4))) : null;
        sharePoint.Arrives = _ => asked == 0 ? Arrival.Whole : Arrival.BreaksOff;
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(ChangeOutcome.Unknown, Assert.Single(error.Changes).Outcome);
        var after = Regex.Match(error.InnerException!.Message, @"got no response, and failed after (\d+) seconds").Groups[1].Value;
        Assert.InRange(int.Parse(after, CultureInfo.InvariantCulture), 0, Seconds(4) - 1);
    }

    /// <summary>SharePoint may have carried it out by then. To say that it throttles the application would be to say that it has not.</summary>
    [Fact]
    public async Task A_save_that_has_waited_and_gets_no_answer_in_the_time_that_is_left_has_an_Unknown_Outcome_and_says_that_there_was_no_answer()
    {
        await using var sharePoint = WithALimitOf(Seconds(5));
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

    /// <summary>Such as a handler of the application's own that writes to its log. It throws if the request has been given up by then.</summary>
    private sealed class LooksAtTheTokenOnTheWayBack : DelegatingHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = await base.SendAsync(request, cancellationToken);
            if (response.IsSuccessStatusCode)
            {
                cancellationToken.ThrowIfCancellationRequested();
            }

            return response;
        }
    }
}
