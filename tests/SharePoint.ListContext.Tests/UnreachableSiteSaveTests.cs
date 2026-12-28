using System.Net;
using System.Net.Sockets;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What a save ends with when something keeps it from reaching SharePoint before it sends anything, with PnP.Core over a stubbed connection. The first save on a List opens the Site
/// and reads which columns the List has. If that fails, nothing is sent, and the application gets the same exception as when a batch is not sent.
/// </summary>
public sealed class UnreachableSiteSaveTests
{
    [Theory]
    [InlineData(HttpStatusCode.Unauthorized)]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.NotFound)]
    [InlineData(HttpStatusCode.BadGateway)]
    public async Task The_first_save_on_a_Site_that_refuses_to_open_is_NotSent_with_the_status_and_the_next_one_saves(HttpStatusCode status)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = sharePoint.CreateListContext();
        sharePoint.Refuses = _ => (status, null);
        RegisterTwo(context);

        var error = await AssertNothingIsSentAsync(sharePoint, context);

        var said = Assert.IsType<PnP.Core.SharePointRestError>(Assert.IsType<PnP.Core.SharePointRestServiceException>(error.InnerException).Error);
        Assert.Equal((int)status, said.HttpResponseCode);
        sharePoint.Refuses = _ => null;
        await AssertAllAreSavedAsync(sharePoint, context);
    }

    /// <summary>The Site is open by then, but which Lists it has, and their columns, takes a request more.</summary>
    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.BadGateway)]
    public async Task The_first_save_on_a_Site_that_opens_but_does_not_say_which_columns_its_Lists_have_is_NotSent(HttpStatusCode status)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = sharePoint.CreateListContext();
        sharePoint.Refuses = url => url is "_api/Web" or "_api/Site" ? null : (status, null);
        RegisterTwo(context);

        var error = await AssertNothingIsSentAsync(sharePoint, context);

        Assert.Contains("_api/Web", sharePoint.Sent);
        Assert.NotNull(error.InnerException);
        sharePoint.Refuses = _ => null;
        await AssertAllAreSavedAsync(sharePoint, context);
    }

    [Fact]
    public async Task The_first_save_on_a_Site_that_throttles_every_time_is_NotSent_with_a_ThrottledException()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = sharePoint.CreateListContext();
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, null);
        RegisterTwo(context);

        var error = await AssertNothingIsSentAsync(sharePoint, context);

        Assert.IsType<ThrottledException>(error.InnerException);
        sharePoint.Refuses = _ => null;
        await AssertAllAreSavedAsync(sharePoint, context);
    }

    /// <summary>What signs in may throw the type of error that the library refuses a change with. It is not taken for one.</summary>
    [Fact]
    public async Task The_first_save_that_nobody_can_sign_in_for_is_NotSent_with_what_the_sign_in_threw()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = sharePoint.CreateListContext();
        sharePoint.RefusesSignIn = true;
        RegisterTwo(context);

        var error = await AssertNothingIsSentAsync(sharePoint, context);

        Assert.Equal("The certificate has expired.", Assert.IsType<InvalidOperationException>(error.InnerException).Message);
        Assert.Empty(sharePoint.Sent);
        sharePoint.RefusesSignIn = false;
        await AssertAllAreSavedAsync(sharePoint, context);
    }

    [Fact]
    public async Task The_first_save_on_a_Site_that_takes_longer_to_open_than_the_limit_is_NotSent_with_a_TimeoutException()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(TimeLimitTests.Seconds(3));
        await using var context = sharePoint.CreateListContext();
        sharePoint.Takes = _ => TimeLimitTests.ForEver;
        RegisterTwo(context);

        var error = await AssertNothingIsSentAsync(sharePoint, context);

        Assert.IsType<TimeoutException>(error.InnerException);
        TimeLimitTests.AssertSaysOfNoCancellation(error);
        sharePoint.Takes = _ => TimeSpan.Zero;
        await AssertAllAreSavedAsync(sharePoint, context);
    }

    /// <summary>Also if SharePoint refuses at the same moment: the caller has asked for nothing but the end of it.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_save_that_is_cancelled_while_the_Site_is_being_opened_throws_the_callers_cancellation(bool isRefusedToo)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = sharePoint.CreateListContext();
        using var cancellation = new CancellationTokenSource();
        sharePoint.Refuses = _ =>
        {
            cancellation.Cancel();
            return isRefusedToo ? (HttpStatusCode.Forbidden, null) : null;
        };
        RegisterTwo(context);

        var error = await Assert.ThrowsAnyAsync<OperationCanceledException>(() => context.SaveChangesAsync(cancellation.Token));

        Assert.Equal(cancellation.Token, error.CancellationToken);
        Assert.DoesNotContain(sharePoint.Batched, request => request.Method == "POST");
        sharePoint.Refuses = _ => null;
        await AssertAllAreSavedAsync(sharePoint, context);
    }

    /// <summary>.NET connects before it sends anything, so SharePoint has carried out nothing. Taken for a lost answer, the changes would have to be looked up one by one before the next save.</summary>
    [Theory]
    [InlineData(HttpRequestError.NameResolutionError)]
    [InlineData(HttpRequestError.ConnectionError)]
    [InlineData(HttpRequestError.SecureConnectionError)]
    [InlineData(HttpRequestError.ProxyTunnelError)]
    public async Task A_batch_that_no_connection_can_be_made_for_is_NotSent_and_the_next_save_sends_it(HttpRequestError why)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.AnswersAfter = _ => Task.FromException(new HttpRequestException(why, "No connection."));
        RegisterTwo(context);

        var error = await AssertNothingIsSentAsync(sharePoint, context);

        Assert.Equal(why, Assert.IsType<HttpRequestException>(error.InnerException).HttpRequestError);
        sharePoint.AnswersAfter = _ => Task.CompletedTask;
        await AssertAllAreSavedAsync(sharePoint, context);
    }

    /// <summary>PnP.Core tries again, as it does for a query.</summary>
    [Fact]
    public async Task A_batch_that_no_connection_can_be_made_for_at_first_is_sent_as_soon_as_there_is_one()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.AnswersAfter = _ => ++asked == 1 ? Task.FromException(Refused()) : Task.CompletedTask;
        RegisterTwo(context);

        await AssertAllAreSavedAsync(sharePoint, context);

        Assert.Equal(2, asked);
    }

    /// <summary>What SharePoint said the time before still stands, with the id by which Microsoft's support can find it.</summary>
    [Fact]
    public async Task A_batch_that_SharePoint_refuses_and_that_no_connection_can_be_made_for_then_is_Failed_with_the_refusal()
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var asked = 0;
        sharePoint.Refuses = _ => (HttpStatusCode.TooManyRequests, null);
        sharePoint.AnswersAfter = _ => ++asked == 1 ? Task.CompletedTask : Task.FromException(Refused());
        context.Notes.Add(new Note { Title = "B" });

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var change = Assert.Single(error.Changes);
        Assert.Equal((ChangeOutcome.Failed, 429, HttpSharePoint.RequestId), (change.Outcome, change.Error?.StatusCode, change.Error?.RequestId));
        Assert.True(asked > 1);
    }

    /// <summary>The Site answers, so nothing has kept the save from reaching it, and saving again would not help.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_save_on_a_List_that_the_Site_does_not_have_is_refused_by_the_library_also_when_the_process_knew_it(bool isKnown)
    {
        await using var sharePoint = TimeLimitTests.WithALimitOf(seconds: 100);
        if (isKnown)
        {
            await using var earlier = sharePoint.CreateListContext();
            await earlier.Notes.ToListAsync();
        }

        sharePoint.Answer = _ => (HttpStatusCode.NotFound, HttpSharePoint.Error("-2130575322, System.IO.FileNotFoundException", "The list does not exist."));
        sharePoint.AnswerAlone = path => path.EndsWith("/lists", StringComparison.Ordinal) ? (HttpStatusCode.OK, """{"value":[]}""") : null;
        await using var context = sharePoint.CreateListContext(options => options.KeepListSchemasFor(TimeSpan.FromTicks(1)));
        RegisterTwo(context);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Equal($"List Lists/Notes of Entity 'Note' (Site Role CustomerSite) does not exist on Site {HttpSharePoint.Site}, or whoever is signed in may have no access to it.", error.Message);
        Assert.DoesNotContain(sharePoint.Batched, request => request.Method == "POST");
    }

    /// <summary>As .NET has it when nobody listens at the address.</summary>
    private static HttpRequestException Refused() =>
        new(HttpRequestError.ConnectionError, "No connection could be made.", new SocketException((int)SocketError.ConnectionRefused));

    private static void RegisterTwo(NotesContext context) => context.Notes.AddRange([new Note { Title = "B" }, new Note { Title = "C" }]);

    private static async Task<SaveChangesException> AssertNothingIsSentAsync(HttpSharePoint sharePoint, NotesContext context)
    {
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal([ChangeOutcome.NotSent, ChangeOutcome.NotSent], error.Changes.Select(change => change.Outcome));
        Assert.Equal(["B", "C"], error.Changes.Select(change => Assert.IsType<Note>(change.Entity).Title));
        Assert.All(error.Changes, change => Assert.Equal(HttpSharePoint.Site, change.Site));
        Assert.DoesNotContain(sharePoint.Batched, request => request.Method == "POST");
        return error;
    }

    private static async Task AssertAllAreSavedAsync(HttpSharePoint sharePoint, NotesContext context)
    {
        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(2, sharePoint.Batched.Count(request => request.Method == "POST"));
    }
}
