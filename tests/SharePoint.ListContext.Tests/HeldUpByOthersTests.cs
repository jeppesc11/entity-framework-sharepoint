using System.Net;
using System.Net.Http.Headers;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Auth;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What one user's sign-in that never ends, or slow query, does to the others who need the same Site, with PnP.Core over a stubbed connection. Signing in is no request: PnP.Core does it
/// before it sends one, so its time limit does not hold for it. And nobody tells the application that a user has closed the window in which they were to sign in.
/// </summary>
public sealed class HeldUpByOthersTests
{
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>Less than PnP.Core's own time limit, which would let everybody go in the end.</summary>
    private static readonly TimeSpan Patience = TimeSpan.FromSeconds(TimeLimitTests.Seconds(60));

    private static readonly Task Never = new TaskCompletionSource().Task;

    [Theory]
    [InlineData(1, true)]
    [InlineData(1, false)]
    [InlineData(2, true)] // Opening a Site takes two requests, and SharePoint has answered the first.
    [InlineData(2, false)]
    [InlineData(3, true)] // The Site is open by then, and its Lists are looked up.
    [InlineData(3, false)]
    [InlineData(4, true)] // Only the query itself is left.
    [InlineData(4, false)]
    public async Task Who_closes_the_window_to_sign_in_cancels_and_tries_again_is_asked_again(int closed, bool inTheSameListContext)
    {
        var asked = 0;
        var isAsked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        await using var sharePoint = SigningIn(() =>
        {
            if (Interlocked.Increment(ref asked) != closed)
            {
                return Task.CompletedTask;
            }

            isAsked.SetResult();
            return Never;
        });
        await using var context = sharePoint.CreateListContext();
        await using var other = sharePoint.CreateListContext();
        using var cancellation = new CancellationTokenSource();
        var first = context.Notes.ToListAsync(cancellation.Token);
        await isAsked.Task.WaitAsync(Patience);

        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => first.WaitAsync(Patience));

        Assert.Single(await (inTheSameListContext ? context : other).Notes.ToListAsync().WaitAsync(Patience));
    }

    /// <summary>The columns of the other List were for this List Context alone to read, and nobody wants them any more.</summary>
    [Fact]
    public async Task A_sign_in_that_was_given_up_does_not_keep_the_List_Context_from_reading_another_List()
    {
        TaskCompletionSource? isAsked = null;
        await using var sharePoint = SigningIn(() => isAsked?.TrySetResult() == true ? Never : Task.CompletedTask);
        GiveEachListAlone(sharePoint);
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        using var cancellation = new CancellationTokenSource();
        isAsked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var comments = context.Comments.ToListAsync(cancellation.Token);
        await isAsked.Task.WaitAsync(Patience);

        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => comments.WaitAsync(Patience));

        Assert.Single(await context.Notes.ToListAsync().WaitAsync(Patience));
        Assert.Single(await context.Comments.ToListAsync().WaitAsync(Patience));
    }

    /// <summary>What was given up is not sent when the user signs in after all: whoever wanted it has gone.</summary>
    [Fact]
    public async Task A_query_that_was_cancelled_while_its_user_signed_in_is_not_sent_once_they_have()
    {
        var signsIn = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource? isAsked = null;
        await using var sharePoint = SigningIn(() => isAsked?.TrySetResult() == true ? signsIn.Task : Task.CompletedTask);
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        using var cancellation = new CancellationTokenSource();
        isAsked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var query = context.Notes.ToListAsync(cancellation.Token);
        await isAsked.Task.WaitAsync(Patience);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => query.WaitAsync(Patience));

        signsIn.SetResult();
        await Task.Delay(200);

        Assert.Empty(sharePoint.Sent);
    }

    /// <summary>Nothing of a save has left while its user signs in, so it can be let go. It must not be sent after that: whoever saves again would add the note twice.</summary>
    [Fact]
    public async Task A_save_that_was_cancelled_while_its_user_signed_in_is_sent_by_the_next_save_alone()
    {
        var signsIn = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        TaskCompletionSource? isAsked = null;
        await using var sharePoint = SigningIn(() => isAsked?.TrySetResult() == true ? signsIn.Task : Task.CompletedTask);
        await using var context = sharePoint.CreateListContext();
        await context.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        context.Notes.Add(new Note { Title = "A" });
        using var cancellation = new CancellationTokenSource();
        isAsked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var save = context.SaveChangesAsync(cancellation.Token);
        await isAsked.Task.WaitAsync(Patience);
        await cancellation.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => save.WaitAsync(Patience));

        signsIn.SetResult();
        await Task.Delay(200);
        Assert.Empty(sharePoint.Sent);

        Assert.Equal(1, await context.SaveChangesAsync().WaitAsync(Patience));
        Assert.Equal(["_api/$batch"], sharePoint.Sent);
    }

    /// <summary>One provider may sign in each user of an application, as one does that asks <c>IHttpContextAccessor</c> who that is.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Whoever_waits_for_another_who_never_signs_in_does_it_themselves_once_a_request_would_have_had_its_time(bool isTheSiteKnown)
    {
        var user = new AsyncLocal<string>();
        var isAsked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        await using var sharePoint = SigningIn(
            () =>
            {
                if (user.Value != "Ann")
                {
                    return Task.CompletedTask;
                }

                isAsked.TrySetResult();
                return Never;
            },
            options => options.HttpRequests.Timeout = 1);
        GiveEachListAlone(sharePoint);
        user.Value = "Bo";
        await using var context = sharePoint.CreateListContext();
        if (isTheSiteKnown)
        {
            await context.Notes.ToListAsync();
        }

        user.Value = "Ann";
        await using var anns = sharePoint.CreateListContext();
        using var leaves = new CancellationTokenSource();
        var hers = anns.Comments.ToListAsync(leaves.Token);
        await isAsked.Task.WaitAsync(Patience);

        user.Value = "Bo";
        Assert.Single(await context.Comments.ToListAsync().WaitAsync(Patience));

        Assert.False(hers.IsCompleted); // Nobody hurries her: she may be typing her password.
        await leaves.CancelAsync();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => hers.WaitAsync(Patience));
    }

    [Fact]
    public async Task A_sign_in_that_blocks_its_thread_blocks_nobody_else()
    {
        using var hasBegun = new ManualResetEventSlim();
        using var goesOn = new ManualResetEventSlim();
        var provider = new ExternalAuthenticationProvider((Uri _, string[] _) =>
        {
            hasBegun.Set();
            goesOn.Wait(Patience); // Such as a token that the application waits for with .Result.
            return "token";
        });
        await using var sharePoint = SigningInWith(provider);
        await using var ann = sharePoint.CreateListContext();
        await using var bo = sharePoint.CreateListContext();
        var hers = Task.Run(() => ann.Notes.ToListAsync());
        Assert.True(hasBegun.Wait(Patience));
        using var limit = new CancellationTokenSource(TimeSpan.FromMilliseconds(200));

        var his = Task.Run(() => bo.Notes.ToListAsync(limit.Token));
        var isLetGo = await Task.WhenAny(his, Task.Delay(Patience / 2)) == his;

        goesOn.Set();
        Assert.True(isLetGo);
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => his);
        Assert.Single(await hers);
    }

    /// <summary>Whoever waited for the same answer goes on by themselves once it has come, whatever keeps the others, and whoever of them asked first.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_sign_in_that_blocks_its_thread_once_the_Lists_are_found_blocks_none_who_waited_for_them_too(bool annIsFirst)
    {
        var user = new AsyncLocal<string>();
        var areFound = false;
        using var goesOn = new ManualResetEventSlim();
        var provider = new ExternalAuthenticationProvider((Uri _, string[] _) =>
        {
            if (Volatile.Read(ref areFound) && user.Value == "Ann")
            {
                goesOn.Wait(Patience);
            }

            return "token";
        });
        await using var sharePoint = SigningInWith(provider);
        var isAsked = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var answers = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        sharePoint.AnswersAfter = url => url == "_api/$batch" && isAsked.TrySetResult() ? answers.Task : Task.CompletedTask;
        var asked = new Dictionary<string, Task<List<Note>>>();
        foreach (var name in annIsFirst ? new[] { "Ann", "Bo", "Cleo" } : ["Bo", "Ann", "Cleo"])
        {
            asked[name] = Task.Run(() => QueryAsync(name));
            await isAsked.Task.WaitAsync(Patience);
            await Task.Delay(200); // Until they wait for the first, in this order.
        }

        Volatile.Write(ref areFound, true);
        answers.SetResult();
        var others = Task.WhenAll(asked["Bo"], asked["Cleo"]);
        var areLetGo = await Task.WhenAny(others, Task.Delay(Patience / 4)) == others;

        var isHeld = !asked["Ann"].IsCompleted;
        goesOn.Set();
        Assert.True(areLetGo);
        Assert.True(isHeld);
        Assert.All(await Task.WhenAll(asked.Values), notes => Assert.Single(notes));

        async Task<List<Note>> QueryAsync(string name)
        {
            user.Value = name;
            await using var context = sharePoint.CreateListContext();
            return await context.Notes.ToListAsync();
        }
    }

    /// <summary>The columns of all Lists come along when the Lists are found, so whoever is the first to need those of another List has nobody wait for a sign-in.</summary>
    [Fact]
    public async Task A_sign_in_that_blocks_its_thread_blocks_none_who_need_the_columns_of_the_same_List()
    {
        var user = new AsyncLocal<string>();
        using var hasBegun = new ManualResetEventSlim();
        using var goesOn = new ManualResetEventSlim();
        var provider = new ExternalAuthenticationProvider((Uri _, string[] _) =>
        {
            if (user.Value == "Ann")
            {
                hasBegun.Set();
                goesOn.Wait(Patience);
            }

            return "token";
        });
        await using var sharePoint = SigningInWith(provider);
        GiveEachListAlone(sharePoint);
        user.Value = "Bo";
        await using var bo = sharePoint.CreateListContext();
        await bo.Notes.ToListAsync(); // Finds both Lists. He stays, so the next has a connection of its own.

        // Nobody has read the columns of the comments yet.
        var hers = Task.Run(() => QueryAsync("Ann", context => context.Comments.ToListAsync()));
        Assert.True(hasBegun.Wait(Patience));
        var his = Task.Run(() => QueryAsync("Cleo", context => context.Comments.ToListAsync()));
        var isLetGo = await Task.WhenAny(his, Task.Delay(Patience / 4)) == his;

        var isHeld = !hers.IsCompleted;
        goesOn.Set();
        Assert.True(isLetGo);
        Assert.True(isHeld);
        await Task.WhenAll(hers, his);

        async Task QueryAsync<T>(string name, Func<NotesContext, Task<List<T>>> query)
        {
            user.Value = name;
            await using var context = sharePoint.CreateListContext();
            Assert.Single(await query(context));
        }
    }

    /// <summary>A List Context sends a Site one request at a time, but nobody else is to wait for its queries.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task What_others_wait_for_does_not_queue_behind_the_first_ones_own_query(bool annLeaves)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        GiveEachListAlone(sharePoint);
        await using var ann = sharePoint.CreateListContext();
        await ann.Notes.ToListAsync(); // Nobody has read the columns of the comments yet.
        var (isSlow, answered) = (new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously), new TaskCompletionSource());
        sharePoint.AnswersAfter = url => url == Query && isSlow.TrySetResult() ? answered.Task : Task.CompletedTask;
        using var leaves = new CancellationTokenSource();
        var notes = ann.Notes.ToListAsync(leaves.Token);
        await isSlow.Task.WaitAsync(Patience);
        var comments = ann.Comments.ToListAsync(leaves.Token);
        if (annLeaves)
        {
            await leaves.CancelAsync();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Task.WhenAll(notes, comments).WaitAsync(Patience));
        }

        await using var bo = sharePoint.CreateListContext();
        Assert.Single(await bo.Comments.ToListAsync().WaitAsync(Patience));

        answered.SetResult();
        if (!annLeaves)
        {
            Assert.Single(await notes);
            Assert.Single(await comments);
        }
    }

    /// <summary>The columns came along when the Lists were looked up, so the others need not be sent for over a connection of their own.</summary>
    [Fact]
    public async Task Queries_on_several_Lists_at_once_take_no_request_more_than_one_after_another()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var (isAsked, answered) = (new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously), new TaskCompletionSource());
        sharePoint.AnswersAfter = url => url == Query && isAsked.TrySetResult() ? answered.Task : Task.CompletedTask;
        await using var context = sharePoint.CreateListContext();
        var notes = context.Notes.ToListAsync();
        await isAsked.Task.WaitAsync(Patience);

        var comments = context.Comments.ToListAsync();
        answered.SetResult();
        await notes;
        await comments;

        Assert.Equal(["_api/Web", "_api/Site", "_api/$batch", Query, Query], sharePoint.Sent);
    }

    /// <summary>PnP.Core keeps the properties of a Web where the first List that is loaded writes too, so whoever read the time zone at that moment could find that there was none.</summary>
    [Fact]
    public async Task The_time_zone_of_a_Site_is_read_when_it_is_opened_and_not_while_a_List_is_loaded()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        var context = await sharePoint.CreatePnPContextAsync();
        using var site = new PnPCoreSite(context, TimeProvider.System);

        sharePoint.AnswerAlone = _ => (HttpStatusCode.OK, """{"Id":"00000000-0000-0000-0000-000000000000","RegionalSettings":{"TimeZone":{"Id":3}}}""");
        await context.Web.LoadAsync(web => web.RegionalSettings);

        Assert.Equal((3, 93), (context.Web.RegionalSettings.TimeZone.Id, site.TimeZone));
    }

    /// <summary>So that each List costs a request of its own, and the first to need one is the one who sends it.</summary>
    private static void GiveEachListAlone(HttpSharePoint sharePoint)
    {
        sharePoint.AnswerAlone = _ => null;
        sharePoint.Lists[ReusedConnectionTests.NotesId] =
            HttpSharePoint.ListOf(ReusedConnectionTests.NotesId, new("Title", FieldType.Text), new("Amount", FieldType.Number));
        sharePoint.Lists[ReusedConnectionTests.CommentsId] = ReusedConnectionTests.Comments;
    }

    private static HttpSharePoint SigningIn(Func<Task> before, Action<PnPCoreOptions>? configure = null) => SigningInWith(new SignsIn(before), configure);

    private static HttpSharePoint SigningInWith(IAuthenticationProvider provider, Action<PnPCoreOptions>? configure = null) =>
        ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services => services.PostConfigure<PnPCoreOptions>(options =>
        {
            configure?.Invoke(options);
            options.DefaultAuthenticationProvider = provider;
        })));

    /// <summary>Has a user sign in before every request, as a provider does that gets each token from somewhere.</summary>
    private sealed class SignsIn(Func<Task> before) : IAuthenticationProvider
    {
        public async Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) =>
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await GetAccessTokenAsync(resource));

        public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) => GetAccessTokenAsync(resource);

        public async Task<string> GetAccessTokenAsync(Uri resource)
        {
            await before();
            return "token";
        }
    }
}
