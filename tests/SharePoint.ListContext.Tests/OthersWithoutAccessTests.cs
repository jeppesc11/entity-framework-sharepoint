using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Time.Testing;
using PnP.Core;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What becomes of a user who has access when others come at the same moment who have none, with PnP.Core over a stubbed connection. What the library needs of a Site before the first
/// query it asks for once, as the one who came first, and all who wait share the answer.
/// </summary>
public sealed class OthersWithoutAccessTests
{
    private const string OpensTheSite = "_api/Web";
    private const string FindsTheLists = "_api/$batch";

    /// <summary>What finds the notes when they are the only List left to find. PnP.Core sends that by itself.</summary>
    private const string FindsTheNotes = "_api/web/getlist('/sites/a/Lists/Notes')";

    private const string LoadsTheNotes = "_api/web/lists";
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    /// <summary>Far more than anything here takes, unless somebody waits for what does not come.</summary>
    private static readonly TimeSpan Patience = TimeSpan.FromSeconds(60);

    /// <summary>Tells the library how old what it has kept is.</summary>
    private readonly FakeTimeProvider _clock = new(DateTimeOffset.UtcNow);

    /// <summary>What SharePoint refuses those who have no access. Each is something that the library asks for once, for all who wait.</summary>
    public enum Refused
    {
        ANewSite,

        /// <summary>A Site is opened anew after two minutes.</summary>
        AKnownSite,

        /// <summary>To those who may not see a List, SharePoint says that there is none.</summary>
        TheList,

        /// <summary>The columns are read again after ten minutes.</summary>
        ItsColumns,
    }

    [Theory]
    [InlineData(Refused.ANewSite, 2)]
    [InlineData(Refused.ANewSite, 10)]
    [InlineData(Refused.AKnownSite, 2)]
    [InlineData(Refused.AKnownSite, 10)]
    [InlineData(Refused.TheList, 2)]
    [InlineData(Refused.TheList, 10)]
    [InlineData(Refused.ItsColumns, 2)]
    [InlineData(Refused.ItsColumns, 10)]
    public async Task The_one_who_has_access_gets_the_items_and_each_of_the_others_an_error_of_their_own(Refused refused, int others)
    {
        await using var sharePoint = Application();
        var users = await ComeAsync(sharePoint, refused, others + 1, withoutAccess: others);

        var errors = await users.ReadAsync();

        Assert.Equal(users.Refused.Order(), errors.Keys.Order());
        Assert.Equal(others, errors.Count);
        Assert.All(errors.Values, error => AssertSays(refused, error));
    }

    /// <summary>SharePoint may have failed for everybody, and then hundreds would send requests at once.</summary>
    [Theory]
    [InlineData(Refused.ANewSite)]
    [InlineData(Refused.AKnownSite)]
    [InlineData(Refused.TheList)]
    public async Task When_only_the_first_is_refused_all_the_others_share_the_second_answer(Refused refused)
    {
        await using var sharePoint = Application();
        var users = await ComeAsync(sharePoint, refused, count: 11, withoutAccess: 1);

        var errors = await users.ReadAsync();

        AssertSays(refused, Assert.Single(errors).Value);
        Assert.Equal(2, sharePoint.Sent.Count(url => IsAskedFor(refused, url)));
    }

    /// <summary>Otherwise everybody who has access would first wait for others in vain, for as long as somebody without comes along.</summary>
    [Theory]
    [InlineData(Refused.ANewSite)]
    [InlineData(Refused.AKnownSite)]
    [InlineData(Refused.TheList)]
    [InlineData(Refused.ItsColumns)]
    public async Task What_the_one_who_has_access_was_told_is_there_for_the_next_though_somebody_else_is_asking_again(Refused refused)
    {
        await using var sharePoint = Application();
        var users = await ComeAsync(sharePoint, refused, count: 3, withoutAccess: 2);
        var latecomer = Task.CompletedTask;
        await users.ReadAsync(beforeTheLastAnswers: () =>
        {
            _clock.Advance(TimeSpan.FromSeconds(1));
            latecomer = users.ReadLateAsync();
            return users.LatecomerHasAsked;
        });
        sharePoint.Sent.Clear();

        // The first of them gets the connection of the one who has access, who gave it back last. The other gets one of its own, over which it loads the List.
        await using var next = CreateListContext(sharePoint);
        await next.Notes.ToListAsync().WaitAsync(Patience);
        await ReadAsync(sharePoint).WaitAsync(Patience);

        // When somebody has the columns read again, nobody gets a connection from before that. So there the first loads the List too.
        string[] first = refused == Refused.ItsColumns ? [LoadsTheNotes, Query] : [Query];
        Assert.Equal([.. first, LoadsTheNotes, Query], sharePoint.Sent);
        Assert.False(latecomer.IsCompleted);
        users.AnswerTheLatecomer();
        await latecomer.WaitAsync(Patience);
    }

    private HttpSharePoint Application() =>
        ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services => services.AddSingleton(new PnPCoreMetadataScope(_clock))));

    private NotesContext CreateListContext(HttpSharePoint sharePoint) => sharePoint.CreateListContext(options => options.UseClock(_clock));

    private async Task ReadAsync(HttpSharePoint sharePoint)
    {
        await using var context = CreateListContext(sharePoint);
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    /// <summary>Has users come when the library has to ask for something, which SharePoint refuses some of them.</summary>
    private async Task<Users> ComeAsync(HttpSharePoint sharePoint, Refused refused, int count, int withoutAccess)
    {
        if (refused is Refused.AKnownSite or Refused.ItsColumns)
        {
            await ReadAsync(sharePoint);
            _clock.Advance(refused == Refused.AKnownSite ? PnPContextTemplates.Lifetime : ListContextOptions.DefaultSchemaLifetime);
            sharePoint.Sent.Clear();
        }

        var users = new Users(sharePoint, () => CreateListContext(sharePoint), count, withoutAccess, url => IsAskedFor(refused, url));
        var status = refused == Refused.TheList ? HttpStatusCode.NotFound : HttpStatusCode.Forbidden;
        sharePoint.Refuses = url => url != FindsTheLists && IsAskedFor(refused, url) && !users.HasAccess() ? (status, null) : null;
        var answer = sharePoint.Answer;
        sharePoint.Answer = request => refused == Refused.TheList && request.Url.StartsWith(FindsTheNotes, StringComparison.Ordinal) && !users.HasAccess()
            ? (status, HttpSharePoint.Error("-2130575322, System.IO.FileNotFoundException", "File Not Found."))
            : answer(request);
        return users;
    }

    /// <summary>Whether it is with this request, by its URL from the Site's, that the library asks for what SharePoint refuses some.</summary>
    private static bool IsAskedFor(Refused refused, string url) =>
        refused switch
        {
            Refused.TheList => url is FindsTheLists or FindsTheNotes,
            Refused.ItsColumns => url == LoadsTheNotes,
            _ => url == OpensTheSite,
        };

    private static void AssertSays(Refused refused, Exception error)
    {
        if (refused == Refused.TheList)
        {
            Assert.IsType<InvalidOperationException>(error);
            Assert.Equal(
                $"List Lists/Notes of Entity 'Note' (Site Role CustomerSite) does not exist on Site {HttpSharePoint.Site}, or whoever is signed in may have no access to it.",
                error.Message);
            return;
        }

        var said = Assert.IsType<SharePointRestError>(Assert.IsType<SharePointRestServiceException>(error).Error);
        Assert.Equal((int)HttpStatusCode.Forbidden, said.HttpResponseCode);
    }

    /// <summary>
    /// Users who read the notes at the same moment, each in a flow of their own, as web requests are. SharePoint answers the first of them once all have come, the second once all the
    /// others wait for that answer, and those who are left once each has asked for themselves. .NET tells when a thread takes up a flow and when it lets go of it, so the test knows
    /// that without going by time.
    /// </summary>
    private sealed class Users
    {
        private const string Latecomer = "Latecomer";

        private readonly object _sync = new();
        private readonly Func<NotesContext> _createListContext;
        private readonly IReadOnlyList<string> _names;
        private readonly int _withoutAccess;

        /// <summary>Whose flow this is, or <c>null</c> for anybody else's.</summary>
        private readonly AsyncLocal<string?> _user;

        private readonly HashSet<string> _asked = [];
        private readonly HashSet<string> _refused = [];

        /// <summary>Whom a thread has let go of since the first answer. They have seen that it will not do, and that somebody else is asking.</summary>
        private readonly HashSet<string> _waiting = [];

        private readonly TaskCompletionSource _first = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _second = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _allHaveAsked = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _last = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _lateHasAsked = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _late = new(TaskCreationOptions.RunContinuationsAsynchronously);

        /// <param name="sharePoint">SharePoint.</param>
        /// <param name="createListContext">Creates a List Context for one of them.</param>
        /// <param name="count">How many they are.</param>
        /// <param name="withoutAccess">How many of them have no access.</param>
        /// <param name="isAnsweredInTurn">Whether a request, by its URL from the Site's, is answered as above. Any other is answered at once.</param>
        public Users(HttpSharePoint sharePoint, Func<NotesContext> createListContext, int count, int withoutAccess, Func<string, bool> isAnsweredInTurn)
        {
            _createListContext = createListContext;
            _names = Enumerable.Range(1, count).Select(number => $"User {number}").ToList();
            _withoutAccess = withoutAccess;
            _user = new AsyncLocal<string?>(TakenUpOrLetGoOf);
            sharePoint.AnswersAfter = url => isAnsweredInTurn(url) ? ItsTurn() : Task.CompletedTask;
        }

        /// <summary>Whom SharePoint has refused.</summary>
        public IReadOnlyCollection<string> Refused => _refused;

        /// <summary>
        /// Whether the one who asks SharePoint has access. Those who ask first have none. So whoever is quicker than the one who has access is somebody who has none, however .NET goes
        /// about it.
        /// </summary>
        public bool HasAccess()
        {
            lock (_sync)
            {
                if (_refused.Count < _withoutAccess)
                {
                    _refused.Add(_user.Value!);
                }

                return !_refused.Contains(_user.Value!);
            }
        }

        /// <summary>Has all of them read the notes, and returns the errors of those who could not.</summary>
        /// <param name="beforeTheLastAnswers">
        /// What happens when those who are left have asked for themselves, before SharePoint answers. Those whom it has refused have given their connections back by then: on a busy machine that
        /// can take them longer than the others take to get their answers.
        /// </param>
        public async Task<IReadOnlyDictionary<string, Exception>> ReadAsync(Func<Task>? beforeTheLastAnswers = null)
        {
            var reads = _names.ToDictionary(name => name, ReadAsAsync);
            var all = Task.WhenAll(reads.Values);
            lock (_sync)
            {
                _waiting.Clear();
            }

            _first.SetResult();
            await Task.WhenAny(all, _allHaveAsked.Task).WaitAsync(Patience);
            await Task.WhenAny(Task.WhenAll(RefusedSoFar().Select(name => reads[name]))).WaitAsync(Patience);
            await (beforeTheLastAnswers?.Invoke() ?? Task.CompletedTask).WaitAsync(Patience);
            _last.SetResult();
            await Task.WhenAny(all).WaitAsync(Patience);
            return reads.Where(read => read.Value.IsFaulted).ToDictionary(read => read.Key, read => read.Value.Exception!.InnerException!);
        }

        /// <summary>Has one more read the notes, whom SharePoint answers when the test says so.</summary>
        public Task ReadLateAsync() => ReadAsAsync(Latecomer);

        /// <summary>Completes once the latecomer's request has reached SharePoint.</summary>
        public Task LatecomerHasAsked => _lateHasAsked.Task;

        public void AnswerTheLatecomer() => _late.SetResult();

        private List<string> RefusedSoFar()
        {
            lock (_sync)
            {
                return [.. _refused];
            }
        }

        private async Task ReadAsAsync(string name)
        {
            _user.Value = name;
            await using var context = _createListContext();
            Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
        }

        private Task ItsTurn() =>
            _user.Value switch
            {
                null => Task.CompletedTask,
                Latecomer => TurnOfTheLatecomer(),
                var user => TurnOf(user),
            };

        private Task TurnOfTheLatecomer()
        {
            _lateHasAsked.TrySetResult();
            return _late.Task;
        }

        private Task TurnOf(string user)
        {
            lock (_sync)
            {
                _asked.Add(user);
                AnswerTheSecondOnceAllOthersWait();
                if (_asked.Count == _names.Count)
                {
                    _allHaveAsked.TrySetResult();
                }

                return _asked.Count switch
                {
                    1 => _first.Task,
                    2 => _second.Task,
                    _ => _last.Task,
                };
            }
        }

        private void TakenUpOrLetGoOf(AsyncLocalValueChangedArgs<string?> change)
        {
            if (change is not { ThreadContextChanged: true, PreviousValue: { } letGoOf })
            {
                return;
            }

            lock (_sync)
            {
                _waiting.Add(letGoOf);
                AnswerTheSecondOnceAllOthersWait();
            }
        }

        private void AnswerTheSecondOnceAllOthersWait()
        {
            if (_asked.Count == 2 && _names.Except(_asked).All(_waiting.Contains))
            {
                _second.TrySetResult();
            }
        }
    }
}
