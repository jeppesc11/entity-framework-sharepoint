using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Time.Testing;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The requests that one List Context saves the next, with PnP.Core over a stubbed connection: the Site it opened, and the Lists it loaded there, are
/// handed on. Without that, every List Context takes one more request for each List it queries, for the columns PnP.Core reads the items by.
/// </summary>
public sealed class ReusedConnectionTests
{
    private const string LoadsAList = "_api/web/lists";
    private const string FindsTheLists = "_api/$batch";
    private const string Asks = "_vti_bin/client.svc/ProcessQuery";

    internal static readonly Guid NotesId = new("11111111-1111-1111-1111-111111111111");

    internal static readonly Guid CommentsId = new("44444444-4444-4444-4444-444444444444");

    /// <summary>The List of comments, as SharePoint gives it to PnP.Core.</summary>
    internal static readonly string Comments = HttpSharePoint.ListOf(CommentsId, new("Title", FieldType.Text), new("CommentNote", FieldType.Lookup));

    [Fact]
    public async Task The_next_List_Context_on_a_Site_sends_nothing_but_its_queries()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());

        await ReadAsync(sharePoint);
        var first = sharePoint.Sent.ToList();
        sharePoint.Sent.Clear();
        await ReadAsync(sharePoint);
        await ReadAsync(sharePoint);

        Assert.Equal(["_api/Web", "_api/Site", "_api/$batch", Asks], first);
        Assert.Equal([Asks, Asks], sharePoint.Sent);
    }

    /// <summary>They are kept for as long as the application signs in with the same provider, though by nothing but that.</summary>
    [Fact]
    public async Task A_garbage_collection_takes_no_connection_away_from_the_next_List_Context()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        await ReadAsync(sharePoint);
        sharePoint.Sent.Clear();

        GC.Collect();
        await ReadAsync(sharePoint);

        Assert.Equal([Asks], sharePoint.Sent);
    }

    /// <summary>Each Site goes by the columns of its own Lists, and those come with the batch that finds the Lists.</summary>
    [Fact]
    public async Task Another_Site_of_the_Site_Role_takes_no_more_requests_to_open_than_the_first()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());

        await ReadAsync(sharePoint);
        await ReadAsync(sharePoint, site: new Uri("https://contoso.sharepoint.com/sites/another"));

        string[] opening = ["_api/Web", "_api/Site", "_api/$batch", Asks];
        Assert.Equal([.. opening, .. opening], sharePoint.Sent);
    }

    [Fact]
    public async Task List_Contexts_open_at_the_same_time_have_a_connection_each()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        await using var first = sharePoint.CreateListContext();
        await first.Notes.ToListAsync();
        sharePoint.Sent.Clear();

        await using var second = sharePoint.CreateListContext();
        await second.Notes.ToListAsync();
        await first.Notes.ToListAsync();
        await second.Notes.ToListAsync();

        Assert.Equal([LoadsAList, Asks, Asks, Asks], sharePoint.Sent);
    }

    /// <summary>PnP.Core keeps the request that has failed, as it does that by which the library then looks whether there is another List. Sent again along with that of the next List Context, it had PnP.Core say that there is no such List.</summary>
    [Fact]
    public async Task A_connection_over_which_a_List_could_not_be_loaded_loads_it_for_the_next_List_Context()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        await using var other = sharePoint.CreateListContext();
        await other.Notes.ToListAsync();
        sharePoint.Sent.Clear();
        sharePoint.Refuses = _ => (HttpStatusCode.InternalServerError, null);
        await using (var refused = sharePoint.CreateListContext())
        {
            await Assert.ThrowsAsync<SharePointRestServiceException>(() => refused.Notes.ToListAsync());
        }

        sharePoint.Refuses = _ => null;
        await ReadAsync(sharePoint);

        Assert.Equal([LoadsAList, FindsTheLists, LoadsAList, Asks], sharePoint.Sent);
    }

    /// <summary>The request for the List that failed would otherwise be sent again along with that for another, which then fails too.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task While_SharePoint_cannot_give_one_List_another_is_read_and_nothing_asks_for_the_first(bool bySameListContext)
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        await using var other = sharePoint.CreateListContext();
        await other.Notes.ToListAsync();
        sharePoint.Refuses = _ => sharePoint.QueryStrings.Last().Contains($"{CommentsId}", StringComparison.Ordinal) ? (HttpStatusCode.InternalServerError, null) : null;
        sharePoint.Answer = request => request.Url.Contains($"{CommentsId}", StringComparison.Ordinal) ? (HttpStatusCode.InternalServerError, "") : (HttpStatusCode.NoContent, "");
        await using var failed = sharePoint.CreateListContext();
        await Assert.ThrowsAsync<SharePointRestServiceException>(() => failed.Comments.ToListAsync());
        sharePoint.Sent.Clear();
        sharePoint.QueryStrings.Clear();
        sharePoint.Batched.Clear();

        if (bySameListContext)
        {
            Assert.Equal("A", Assert.Single(await failed.Notes.ToListAsync()).Title);
        }
        else
        {
            await failed.DisposeAsync();
            await ReadAsync(sharePoint);
        }

        Assert.Equal([LoadsAList, Asks], sharePoint.Sent);
        Assert.DoesNotContain(sharePoint.QueryStrings, query => query.Contains($"{CommentsId}", StringComparison.Ordinal));
        Assert.Empty(sharePoint.Batched);
    }

    /// <summary>PnP.Core's contexts are not thread-safe, so two that use the same one would get each other's answers.</summary>
    [Fact]
    public async Task A_connection_disposed_twice_goes_to_one_List_Context_all_the_same()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        var notes = new ResolvedList(NotesId, ListIdentity.Url("Lists/Notes"));
        var connection = await sharePoint.CreateGateway().ConnectAsync(HttpSharePoint.Site, CancellationToken.None);
        connection.Dispose();
        connection.Dispose();
        sharePoint.Sent.Clear();

        foreach (var gateway in new[] { sharePoint.CreateGateway(), sharePoint.CreateGateway() })
        {
            await gateway.ConnectAsync(HttpSharePoint.Site, CancellationToken.None);
            await gateway.LoadSchemaAsync(HttpSharePoint.Site, notes, again: false, kept: null, CancellationToken.None);
        }

        Assert.Equal([LoadsAList, LoadsAList], sharePoint.Sent);
    }

    /// <summary>What was loaded before has the columns as they were, whether it is idle or the List Context has loaded it itself. If they are the same, it is as good as before.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_List_whose_schema_is_read_again_is_loaded_again_and_nobody_gets_it_as_it_was_if_that_was_another(bool hasChanged)
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        var clock = new FakeTimeProvider(DateTimeOffset.UtcNow);
        await using var context = sharePoint.CreateListContext(options => options.UseClock(clock));
        await context.Notes.ToListAsync();
        await ReadAsync(sharePoint, clock);
        sharePoint.Sent.Clear();
        if (hasChanged)
        {
            GiveNotes(sharePoint, new("Title", FieldType.Text) { Required = true }, new("Amount", FieldType.Number));
        }

        clock.Advance(ListContextOptions.DefaultSchemaLifetime);
        await context.Notes.ToListAsync();
        Assert.Equal([FindsTheLists, LoadsAList, Asks], sharePoint.Sent);
        await context.DisposeAsync();
        sharePoint.Sent.Clear();

        // The next one gets what was loaded then. For the one after it there is only a connection that has been idle since before.
        await using var next = sharePoint.CreateListContext(options => options.UseClock(clock));
        await next.Notes.ToListAsync();
        await ReadAsync(sharePoint, clock);
        Assert.Equal(hasChanged ? [Asks, LoadsAList, Asks] : [Asks, Asks], sharePoint.Sent);
    }

    /// <summary>He may read their ids, and no more. The Lists that others have loaded are as good as before he asked.</summary>
    [Fact]
    public async Task One_who_is_refused_the_columns_of_a_List_costs_nobody_else_a_request()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        await using var ann = sharePoint.CreateListContext();
        await ann.Notes.ToListAsync(); // The ids of both Lists are known now. She stays, so the next has a connection of its own.
        await ReadAsync(sharePoint);
        sharePoint.Refuses = url => url == LoadsAList && sharePoint.QueryStrings.Last().Contains($"{CommentsId}", StringComparison.Ordinal) ? (HttpStatusCode.Forbidden, null) : null;
        var answer = sharePoint.Answer;
        sharePoint.Answer = request => request.Url.Contains("NoteComments", StringComparison.Ordinal) ? (HttpStatusCode.Forbidden, "{}") : answer(request); // If he looks the Lists up again.
        for (var i = 0; i < 3; i++)
        {
            await using (var bo = sharePoint.CreateListContext())
            {
                await Assert.ThrowsAnyAsync<Exception>(() => bo.Comments.ToListAsync());
            }

            sharePoint.Sent.Clear();
            await ReadAsync(sharePoint);
            Assert.Equal([Asks], sharePoint.Sent);
        }
    }

    /// <summary>The library reads the columns again before it refuses what a user has typed, since they may have changed.</summary>
    [Fact]
    public async Task A_value_that_is_refused_costs_nobody_else_a_request()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        GiveNotes(sharePoint, new("Title", FieldType.Choice) { Choices = ["A"] }, new("Amount", FieldType.Number));
        await ReadFourAtOnceAsync();

        await using (var context = sharePoint.CreateListContext())
        {
            context.Notes.Add(new Note { Title = "Draft" });
            await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        }

        sharePoint.Sent.Clear();
        await ReadFourAtOnceAsync();
        Assert.Equal([Asks, Asks, Asks, Asks], sharePoint.Sent);

        async Task ReadFourAtOnceAsync()
        {
            var contexts = Enumerable.Range(0, 4).Select(_ => sharePoint.CreateListContext()).ToList();
            foreach (var context in contexts)
            {
                await context.Notes.ToListAsync();
            }

            foreach (var context in contexts)
            {
                await context.DisposeAsync();
            }
        }
    }

    /// <summary>
    /// As by a List Context that validated its model long before its first query, which looks for the ids of the Lists. The columns that come with those count, and
    /// not the ones that the connection has had since then.
    /// </summary>
    [Fact]
    public async Task A_List_that_is_found_again_over_a_connection_has_the_columns_that_it_has_by_then()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        var gateway = sharePoint.CreateGateway();
        await gateway.ConnectAsync(HttpSharePoint.Site, CancellationToken.None);
        ListIdentity[] lists = [ListIdentity.Url("Lists/Notes"), ListIdentity.Url("Lists/NoteComments")];
        await gateway.ResolveListsAsync(HttpSharePoint.Site, lists, CancellationToken.None);

        GiveNotes(sharePoint, new("Title", FieldType.Text), new("Amount", FieldType.Number), new("Added", FieldType.Text));
        var found = await gateway.ResolveListsAsync(HttpSharePoint.Site, lists, CancellationToken.None);
        sharePoint.Sent.Clear();
        var schema = await gateway.LoadSchemaAsync(HttpSharePoint.Site, found[0], again: false, kept: null, CancellationToken.None);

        Assert.Equal(["Title", "Amount", "Added"], schema!.Columns.Select(column => column.InternalName));
        Assert.Empty(sharePoint.Sent);
    }

    /// <summary>
    /// A web API may read and save as the user who calls it, such as with PnP.Core's <c>OnBehalfOfAuthenticationProvider</c>. All sign in by that one, which
    /// asks for each request whose it is, and so whoever opened the connection must not matter.
    /// </summary>
    [Fact]
    public async Task A_connection_sends_each_request_as_the_user_it_is_for()
    {
        var user = new AsyncLocal<string>();
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        sharePoint.User = () => user.Value!;

        foreach (var name in new[] { "Ann", "Bo", "Ann" })
        {
            user.Value = name;
            sharePoint.Sent.Clear();
            sharePoint.SentAs.Clear();
            await ReadAndSaveAsync(sharePoint, name);
            Assert.All(sharePoint.SentAs, sent => Assert.Equal(name, sent.User));
        }

        Assert.Equal([Asks, "_api/$batch"], sharePoint.Sent); // Over the connection that Bo used, and Ann opened.
    }

    [Fact]
    public async Task Requests_of_many_users_at_the_same_time_are_each_sent_as_their_own()
    {
        var user = new AsyncLocal<string>();
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        sharePoint.User = () => user.Value!;

        await Task.WhenAll(Enumerable.Range(0, 200).Select(number => Task.Run(async () =>
        {
            user.Value = $"user{number % 20}.";
            await ReadAndSaveAsync(sharePoint, user.Value);
        })));

        var theirs = sharePoint.SentAs.Where(sent => sent.Body.Contains("user", StringComparison.Ordinal)).ToList();
        Assert.Equal(400, theirs.Count); // A query and a save each. Opening the Site and loading the List say nothing of whom they are for.
        Assert.All(theirs, sent => Assert.Contains(sent.User!, sent.Body));
        Assert.InRange(sharePoint.Sent.Count, 402, 700); // Most came over a connection that another had opened.
    }

    /// <summary>As in a job of an application that signs in as whoever sends it a web request. It must not go on as the last one who did.</summary>
    [Fact]
    public async Task Where_there_is_nobody_to_sign_in_a_query_and_a_save_fail_and_nothing_is_sent()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        await ReadAndSaveAsync(sharePoint, "Ann");
        sharePoint.Sent.Clear();
        sharePoint.User = () => throw new InvalidOperationException("There is no web request.");

        await using var context = sharePoint.CreateListContext();
        var ofQuery = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        context.Notes.Add(new Note { Title = "A" });
        var ofSave = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal("There is no web request.", ofQuery.Message);
        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(ofSave.Changes).Outcome);
        Assert.Empty(sharePoint.Sent);
    }

    private static async Task ReadAndSaveAsync(HttpSharePoint sharePoint, string name)
    {
        await using var context = sharePoint.CreateListContext();
        await context.Notes.Where(note => note.Title == name).ToListAsync();
        context.Notes.Add(new Note { Title = name });
        await context.SaveChangesAsync();
    }

    /// <summary>It may open each context for one user, whom nobody else may read as.</summary>
    [Fact]
    public async Task What_a_factory_of_the_applications_own_opens_is_handed_on_to_nobody()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts(services => services.AddTransient<IPnPContextFactory, DerivedContextFactory>()));
        await ReadAsync(sharePoint);
        sharePoint.Sent.Clear();

        await ReadAsync(sharePoint);

        Assert.Equal(["_api/Web", "_api/Site", LoadsAList, Asks], sharePoint.Sent);
    }

    /// <summary>PnP.Core keeps what a context has read until it sends its next batch, and one that is handed on may wait for minutes.</summary>
    [Fact]
    public async Task What_has_been_read_does_not_stay_in_memory_until_the_connection_is_used_again()
    {
        await using var sharePoint = Serving(HttpSharePoint.ForListContexts());
        var note = sharePoint.Items;
        sharePoint.Items = $$"""{"_ObjectType_":"SP.ListItem","Id":1,"Title":"{{new string('x', 2_000_000)}}"}""";
        await using (var context = sharePoint.CreateListContext())
        {
            await context.Notes.ToListAsync();
        }

        sharePoint.Items = note;
        sharePoint.Sent.Clear();
        var next = sharePoint.CreateGateway();
        using var connection = await next.ConnectAsync(HttpSharePoint.Site, CancellationToken.None);

        Assert.Empty(sharePoint.Sent);
        Assert.Empty(LargeObjects.HeldBy(connection));
    }

    /// <summary>Gives it the Lists of <see cref="NotesContext"/>, and a note that every query finds.</summary>
    internal static HttpSharePoint Serving(HttpSharePoint sharePoint)
    {
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":1,"Title":"A","Amount":2.5}""";
        GiveNotes(sharePoint, new("Title", FieldType.Text), new("Amount", FieldType.Number));
        return sharePoint;
    }

    /// <summary>The columns that the List of notes has from now on.</summary>
    internal static void GiveNotes(HttpSharePoint sharePoint, params HttpSharePoint.Field[] columns)
    {
        var notes = HttpSharePoint.ListOf(NotesId, columns);
        sharePoint.Answer = request => request.Method == "POST"
            ? (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":2}""")
            : (HttpStatusCode.OK, request.Url.Contains("NoteComments", StringComparison.Ordinal) ? Comments : notes);
        sharePoint.AnswerAlone = path =>
            path.EndsWith(LoadsAList, StringComparison.Ordinal) ? (HttpStatusCode.OK, $$"""{"value":[{{notes}}]}""")
            : path.EndsWith("/getlist('/sites/a/Lists/Notes')", StringComparison.Ordinal) ? (HttpStatusCode.OK, notes)
            : path.EndsWith($"{LoadsAList}/getbytitle('Notes')", StringComparison.Ordinal) ? (HttpStatusCode.OK, notes)
            : null;
    }

    private static async Task ReadAsync(HttpSharePoint sharePoint, TimeProvider? clock = null, Uri? site = null)
    {
        await using var context = sharePoint.CreateListContext(options => options.UseClock(clock ?? TimeProvider.System).BindSiteRole("CustomerSite", site ?? HttpSharePoint.Site));
        var note = Assert.Single(await context.Notes.ToListAsync());
        Assert.Equal((1, "A", 2.5), (note.Id, note.Title, note.Amount));
    }
}
