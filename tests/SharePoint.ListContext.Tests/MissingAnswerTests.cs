using System.Net;
using System.Text.RegularExpressions;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A response with the status of a success that does not have what was asked for, as from a proxy on the way. PnP.Core passes over it, and what it then has looks like a List without items.
/// Nobody has seen SharePoint answer so.
/// </summary>
public sealed class MissingAnswerTests
{
    private const string Queries = "_vti_bin/client.svc/ProcessQuery";

    private const string Batches = "_api/$batch";

    private const string NotesDoNotExist = "List Lists/Notes of Entity 'Note' (Site Role CustomerSite) does not exist on Site https://contoso.sharepoint.com/sites/a";

    private const string QueryIsUnanswered = "SharePoint's answer to a query on List Lists/Notes on Site https://contoso.sharepoint.com/sites/a (Entity 'Note') is missing";

    public static TheoryData<string> WithoutTheResult =>
    [
        "",
        """[{"ErrorInfo":null}]""",
        """[{"ErrorInfo":null},5,null]""",
        """[{"ErrorInfo":null},5,{"_ObjectType_":"SP.ListItemCollection","_Child_Items_":null}]""",
        "{}",
        "null",
        "<html><body>Please sign in</body></html>",
    ];

    [Theory]
    [MemberData(nameof(WithoutTheResult))]
    public async Task Every_way_to_query_throws_when_the_answer_does_not_have_the_result_and_the_next_query_works(string body)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        Func<Task>[] ways =
        [
            () => context.Notes.ToListAsync(),
            () => context.Notes.AnyAsync(note => note.Title == "Fabrikam"),
            () => context.Notes.FirstOrDefaultAsync(),
            () => context.Notes.FindAsync(1),
            async () =>
            {
                await foreach (var _ in context.Notes.AsAsyncEnumerable())
                {
                }
            },
        ];

        foreach (var query in ways)
        {
            sharePoint.ComesInstead = url => url == Queries ? body : null;
            var error = await Assert.ThrowsAsync<InvalidOperationException>(query);
            Assert.StartsWith(QueryIsUnanswered, error.Message);

            sharePoint.ComesInstead = _ => null;
            sharePoint.SentAs.Clear();
            Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
            Assert.Single(Regex.Matches(Assert.Single(sharePoint.SentAs).Body, "<Query Id=")); // PnP.Core does not send the first one again along with it.
        }
    }

    [Theory]
    [MemberData(nameof(WithoutTheResult))]
    public async Task A_query_throws_when_only_the_answer_with_its_second_page_does_not_have_the_result_and_the_next_query_works(string body)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.NextPages = [Item(2, "B"), Item(3, "C")];
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);

        var page = 0;
        sharePoint.ComesInstead = url => url == Queries && ++page == 2 ? body : null;
        var list = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());

        page = 0;
        var streamed = new List<string?>();
        var stream = await Assert.ThrowsAsync<InvalidOperationException>(async () =>
        {
            await foreach (var note in context.Notes.AsAsyncEnumerable())
            {
                streamed.Add(note.Title);
            }
        });

        Assert.All([list, stream], error => Assert.StartsWith(QueryIsUnanswered, error.Message));
        Assert.Equal(["A"], streamed);
        Assert.Equal(["A", "B", "C"], (await context.Notes.ToListAsync()).Select(note => note.Title));
    }

    /// <summary>SharePoint filters a large List a part at a time, so a page may have no items though the next one has.</summary>
    [Fact]
    public async Task A_List_without_items_and_a_page_without_any_are_read_as_they_are()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.NextPages = ["", Item(3, "C")];
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);

        Assert.Equal(["A", "C"], (await context.Notes.ToListAsync()).Select(note => note.Title));

        (sharePoint.Items, sharePoint.NextPages) = ("", []);
        Assert.Empty(await context.Notes.ToListAsync());
        Assert.False(await context.Notes.AnyAsync(note => note.Title == "Fabrikam"));
        Assert.Null(await context.Notes.FindAsync(1));
    }

    [Fact]
    public async Task What_SharePoint_refuses_is_no_missing_answer()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);

        sharePoint.ComesInstead = url => url == Queries ? Refusal(-2147024860, "Microsoft.SharePoint.SPQueryThrottledException") : null;
        await Assert.ThrowsAsync<ListViewThresholdException>(() => context.Notes.OrderBy(note => note.Title).ToListAsync());

        sharePoint.ComesInstead = url => url == Queries ? Refusal(-2147024749, "Microsoft.SharePoint.SPQueryThrottledException") : null;
        await Assert.ThrowsAsync<NotSupportedException>(() => context.Notes.ToListAsync());

        sharePoint.ComesInstead = url => url == Queries ? Refusal(-2146232832, "Microsoft.SharePoint.SPException") : null;
        await Assert.ThrowsAsync<PnP.Core.CsomServiceException>(() => context.Notes.ToListAsync());
    }

    [Theory]
    [InlineData("")]
    [InlineData("{}")]
    [InlineData("<html><body>Please sign in</body></html>")]
    public async Task A_query_a_validation_and_a_save_say_so_when_the_answer_about_all_Lists_of_a_Site_is_missing_and_the_next_query_works(string body)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.ComesInstead = url => url == Batches ? body : null;
        await using var context = sharePoint.CreateListContext();

        var query = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        var validation = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        context.Notes.Add(new Note { Title = "B" });
        var save = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.All([query, validation, save.InnerException!], error => Assert.StartsWith(ListsAreUnanswered(2, 2), error.Message));
        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(save.Changes).Outcome);
        sharePoint.ComesInstead = _ => null;
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    /// <summary>PnP.Core throws a <see cref="KeyNotFoundException"/> from inside when a response comes to its end without an answer.</summary>
    [Fact]
    public async Task A_query_says_so_too_when_the_response_about_all_Lists_has_no_answer_in_it()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.LeavesOut = _ => true;
        await using var context = sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());

        Assert.StartsWith(ListsAreUnanswered(2, 2), error.Message);
    }

    /// <summary>PnP.Core reads the answers of a batch in the order of the requests. With one left out, it has the answer about the comments as that about the notes.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task No_List_is_read_when_the_answer_about_one_of_them_is_empty_or_left_out(bool isLeftOut)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var answer = sharePoint.Answer;
        sharePoint.LeavesOut = request => isLeftOut && IsAboutTheNotes(request.Url);
        sharePoint.Answer = request => !isLeftOut && IsAboutTheNotes(request.Url) ? (HttpStatusCode.OK, "") : answer(request);
        await using var context = sharePoint.CreateListContext();

        var notes = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        var comments = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Comments.ToListAsync());

        Assert.All([notes, comments], error => Assert.StartsWith(ListsAreUnanswered(1, 2), error.Message));
    }

    /// <summary>PnP.Core sends the request for the only List that is left to find by itself.</summary>
    [Theory]
    [InlineData("")]
    [InlineData("{}")]
    [InlineData("<html><body>Please sign in</body></html>")]
    public async Task A_query_says_so_when_the_answer_about_the_only_List_asked_for_is_missing_and_that_it_does_not_exist_when_SharePoint_says_that(string body)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var (answer, answerAlone) = (sharePoint.Answer, sharePoint.AnswerAlone);
        var isMissing = (HttpStatusCode.NotFound, HttpSharePoint.Error("-2130575322, System.IO.FileNotFoundException", "File not found."));
        sharePoint.Answer = request => IsAboutTheNotes(request.Url) ? isMissing : answer(request);
        await using var context = sharePoint.CreateListContext();
        await context.Comments.ToListAsync();

        sharePoint.AnswerAlone = path => IsAboutTheNotes(path) ? (HttpStatusCode.OK, body) : answerAlone(path);
        var unanswered = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        sharePoint.AnswerAlone = path => IsAboutTheNotes(path) ? isMissing : answerAlone(path);
        var missing = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        sharePoint.AnswerAlone = answerAlone;

        Assert.StartsWith(ListsAreUnanswered(1, 1), unanswered.Message);
        Assert.StartsWith(NotesDoNotExist, missing.Message);
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    /// <summary>A connection that has not loaded the List yet, or has to load it again, asks for it by the id that is known already.</summary>
    [Theory]
    [InlineData("", false)]
    [InlineData("", true)]
    [InlineData("{}", false)]
    [InlineData("<html><body>Please sign in</body></html>", true)]
    public async Task A_query_says_so_when_the_answer_about_a_List_that_was_found_before_is_missing_and_that_it_does_not_exist_when_SharePoint_has_none(string body, bool columnsAreTooOld)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var others = sharePoint.CreateListContext();
        await others.Notes.ToListAsync();
        await using var context = sharePoint.CreateListContext(options => options.KeepListSchemasFor(columnsAreTooOld ? TimeSpan.FromTicks(1) : TimeSpan.MaxValue));

        sharePoint.ComesInstead = url => url == "_api/web/lists" ? body : null;
        var unanswered = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        sharePoint.ComesInstead = url => url == "_api/web/lists" ? """{"value":[]}""" : null;
        var missing = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        sharePoint.ComesInstead = _ => null;

        Assert.StartsWith(
            columnsAreTooOld ? "Reading List Lists/Notes on Site https://contoso.sharepoint.com/sites/a failed: SharePoint's answer is missing" : QueryIsUnanswered, unanswered.Message);
        Assert.StartsWith(NotesDoNotExist, missing.Message);
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    private static bool IsAboutTheNotes(string url) => url.Contains("/Lists/Notes')", StringComparison.Ordinal);

    /// <summary>The first two requests to a Site open it.</summary>
    [Theory]
    [InlineData("_api/Web", "")]
    [InlineData("_api/Web", "{}")]
    [InlineData("_api/Web", "<html><body>Please sign in</body></html>")]
    [InlineData("_api/Site", "")]
    [InlineData("_api/Site", "{}")]
    [InlineData("_api/Site", "<html><body>Please sign in</body></html>")]
    public async Task A_query_and_a_save_say_so_when_the_answer_that_opens_the_Site_is_missing_and_the_next_query_works(string url, string body)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.ComesInstead = asked => asked == url ? body : null;
        await using var context = sharePoint.CreateListContext();

        var query = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        context.Notes.Add(new Note { Title = "B" });
        var save = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.All([query, save.InnerException!], error => Assert.StartsWith("Opening Site https://contoso.sharepoint.com/sites/a failed: SharePoint's answer is missing", error.Message));
        Assert.Equal(ChangeOutcome.NotSent, Assert.Single(save.Changes).Outcome);
        sharePoint.ComesInstead = _ => null;
        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    /// <summary>With one left out, which is <c>null</c> here, PnP.Core has the answer about the next user as that about the first.</summary>
    [Theory]
    [InlineData("", false)]
    [InlineData("{}", false)]
    [InlineData("--batchresponse_1--\r\n", false)]
    [InlineData("<html><body>Please sign in</body></html>", false)]
    [InlineData("", true)]
    [InlineData("{}", true)]
    [InlineData("null", true)]
    [InlineData("""{"Id":"12"}""", true)]
    [InlineData("<html><body>Please sign in</body></html>", true)]
    [InlineData(null, true)]
    public async Task Looking_up_users_says_so_when_an_answer_is_missing_and_gives_nobody_the_id_of_another(string? body, bool isAboutOne)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        static bool IsAnn(HttpSharePoint.BatchedRequest request) => request.Body.Contains("ann@", StringComparison.Ordinal);
        sharePoint.Answer = request => (HttpStatusCode.OK, isAboutOne && IsAnn(request) ? body ?? "" : """{"Id":12}""");
        sharePoint.LeavesOut = request => body is null && IsAnn(request);
        sharePoint.ComesInstead = url => !isAboutOne && url == Batches ? body : null;

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.EnsureUsersAsync("CustomerSite", ["ann@contoso.com", "bo@contoso.com"]));

        Assert.StartsWith("Looking up users on Site https://contoso.sharepoint.com/sites/a failed: SharePoint's answer is missing", error.Message);
        Assert.DoesNotContain("ann@", error.ToString(), StringComparison.Ordinal);
    }

    private static string ListsAreUnanswered(int count, int of) =>
        $"Resolving the Lists of Site https://contoso.sharepoint.com/sites/a failed: SharePoint's answer about {count} of {of} Lists is missing";

    private static string Item(int id, string title) => $$"""{"_ObjectType_":"SP.ListItem","Id":{{id}},"Title":"{{title}}","Amount":2.5}""";

    private static string Refusal(long code, string type) =>
        $$$"""[{"ErrorInfo":{"ErrorMessage":"Refused.","ErrorValue":null,"ErrorCode":{{{code}}},"ErrorTypeName":"{{{type}}}"},"TraceCorrelationId":"{{{HttpSharePoint.RequestId}}}"}]""";
}
