using System.Net;
using PnP.Core;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What a user gets who may not see one List of a Site, with PnP.Core over a stubbed connection. Nobody has seen whether SharePoint answers 403 or 404 for such a List, so both are tried.
/// </summary>
public sealed class RefusedListTests
{
    private const string FindsTheComments = "_api/web/getlist('/sites/a/Lists/NoteComments')";

    private static readonly string CommentsAreMissing =
        $"List Lists/NoteComments of Entity 'NoteComment' (Site Role CustomerSite) does not exist on Site {HttpSharePoint.Site}, or whoever is signed in may have no access to it.";

    [Theory]
    [InlineData(HttpStatusCode.Forbidden, false)]
    [InlineData(HttpStatusCode.Forbidden, true)]
    [InlineData(HttpStatusCode.NotFound, false)]
    [InlineData(HttpStatusCode.NotFound, true)]
    public async Task The_other_Lists_can_be_queried_and_saved_to(HttpStatusCode refusal, bool isOpenedBefore)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        if (isOpenedBefore)
        {
            await using var others = sharePoint.CreateListContext();
            await others.Notes.ToListAsync();
        }

        RefuseTheComments(sharePoint, refusal);
        await using var context = sharePoint.CreateListContext();

        Assert.Equal("A", Assert.Single(await context.Notes.ToListAsync()).Title);
        var note = new Note { Title = "B" };
        context.Notes.Add(note);
        await context.SaveChangesAsync();
        Assert.Equal(2, note.Id);
    }

    /// <summary>After the first query, it is the only List left to find. PnP.Core sends the request for that by itself.</summary>
    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.NotFound)]
    public async Task A_query_or_a_save_on_the_refused_List_fails_and_names_it(HttpStatusCode refusal)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        RefuseTheComments(sharePoint, refusal);
        await using var context = sharePoint.CreateListContext();

        var first = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Comments.ToListAsync());
        var alone = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Comments.ToListAsync());
        context.Comments.Add(new NoteComment { Title = "C" });
        var save = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Equal([CommentsAreMissing, CommentsAreMissing, CommentsAreMissing], [first.Message, alone.Message, save.Message]);
        Assert.Equal(["_api/Web", "_api/Site", "_api/$batch", FindsTheComments, FindsTheComments], sharePoint.Sent);
    }

    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.NotFound)]
    public async Task The_refused_List_is_read_by_another_user_who_has_access(HttpStatusCode refusal)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var user = "ann";
        RefuseTheComments(sharePoint, refusal, unless: () => user == "bo");
        await using var ann = sharePoint.CreateListContext();
        await Assert.ThrowsAsync<InvalidOperationException>(() => ann.Comments.ToListAsync());

        user = "bo";
        await using var bo = sharePoint.CreateListContext();

        Assert.Equal("A", Assert.Single(await bo.Comments.ToListAsync()).Title);
    }

    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.NotFound)]
    public async Task The_refused_List_is_read_as_soon_as_the_user_is_given_access(HttpStatusCode refusal)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var hasAccess = false;
        RefuseTheComments(sharePoint, refusal, unless: () => hasAccess);
        await using var context = sharePoint.CreateListContext();
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.Comments.ToListAsync());

        hasAccess = true;

        Assert.Equal("A", Assert.Single(await context.Comments.ToListAsync()).Title);
    }

    /// <summary>
    /// The library then knows its id, and PnP.Core looks for that among the Lists of the Site: before the first query, or when the columns are too old. That the user finds none there,
    /// instead of an error, is unverified.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task The_refused_List_is_named_too_when_somebody_who_has_access_has_read_it(bool columnsAreTooOld)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var others = sharePoint.CreateListContext();
        await others.Comments.ToListAsync();
        FindNoListById(sharePoint);
        await using var context = sharePoint.CreateListContext(options => options.KeepListSchemasFor(columnsAreTooOld ? TimeSpan.FromTicks(1) : TimeSpan.MaxValue));

        var query = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Comments.ToListAsync());

        Assert.Equal(CommentsAreMissing, query.Message);
    }

    /// <summary>Otherwise trouble in SharePoint would look like a List that is missing.</summary>
    [Fact]
    public async Task Any_other_failure_for_one_List_fails_the_queries_on_all()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        RefuseTheComments(sharePoint, HttpStatusCode.InternalServerError);
        await using var context = sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());

        Assert.Equal($"Resolving the Lists of Site {HttpSharePoint.Site} failed with HTTP 500 -2147024891, System.UnauthorizedAccessException, request id {HttpSharePoint.RequestId}.", error.Message);
    }

    [Fact]
    public async Task A_refusal_of_the_whole_batch_fails_the_queries_on_all_Lists()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.RefusesBatches = HttpStatusCode.Forbidden;
        await using var context = sharePoint.CreateListContext();

        var query = await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.Notes.ToListAsync());
        var validation = await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.ValidateModelAsync());

        Assert.All([query, validation], error => Assert.Equal((int)HttpStatusCode.Forbidden, Assert.IsType<SharePointRestError>(error.Error).HttpResponseCode));
    }

    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.NotFound)]
    public async Task Validating_the_model_names_the_refused_List_and_what_is_wrong_with_the_others(HttpStatusCode refusal)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        ReusedConnectionTests.GiveNotes(sharePoint, new HttpSharePoint.Field("Title", FieldType.Text));
        RefuseTheComments(sharePoint, refusal);
        await using var context = sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Equal(
            [$"- List Lists/Notes on Site {HttpSharePoint.Site} has no column 'Amount' for property 'Note.Amount'.", $"- {CommentsAreMissing}"],
            error.Message.Split(Environment.NewLine)[1..]);
    }

    [Fact]
    public async Task Validating_the_model_names_a_List_that_is_gone_before_its_columns_are_read()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        FindNoListById(sharePoint);
        await using var context = sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains("(2 deviations)", error.Message);
        Assert.EndsWith($"- {CommentsAreMissing}", error.Message);
    }

    /// <summary>Has SharePoint give no List for an id, as when the List is gone.</summary>
    private static void FindNoListById(HttpSharePoint sharePoint) =>
        sharePoint.AnswerAlone = path => path.EndsWith("_api/web/lists", StringComparison.Ordinal) ? (HttpStatusCode.OK, """{"value":[]}""") : null;

    /// <summary>Has SharePoint refuse the List of comments, by its URL, unless <paramref name="unless"/> says that the user has access.</summary>
    private static void RefuseTheComments(HttpSharePoint sharePoint, HttpStatusCode status, Func<bool>? unless = null)
    {
        var (answer, answerAlone) = (sharePoint.Answer, sharePoint.AnswerAlone);
        var error = HttpSharePoint.Error("-2147024891, System.UnauthorizedAccessException", "Access denied.");
        sharePoint.Answer = request => request.Url.Contains("NoteComments", StringComparison.Ordinal) && unless?.Invoke() != true ? (status, error) : answer(request);
        sharePoint.AnswerAlone = path => !path.EndsWith(FindsTheComments, StringComparison.Ordinal) ? answerAlone(path)
            : unless?.Invoke() == true ? (HttpStatusCode.OK, ReusedConnectionTests.Comments)
            : (status, error);
    }
}
