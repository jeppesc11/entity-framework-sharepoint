using System.Net;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Three Adds in one batch, of which SharePoint makes all, but answers the second as the library does not expect. What it said of the others stands, unless nobody can tell which answer
/// is whose (ADR 0005). SharePoint is not known to answer so.
/// </summary>
public sealed class UnreadableAnswerTests
{
    private const string Second = """{"odata.etag":"\"1\"","Id":12}""";

    private const string WithoutAnId = "1 of 3 changes to Site https://contoso.sharepoint.com/sites/a without the id";

    [Theory]
    [InlineData("""{"Id":12}""")]
    [InlineData("""{"odata.etag":null,"Id":12}""")]
    [InlineData("""{"odata.etag":12,"Id":12}""")]
    [InlineData("""{"odata.etag":"\"6f1b8c1e-2f0a-4b39-9a51-6d2f1f0f7a11,1\"","Id":12}""")]
    public async Task An_Add_answered_without_a_version_that_can_be_read_is_Succeeded_and_an_Update_of_it_is_refused_until_the_item_is_read_again(string answer)
    {
        await using var sharePoint = AnsweringTheSecondWith(answer);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var notes = AddThree(context);

        Assert.Equal(3, await context.SaveChangesAsync());

        Assert.Equal([11, 12, 13], notes.Select(note => note.Id));
        sharePoint.Answer = _ => (HttpStatusCode.NoContent, "");
        context.Notes.Update(notes[1], note => note.Title);
        Assert.Contains("its Item Version is unknown", (await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync())).Message);
        Assert.True(context.DiscardPendingChange(notes[1]));
        context.Notes.Update(notes[2], note => note.Title);
        Assert.Equal(1, await context.SaveChangesAsync());

        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":12,"Title":"B","owshiddenversion":1}""";
        context.Notes.Update(Assert.Single(await context.Notes.ToListAsync()), note => note.Title);
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    [Theory]
    [InlineData("{}", WithoutAnId)]
    [InlineData("""{"odata.etag":"\"1\""}""", WithoutAnId)]
    [InlineData("""{"odata.etag":"\"1\"","Id":null}""", WithoutAnId)]
    [InlineData("""{"odata.etag":"\"1\"","Id":0}""", WithoutAnId)]
    [InlineData("""{"odata.etag":"\"1\"","Id":12.5}""", WithoutAnId)]
    [InlineData("""{"odata.etag":"\"1\"","Id":12""", WithoutAnId)]
    [InlineData("""{"odata.error":{"code":"-1","message":{"lang":"en-US","value":"Something went wrong."}}}""", WithoutAnId)]
    [InlineData("", WithoutAnId)]
    [InlineData("<html><body>Something went wrong.</body></html>", WithoutAnId)]
    public async Task An_Add_answered_without_an_id_is_the_only_one_that_is_Unknown(string answer, string said)
    {
        await using var sharePoint = AnsweringTheSecondWith(answer);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var notes = AddThree(context);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Unknown, ChangeOutcome.Succeeded], error.Changes.Select(change => change.Outcome));
        Assert.Equal([11, 0, 13], notes.Select(note => note.Id));
        Assert.Contains(said, error.InnerException!.Message);
        Assert.True(context.DiscardPendingChange(notes[1]));
        context.Notes.Update(notes[2], note => note.Title);
        sharePoint.Answer = _ => (HttpStatusCode.NoContent, "");
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["\"1\""], sharePoint.Batched[^1].IfMatch);
    }

    /// <summary>The answers say nothing of whose they are. Taken in order, each new object after the one left out would get the id of the next item.</summary>
    [Theory]
    [InlineData("A")]
    [InlineData("B")]
    [InlineData("C")]
    public async Task When_a_complete_response_leaves_out_an_answer_all_are_Unknown_and_no_object_has_an_id(string leftOut)
    {
        await using var sharePoint = AnsweringTheSecondWith(Second);
        sharePoint.LeavesOut = request => request.Body.Contains($"\"{leftOut}\"", StringComparison.Ordinal);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        var notes = AddThree(context);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(Enumerable.Repeat(ChangeOutcome.Unknown, 3), error.Changes.Select(change => change.Outcome));
        Assert.All(notes, note => Assert.Equal(0, note.Id));
        Assert.Contains("a batch of 3 changes with 2 answers", error.InnerException!.Message);
        Assert.Equal(["_api/$batch"], sharePoint.Sent);
    }

    /// <summary>PnP.Core then throws a <see cref="KeyNotFoundException"/> from inside, which says nothing of a save.</summary>
    [Theory]
    [InlineData(1)]
    [InlineData(3)]
    public async Task When_a_complete_response_has_no_answer_at_all_the_changes_are_Unknown_and_the_reason_has_the_id_of_the_request(int changes)
    {
        await using var sharePoint = AnsweringTheSecondWith(Second);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.LeavesOut = _ => true;
        context.Notes.AddRange(Enumerable.Range(0, changes).Select(_ => new Note { Title = "A" }));

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(Enumerable.Repeat(ChangeOutcome.Unknown, changes), error.Changes.Select(change => change.Outcome));
        Assert.StartsWith($"SharePoint answered a batch of {changes} changes with 0 answers (request id {HttpSharePoint.RequestId}).", error.InnerException!.Message);
        Assert.Equal(["_api/$batch"], sharePoint.Sent);
    }

    /// <summary>What is cut off is the end, so the answers before that are those of the first changes. The last of them is not whole.</summary>
    [Theory]
    [InlineData(1, 0)]
    [InlineData(2, 11)]
    public async Task When_a_response_is_cut_off_the_answers_that_came_whole_count_and_the_other_changes_are_Unknown(int answers, int firstId)
    {
        await using var sharePoint = AnsweringTheSecondWith(Second);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.AnswersAtMost = answers;
        var notes = AddThree(context);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([firstId > 0 ? ChangeOutcome.Succeeded : ChangeOutcome.Unknown, ChangeOutcome.Unknown, ChangeOutcome.Unknown], error.Changes.Select(change => change.Outcome));
        Assert.Equal([firstId, 0, 0], notes.Select(note => note.Id));
        Assert.StartsWith($"The response to a batch of 3 changes broke off after {answers} answers (request id {HttpSharePoint.RequestId}).", error.InnerException!.Message);
    }

    /// <summary>The numbers are those of the batch that was sent, and not of the changes of the save.</summary>
    [Fact]
    public async Task When_the_response_to_the_changes_that_are_sent_once_more_is_cut_off_the_reason_tells_of_that_batch()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await AnswersInDoubtTests.WithOneChangeOfEachKindAsync(sharePoint);
        sharePoint.Answer = request =>
            request.Method == "POST" ? (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":11}""")
            : sharePoint.AnswersAtMost is not null ? (HttpStatusCode.NoContent, "")
            : (HttpStatusCode.InternalServerError, HttpSharePoint.Error("-2147467259, System.Runtime.InteropServices.COMException", "Try again."));
        sharePoint.LosesResponse = () =>
        {
            sharePoint.AnswersAtMost = 1; // Of the next batch.
            return null;
        };

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal(
            [ChangeOutcome.Succeeded, ChangeOutcome.Succeeded, ChangeOutcome.Unknown, ChangeOutcome.Succeeded, ChangeOutcome.Unknown],
            error.Changes.Select(change => change.Outcome));
        Assert.StartsWith("The response to a batch of 3 changes broke off after 1 answers", error.InnerException!.Message);
    }

    /// <summary>As from a proxy that wants the user to sign in.</summary>
    [Fact]
    public async Task When_a_page_comes_instead_of_the_response_the_reason_says_that_it_has_no_answer()
    {
        await using var sharePoint = AnsweringTheSecondWith(Second);
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Page = "<html><body>Sign in to the network.</body></html>";
        AddThree(context);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.All(error.Changes, change => Assert.Equal(ChangeOutcome.Unknown, change.Outcome));
        Assert.StartsWith("The response to a batch of 3 changes has no answer of SharePoint's.", error.InnerException!.Message);
    }

    /// <summary>A List with every note, of which the second to be added is answered with this, under the status 200.</summary>
    private static HttpSharePoint AnsweringTheSecondWith(string answer)
    {
        var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var lists = sharePoint.Answer;
        sharePoint.Answer = request =>
            request.Body.Contains("\"A\"", StringComparison.Ordinal) ? (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":11}""")
            : request.Body.Contains("\"B\"", StringComparison.Ordinal) ? (HttpStatusCode.OK, answer)
            : request.Body.Contains("\"C\"", StringComparison.Ordinal) ? (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":13}""")
            : lists(request);
        return sharePoint;
    }

    private static List<Note> AddThree(NotesContext context)
    {
        List<Note> notes = [new() { Title = "A" }, new() { Title = "B" }, new() { Title = "C" }];
        context.Notes.AddRange(notes);
        return notes;
    }
}
