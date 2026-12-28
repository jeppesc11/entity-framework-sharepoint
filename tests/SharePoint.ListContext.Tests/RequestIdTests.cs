using System.Net;

namespace SharePoint.Lists.Tests;

/// <summary>
/// SharePoint gives every request an id, by which Microsoft's support can find it. It is told of every change that SharePoint refused, with PnP.Core over a stubbed connection. All changes
/// of a batch are in one request, so they have one id.
/// </summary>
public sealed class RequestIdTests
{
    private const string Id = HttpSharePoint.RequestId;

    [Theory]
    [InlineData("""{"odata.error":{"code":"-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException","message":{"lang":"en-US","value":"It is there already."}}}""", $"409 -2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException, request id {Id}", "It is there already.")]
    [InlineData("", $"409, request id {Id}", "SharePoint gave no reason.")]
    public async Task A_change_that_is_refused_in_a_batch_has_the_id_of_the_request_also_in_its_text(string answer, string text, string words)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.Answer = request => request.Body.Contains("\"B\"", StringComparison.Ordinal) ? (HttpStatusCode.Conflict, answer) : (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":11}""");
        context.Notes.AddRange([new Note { Title = "A" }, new Note { Title = "B" }]);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Null(error.Changes[0].Error);
        Assert.Equal(Id, error.Changes[1].Error!.RequestId);
        Assert.Equal(text, error.Changes[1].Error!.ToString());
        Assert.Equal(words, error.Changes[1].Error!.Message);
        Assert.EndsWith($"({text})", error.Message);
    }

    [Theory]
    [InlineData(HttpStatusCode.Forbidden)]
    [InlineData(HttpStatusCode.ServiceUnavailable)]
    public async Task Each_change_of_a_batch_that_is_refused_as_a_whole_has_the_id_of_the_request(HttpStatusCode refusal)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var context = await TimeLimitTests.OpenAsync(sharePoint);
        sharePoint.RefusesBatches = refusal;
        context.Notes.AddRange([new Note { Title = "A" }, new Note { Title = "B" }]);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([((int)refusal, Id), ((int)refusal, Id)], error.Changes.Select(change => (change.Error!.StatusCode, change.Error.RequestId)));
    }

    [Fact]
    public void An_error_without_the_id_says_nothing_of_it()
    {
        var error = new SharePointError(412, null, "Changed.");

        Assert.Null(error.RequestId);
        Assert.Equal("412", error.ToString());
        Assert.Equal("412, request id 1", new SharePointError(412, null, "Changed.") { RequestId = "1" }.ToString());
    }
}
