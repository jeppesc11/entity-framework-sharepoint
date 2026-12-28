using System.Net;
using PnP.Core;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>What the production gateway sends to SharePoint and makes of its answers, with PnP.Core over a stubbed connection.</summary>
public sealed class PnPCoreGatewayTests
{
    private static readonly Guid List = new("11111111-1111-1111-1111-111111111111");
    private static readonly string Items = $"_api/web/lists(guid'{List}')/items";

    internal static readonly string TryAgain = HttpSharePoint.Error("-2147467259, Microsoft.SharePoint.SPException", "Cannot complete this action.\\n\\nPlease try again.");

    private static readonly WriteRequest[] OneOfEach =
    [
        new WriteRequest.Add(List, """{"Title":"a"}"""),
        new WriteRequest.Update(List, 5, new ItemVersion(3), """{"Title":"b"}"""),
        new WriteRequest.Overwrite(List, 6, """{"Title":"c"}"""),
        new WriteRequest.Recycle(List, 7),
        new WriteRequest.Delete(List, 8, new ItemVersion(4)),
    ];

    [Fact]
    public async Task Each_write_is_sent_as_the_REST_request_that_carries_it_out()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = CarriedOut;

        await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        // PnP.Core adds If-Match: * to a request without the header as it spells it: only an Add and a recycle may leave that to it.
        Assert.Equal(
            [
                ("POST", Items, "*", """{"Title":"a"}"""),
                ("PATCH", $"{Items}(5)", "\"3\"", """{"Title":"b"}"""),
                ("PATCH", $"{Items}(6)", "*", """{"Title":"c"}"""),
                ("POST", $"{Items}(7)/recycle", "*", ""),
                ("DELETE", $"{Items}(8)", "\"4\"", ""),
            ],
            sharePoint.Batched.Select(r => (r.Method, r.Url, Assert.Single(r.IfMatch), r.Body)));
    }

    [Fact]
    public async Task An_answer_tells_the_items_id_and_the_Item_Version_it_has_now_where_that_is_known()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = CarriedOut;

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        // An Update raises the version by one. After an overwrite it is unknown, and a removed item has none.
        Assert.Equal(
            [
                new WriteResponse.Succeeded(4, new ItemVersion(1)),
                new WriteResponse.Succeeded(5, new ItemVersion(4)),
                new WriteResponse.Succeeded(6, Version: null),
                new WriteResponse.Succeeded(7, Version: null),
                new WriteResponse.Succeeded(8, Version: null),
            ],
            responses);
    }

    [Fact]
    public async Task A_refused_write_fails_alone_with_SharePoints_error()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = request => request.Url.EndsWith("(5)", StringComparison.Ordinal)
            ? (HttpStatusCode.PreconditionFailed, HttpSharePoint.Error("-1, Microsoft.SharePoint.Client.ClientServiceException", "The versions do not match."))
            : CarriedOut(request);

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        var refused = Assert.IsType<WriteResponse.Failed>(responses[1]);
        Assert.Equal($"412 -1, Microsoft.SharePoint.Client.ClientServiceException, request id {HttpSharePoint.RequestId}", refused.Error.ToString());
        Assert.Equal("The versions do not match.", refused.Error.Message);
        Assert.Equal(OneOfEach.Length - 1, responses.OfType<WriteResponse.Succeeded>().Count());
    }

    /// <summary>
    /// SharePoint answers so to some of the changes to one item that it gets at the very same moment (verified on a tenant), and then to the same once more that
    /// the item is at another version.
    /// </summary>
    [Fact]
    public async Task What_SharePoint_says_to_try_again_is_sent_once_more_unless_it_might_do_harm()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        var sent = new List<string>();
        sharePoint.Answer = request =>
        {
            sent.Add($"{request.Method} {request.Url.Replace(Items, "")}");
            return sent.Count <= OneOfEach.Length ? (HttpStatusCode.InternalServerError, TryAgain)
                : request.Method == "DELETE" ? (HttpStatusCode.InternalServerError, TryAgain)
                : request.Url.EndsWith("(5)", StringComparison.Ordinal) ? (HttpStatusCode.PreconditionFailed, HttpSharePoint.Error("-1, Microsoft.SharePoint.Client.ClientServiceException", "The versions do not match."))
                : CarriedOut(request);
        };

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.Equal(["POST ", "PATCH (5)", "PATCH (6)", "POST (7)/recycle", "DELETE (8)", "PATCH (5)", "PATCH (6)", "DELETE (8)"], sent);
        Assert.Equal([500, 412, null, 500, 500], responses.Select(r => (r as WriteResponse.Failed)?.Error.StatusCode));
        Assert.IsType<WriteResponse.Succeeded>(responses[2]);
    }

    [Theory]
    [InlineData(false, 500)] // Not sent: what SharePoint said the first time stands.
    [InlineData(true, null)] // Sent, and not answered.
    public async Task A_second_try_that_fails_leaves_the_answers_to_the_other_writes(bool sent, int? status)
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = request =>
        {
            sharePoint.RefusesSignIn = !sent;
            sharePoint.RefusesBatches = sent ? HttpStatusCode.GatewayTimeout : null;
            return request.Method == "PATCH" ? (HttpStatusCode.InternalServerError, TryAgain) : CarriedOut(request);
        };

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.Equal(3, responses.OfType<WriteResponse.Succeeded>().Count());
        Assert.All(new[] { responses[1], responses[2] }, response => Assert.Equal((sent, status), (response is WriteResponse.Lost, (response as WriteResponse.Failed)?.Error.StatusCode)));
    }

    /// <summary>PnP.Core notes nothing of such an answer, as it notes nothing of a deletion that was carried out.</summary>
    [Fact]
    public async Task A_write_refused_without_a_reason_fails_rather_than_counts_as_carried_out()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = _ => (HttpStatusCode.Forbidden, "<html><body>Access denied</body></html>");

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.Equal(Enumerable.Repeat(403, OneOfEach.Length), responses.Cast<WriteResponse.Failed>().Select(r => r.Error.StatusCode));
    }

    [Fact]
    public async Task Writes_the_response_ends_before_are_lost()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = CarriedOut;
        sharePoint.AnswersAtMost = 2;

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.Equal(OneOfEach.Length, responses.Count);
        Assert.All(responses.Take(2), response => Assert.IsType<WriteResponse.Succeeded>(response));
        AssertAreLost(responses.Skip(2), requestId: HttpSharePoint.RequestId);
    }

    /// <summary>Its status tells that the item was made, but not which it is, so the change is not taken off the queue as if it were known.</summary>
    [Fact]
    public async Task An_Add_whose_answer_is_cut_off_is_unidentified_and_the_writes_after_it_are_lost()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = CarriedOut;
        sharePoint.AnswersAtMost = 1;

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.IsType<WriteRequest.Add>(OneOfEach[0]);
        Assert.Equal(new SharePointAnswer(201, null, HttpSharePoint.RequestId), Assert.IsType<WriteResponse.Unidentified>(responses[0]).Answer);
        AssertAreLost(responses.Skip(1), requestId: HttpSharePoint.RequestId);
    }

    [Fact]
    public async Task A_page_that_comes_instead_of_SharePoints_response_answers_no_write()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Page = "<html><body>Sign in to the network.</body></html>";

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.Equal(OneOfEach.Length, responses.Count);
        AssertAreLost(responses, requestId: null);
    }

    /// <summary>The status is that of the response, which came.</summary>
    private static void AssertAreLost(IEnumerable<WriteResponse> responses, string? requestId) =>
        Assert.All(responses, response =>
            Assert.Equal(new SharePointAnswer(200, null, requestId), Assert.IsType<WriteOutcomeUnknownException>(Assert.IsType<WriteResponse.Lost>(response).Reason).Answer));

    [Fact]
    public async Task A_batch_refused_as_a_whole_before_it_was_carried_out_fails_every_write_of_it()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.RefusesBatches = HttpStatusCode.Forbidden;

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.Equal(Enumerable.Repeat(403, OneOfEach.Length), responses.Cast<WriteResponse.Failed>().Select(r => r.Error.StatusCode));
    }

    [Fact]
    public async Task A_batch_that_may_have_been_carried_out_is_no_answer_at_all()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.RefusesBatches = HttpStatusCode.InternalServerError;

        var error = await Assert.ThrowsAnyAsync<Exception>(() => sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None));

        Assert.IsNotType<WriteBatchNotSentException>(error);
    }

    [Fact]
    public async Task A_batch_to_a_Site_no_longer_connected_was_not_sent()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();

        await Assert.ThrowsAsync<WriteBatchNotSentException>(
            () => sharePoint.Gateway.SendWriteBatchAsync(new Uri("https://contoso.sharepoint.com/sites/b"), OneOfEach, CancellationToken.None));

        Assert.Empty(sharePoint.Batched);
    }

    [Fact]
    public async Task A_batch_no_one_could_sign_in_for_was_not_sent()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.RefusesSignIn = true;

        await Assert.ThrowsAsync<WriteBatchNotSentException>(
            () => sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None));

        Assert.Empty(sharePoint.Batched);
    }

    [Fact]
    public async Task A_batch_throttled_until_PnP_Core_gives_up_fails_every_write_of_it_since_none_was_carried_out()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.RefusesBatches = HttpStatusCode.ServiceUnavailable;

        var responses = await sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None);

        Assert.Equal(Enumerable.Repeat(503, OneOfEach.Length), responses.Cast<WriteResponse.Throttled>().Select(r => r.Error.StatusCode));
        Assert.All(responses.Cast<WriteResponse.Throttled>(), response => Assert.IsType<ThrottledException>(response.Reason));
        Assert.Equal(3 * OneOfEach.Length, sharePoint.Batched.Count);
    }

    [Fact]
    public async Task A_batch_that_did_not_pass_the_write_guard_is_no_answer_since_it_may_have_been_sent_twice()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync(withListContext: false);
        sharePoint.Answer = CarriedOut;

        var error = await Assert.ThrowsAsync<InvalidOperationException>(
            () => sharePoint.Gateway.SendWriteBatchAsync(HttpSharePoint.Site, OneOfEach, CancellationToken.None));

        Assert.Contains("Register List Contexts with AddListContext", error.Message);
    }

    /// <summary>
    /// PnP.Core throws for a request that it sends by itself, where it gives the status of one in a batch. A List Context with one List asks for no
    /// other, and nor does one that asks again for the only List it did not find.
    /// </summary>
    [Theory]
    [InlineData("Lists/Gone")]
    [InlineData("Lists/Gone", "Lists/Notes")]
    public async Task A_List_that_a_Site_lacks_is_left_out_also_when_it_is_asked_for_by_itself(params string[] lists)
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = request => Found(request.Url);
        sharePoint.AnswerAlone = url => Found(url);

        var resolved = await sharePoint.Gateway.ResolveListsAsync(HttpSharePoint.Site, [.. lists.Select(ListIdentity.Url)], CancellationToken.None);

        Assert.Equal(lists.Except(["Lists/Gone"]), resolved.Select(r => r.Identity.Value));

        (HttpStatusCode, string) Found(string url) => url.Contains("Gone", StringComparison.Ordinal)
            ? (HttpStatusCode.NotFound, HttpSharePoint.Error("-2147024894, System.IO.FileNotFoundException", "File Not Found."))
            : (HttpStatusCode.OK, $$"""{"Id":"{{List}}"}""");
    }

    [Fact]
    public async Task Any_other_failure_to_find_a_List_is_not_taken_for_a_List_that_is_missing()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.AnswerAlone = _ => (HttpStatusCode.InternalServerError, HttpSharePoint.Error("-1, System.Exception", "Something went wrong."));

        var error = await Assert.ThrowsAsync<SharePointRestServiceException>(
            () => sharePoint.Gateway.ResolveListsAsync(HttpSharePoint.Site, [ListIdentity.Url("Lists/Notes")], CancellationToken.None));

        Assert.Contains("Something went wrong.", error.ToString());
    }

    [Fact]
    public async Task Users_are_looked_up_by_name_and_one_SharePoint_does_not_find_has_no_id()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = request => request.Body.Contains("ann@", StringComparison.Ordinal)
            ? (HttpStatusCode.OK, """{"Id":12}""")
            : (HttpStatusCode.BadRequest, HttpSharePoint.Error("-2146232832, Microsoft.SharePoint.SPException", "Den angivne bruger blev ikke fundet."));

        var ids = await sharePoint.Gateway.EnsureUsersAsync(HttpSharePoint.Site, ["ann@contoso.com", "gone@contoso.com"], CancellationToken.None);

        Assert.Equal([12, null], ids);
        Assert.Equal(
            [("POST", "_api/web/ensureuser", """{"logonName":"ann@contoso.com"}"""), ("POST", "_api/web/ensureuser", """{"logonName":"gone@contoso.com"}""")],
            sharePoint.Batched.Select(r => (r.Method, r.Url, r.Body)));
    }

    [Fact]
    public async Task Looking_up_users_fails_with_SharePoints_status_and_code_when_it_is_not_that_there_is_no_such_user()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Answer = _ => (HttpStatusCode.Forbidden, HttpSharePoint.Error("-2147024891, System.UnauthorizedAccessException", "Access denied."));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(
            () => sharePoint.Gateway.EnsureUsersAsync(HttpSharePoint.Site, ["ann@contoso.com"], CancellationToken.None));

        Assert.Equal($"SharePoint refused to look up users on Site {HttpSharePoint.Site}, with status 403 -2147024891, System.UnauthorizedAccessException, request id {HttpSharePoint.RequestId}.", error.Message);
    }

    /// <summary>That SharePoint throttles is told to one who waits in vain, and not to one who has gone.</summary>
    [Fact]
    public async Task What_is_cancelled_while_it_waits_for_the_next_try_ends_as_cancelled()
    {
        await using var sharePoint = await HttpSharePoint.ConnectAsync();
        using var cancellation = new CancellationTokenSource();
        sharePoint.Refuses = _ =>
        {
            cancellation.Cancel();
            return (HttpStatusCode.TooManyRequests, TimeSpan.FromMinutes(1));
        };

        await Assert.ThrowsAnyAsync<OperationCanceledException>(
            () => sharePoint.Gateway.EnsureUsersAsync(HttpSharePoint.Site, ["ann@contoso.com"], cancellation.Token).WaitAsync(TimeSpan.FromSeconds(60)));
    }

    /// <summary>
    /// SharePoint's answer to a write it carried out (each verified on a tenant): an Add's holds the new item's id and ETag, a
    /// recycle's the id it has in the recycle bin, and those to a <c>PATCH</c> and to a deletion nothing.
    /// </summary>
    private static (HttpStatusCode Status, string Json) CarriedOut(HttpSharePoint.BatchedRequest request) =>
        request.Method switch
        {
            "PATCH" => (HttpStatusCode.NoContent, ""),
            "DELETE" => (HttpStatusCode.OK, ""),
            _ when request.Url == Items => (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":4}"""),
            _ => (HttpStatusCode.OK, """{"value":"ad030727-c33b-44c4-8048-eb980485545e"}"""),
        };
}
