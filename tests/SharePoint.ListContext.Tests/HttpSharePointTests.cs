using System.Globalization;
using System.Net;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;

namespace SharePoint.Lists.Tests;

/// <summary>What every test over PnP.Core rests on: its SharePoint answers what the test has told it, and nothing else.</summary>
public sealed class HttpSharePointTests
{
    /// <summary>These tests call PnP.Core themselves, which sends a batch to a wrong address in Thai.</summary>
    public HttpSharePointTests() => CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

    /// <summary>With an answer that fits anything, a List is found that nobody has made, and a test may be green for the wrong reason.</summary>
    [Theory]
    [InlineData("Notes")]
    [InlineData("Notes", "NoteComments")] // PnP.Core sends the only request of a batch by itself.
    public async Task A_request_that_a_test_has_no_answer_for_fails_and_the_error_says_which_it_is(params string[] titles)
    {
        await using var sharePoint = HttpSharePoint.ForListContexts();
        using var context = await sharePoint.CreatePnPContextAsync();
        foreach (var title in titles)
        {
            await context.Web.Lists.GetByTitleBatchAsync(title, list => list.Id);
        }

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ExecuteAsync());

        Assert.Contains("GET _api/web/lists/getbytitle('Notes')", error.Message);
    }

    /// <summary>As on a tenant. So a test is red when the library reads something that it has forgotten to ask for.</summary>
    [Theory]
    [InlineData("Notes")]
    [InlineData("Notes", "NoteComments")]
    public async Task What_a_request_does_not_select_is_not_in_its_answer(params string[] titles)
    {
        await using var sharePoint = HttpSharePoint.ForListContexts();
        using var context = await sharePoint.CreatePnPContextAsync();
        sharePoint.Answer = _ => (HttpStatusCode.OK, HttpSharePoint.ListOf(Guid.NewGuid(), new HttpSharePoint.Field("Title", FieldType.Text)));
        sharePoint.AnswerAlone = _ => sharePoint.Answer(null!);
        var lists = new List<IList>();
        foreach (var title in titles)
        {
            lists.Add(await context.Web.Lists.GetByTitleBatchAsync(title, list => list.Id, list => list.Fields.QueryProperties(field => field.InternalName)));
        }

        await context.ExecuteAsync();

        Assert.All(lists, list =>
        {
            var column = Assert.Single(list.Fields.AsRequested());
            Assert.Equal("Title", column.InternalName);
            Assert.Throws<ClientException>(() => column.Required);
        });
    }
}
