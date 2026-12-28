using PnP.Core.Services;

namespace SharePoint.Lists.Tests;

/// <summary>What every test over PnP.Core rests on: its SharePoint answers what the test has told it, and nothing else.</summary>
public sealed class HttpSharePointTests
{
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
}
