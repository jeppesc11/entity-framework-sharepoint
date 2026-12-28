using System.Net;
using System.Text.RegularExpressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The title or the address of a List as PnP.Core sends it, which is as the library gives it. A quote ends the name unless it is doubled, and <c>#</c> and <c>?</c> end the path. A List whose
/// name does not arrive whole takes the others of its batch with it.
/// </summary>
public sealed partial class ListNameEncodingTests
{
    [Theory]
    [InlineData("Children's orders", "Children''s orders")]
    [InlineData("'Quoted'", "''Quoted''")]
    [InlineData("C# and F#", "C# and F#")]
    [InlineData("What next?", "What next?")]
    [InlineData("100% done", "100% done")]
    [InlineData("Terms&prices", "Terms&prices")]
    [InlineData("A+B", "A+B")]
    [InlineData("Support cases", "Support cases")]
    [InlineData("Køb", "Køb")]
    [InlineData("A/B", "A/B")]
    [InlineData("Lists/Support%20cases", "Lists/Support%20cases")] // A title is never decoded.
    public async Task A_title_arrives_whole_whatever_characters_it_has(string title, string arrives)
    {
        var name = await SentForAsync(HttpSharePoint.Site, "_api/web/lists/getbytitle", ListIdentity.Title(title), ListIdentity.Title("Notes"));

        Assert.Equal(arrives, Uri.UnescapeDataString(name));
        Assert.DoesNotContain('/', name);
    }

    [Theory]
    [InlineData("Lists/Children's orders", "Lists/Children''s orders")]
    [InlineData("Lists/C# and F#", "Lists/C# and F#")]
    [InlineData("Lists/What next?", "Lists/What next?")]
    [InlineData("Lists/100% done", "Lists/100% done")]
    [InlineData("Lists/A%2520B", "Lists/A%20B")]
    [InlineData("Lists/Terms&prices", "Lists/Terms&prices")]
    [InlineData("Lists/A+B", "Lists/A+B")]
    [InlineData("Lists/Support cases", "Lists/Support cases")]
    [InlineData("Lists/Køb", "Lists/Køb")]
    public async Task An_address_arrives_whole_whatever_characters_it_has(string address, string arrives)
    {
        var name = await SentForAsync(HttpSharePoint.Site, "_api/web/getlist", ListIdentity.Url(address), ListIdentity.Url("Lists/Notes"));

        Assert.Equal($"/sites/a/{arrives}", Uri.UnescapeDataString(name));
        Assert.StartsWith("/sites/a/Lists/", name);
    }

    /// <summary>The browser gives it encoded.</summary>
    [Theory]
    [InlineData("https://contoso.sharepoint.com/sites/a", "/sites/a")]
    [InlineData("https://contoso.sharepoint.com/sites/k%C3%B8b", "/sites/k%C3%B8b")]
    [InlineData("https://contoso.sharepoint.com/sites/køb", "/sites/k%C3%B8b")]
    [InlineData("https://contoso.sharepoint.com/", "")]
    public async Task An_address_that_is_encoded_already_is_sent_as_the_same_without(string site, string path)
    {
        foreach (var address in new[] { "Lists/Support cases", "Lists/Support%20cases" })
        {
            var name = await SentForAsync(new Uri(site), "_api/web/getlist", ListIdentity.Url(address), ListIdentity.Url("Lists/Notes"));

            Assert.Equal($"{path}/Lists/Support%20cases", name);
        }
    }

    /// <summary>What stands between the quotes of the request that finds a List. It is the same when the request goes alone and when it goes in a batch with another.</summary>
    private static async Task<string> SentForAsync(Uri site, string call, ListIdentity list, ListIdentity other)
    {
        await using var sharePoint = HttpSharePoint.ForListContexts();
        var gateway = sharePoint.CreateGateway();
        await gateway.ConnectAsync(site, CancellationToken.None);
        sharePoint.Answer = _ => (HttpStatusCode.OK, $$"""{"Id":"{{Guid.NewGuid()}}"}""");
        sharePoint.AnswerAlone = _ => sharePoint.Answer(null!);

        await gateway.ResolveListsAsync(site, [list, other], CancellationToken.None);
        var batched = Finding().Match(sharePoint.Batched[0].Url);
        Assert.True(batched.Success, sharePoint.Batched[0].Url);
        Assert.EndsWith($"/{call}", $"/{batched.Groups["call"].Value}");

        sharePoint.QueryStrings.Clear();
        await gateway.ResolveListsAsync(site, [list], CancellationToken.None);
        Assert.Equal($"{call}('{Uri.UnescapeDataString(batched.Groups["name"].Value)}')", sharePoint.Sent.Last());
        Assert.Equal(Uri.UnescapeDataString(batched.Groups["query"].Value), Assert.Single(sharePoint.QueryStrings));

        return batched.Groups["name"].Value;
    }

    /// <summary>A request with nothing in the name that has to be encoded, but the slashes between the folders of an address.</summary>
    [GeneratedRegex(@"^(?<call>[^(]+)\('(?<name>([A-Za-z0-9._~/-]|%[0-9A-F]{2})+)'\)(?<query>\?\$select=Id[^?#]*)$", RegexOptions.ExplicitCapture)]
    private static partial Regex Finding();
}
