using System.Net;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Auth;
using PnP.Core.Services.Builder.Configuration;

namespace SharePoint.Lists.Tests;

/// <summary>Where the access token goes, with PnP.Core over a stubbed connection: every request has it, so whoever gets a request gets the token.</summary>
public sealed class AccessTokenTests
{
    /// <summary>It begins like one of the tenant's, and is on <c>example.com</c>.</summary>
    private const string OnAnotherHost = "https://contoso.sharepoint.com@example.com/sites/sales";

    [Fact]
    public async Task For_an_address_on_http_no_token_is_asked_for_and_nothing_is_sent()
    {
        await using var sharePoint = HttpSharePoint.ForListContexts();
        var tokens = 0;
        sharePoint.User = () => $"{++tokens}";

        var error = await Record.ExceptionAsync(() => QueryAsync(sharePoint, "http://contoso.sharepoint.com/sites/sales"));

        Assert.Equal(0, tokens);
        Assert.Empty(sharePoint.Sent);
        Assert.IsType<ArgumentException>(error);
    }

    /// <summary>Why the guide to several Sites has you compare the host of an address, rather than how its text begins.</summary>
    [Fact]
    public async Task The_token_goes_to_the_host_that_a_Site_Role_is_bound_to_whatever_the_address_begins_with()
    {
        await using var sharePoint = HttpSharePoint.ForListContexts();
        sharePoint.AnswerAlone = _ => (HttpStatusCode.NotFound, "");

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => QueryAsync(sharePoint, OnAnotherHost));

        var sent = Assert.Single(sharePoint.SentAs);
        Assert.Equal(("app", "example.com"), (sent.User, sent.Host));
    }

    /// <summary>What the guide to signing in has you do where you get the token yourself: PnP.Core tells the address that each is for.</summary>
    [Fact]
    public async Task Nothing_is_sent_to_a_host_that_the_authentication_provider_throws_for()
    {
        var signIn = new ExternalAuthenticationProvider((address, _) =>
            address.Host == "contoso.sharepoint.com" ? "token" : throw new InvalidOperationException($"There is no token for {address.Host}."));
        await using var sharePoint = HttpSharePoint.ForListContexts(
            services => services.Configure<PnPCoreOptions>(options => options.DefaultAuthenticationProvider = signIn));
        sharePoint.AnswerAlone = _ => (HttpStatusCode.NotFound, "");

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => QueryAsync(sharePoint, "https://contoso.sharepoint.com/sites/sales"));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => QueryAsync(sharePoint, OnAnotherHost));

        Assert.Equal("There is no token for example.com.", error.Message);
        var sent = Assert.Single(sharePoint.SentAs);
        Assert.Equal(("token", "contoso.sharepoint.com"), (sent.User, sent.Host));
    }

    private static async Task QueryAsync(HttpSharePoint sharePoint, string address)
    {
        await using var context = sharePoint.CreateListContext(options => options.BindSiteRole("CustomerSite", new Uri(address)));
        await context.Notes.ToListAsync();
    }
}
