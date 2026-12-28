using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// Signing in in the browser, with PnP.Core's own requests but a stub for the browser: a real sign-in needs a person.
/// The stub never gives a token, so nothing is sent.
/// </summary>
public sealed class BrowserAuthenticationTests
{
    /// <summary>PnP.Core has one name for every application that gives none.</summary>
    [Fact]
    public async Task The_tool_tells_SharePoint_its_name_and_its_version()
    {
        var version = new StringWriter();
        await ScaffoldCommand.RunAsync(["--version"], version, TextWriter.Null, _ => null, _ => throw new InvalidOperationException("Nobody signs in for that."));
        IServiceCollection? services = null;

        SharePointSignIn.ScaffolderWith(new StubBrowser(() => Task.CompletedTask), added => services = added);

        await using var provider = services!.BuildServiceProvider();
        Assert.Equal(
            $"NONISV|SharePoint.ListContext|Tool/{version.ToString().Trim()}",
            provider.GetRequiredService<SharePointRestClient>().Client.DefaultRequestHeaders.UserAgent.ToString());
    }

    [Fact]
    public async Task A_sign_in_nobody_finishes_ends_with_an_error_that_says_what_to_do()
    {
        // As MSAL does when the browser is closed, or its page shows an error such as a wrong redirect URI.
        var opened = 0;
        var browser = new StubBrowser(() =>
        {
            opened++;
            return Task.Delay(Timeout.Infinite);
        });
        var error = new StringWriter();

        var exitCode = await ScaffoldCommand.RunAsync(
            [
                "scaffold",
                "--site", "Hub=https://contoso.sharepoint.com/sites/hub",
                "--site", "CustomerSite=https://contoso.sharepoint.com/sites/customer-1",
                "--context", "PortalContext",
                "--namespace", "Contoso.Portal",
                "--tenant-id", "contoso.onmicrosoft.com",
                "--client-id", "11111111-2222-3333-4444-555555555555",
            ],
            new StringWriter(),
            error,
            _ => null,
            _ => SharePointSignIn.ScaffolderWith(new BrowserAuthentication(browser, TimeSpan.FromMilliseconds(50))));

        Assert.NotEqual(0, exitCode);
        var message = Assert.Single(error.ToString().Split(Environment.NewLine), line => line.StartsWith("error: ", StringComparison.Ordinal));
        Assert.StartsWith("error: Signing in failed: nobody signed in within ", message);
        Assert.Contains("http://localhost", message);
        Assert.Equal(1, opened); // Not once more for the second Site.
    }

    [Fact]
    public void No_browser_opens_until_something_is_read()
    {
        Assert.NotNull(SharePointSignIn.With(new BrowserSignIn("contoso.onmicrosoft.com", "11111111-2222-3333-4444-555555555555")));
    }

    [Fact]
    public void A_way_to_sign_in_it_does_not_know_is_refused_instead_of_opening_the_browser() =>
        Assert.Throws<NotSupportedException>(() => SharePointSignIn.With(new OtherSignIn()));

    [Fact]
    public async Task Requests_sent_at_once_open_one_browser_at_a_time()
    {
        var (open, most) = (0, 0);
        var browser = new StubBrowser(async () =>
        {
            most = Math.Max(most, Interlocked.Increment(ref open));
            await Task.Delay(20);
            Interlocked.Decrement(ref open);
        });
        using var authentication = new BrowserAuthentication(browser, TimeSpan.FromMinutes(1));

        await Task.WhenAll(Enumerable.Range(0, 5).Select(_ => authentication.GetAccessTokenAsync(new Uri("https://contoso.sharepoint.com/sites/hub"))));

        Assert.Equal(1, most);
    }

    private sealed record OtherSignIn() : SignIn("contoso.onmicrosoft.com", "11111111-2222-3333-4444-555555555555");

    private sealed class StubBrowser(Func<Task> signIn) : IAuthenticationProvider
    {
        public Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) => signIn();

        public async Task<string> GetAccessTokenAsync(Uri resource, string[] scopes)
        {
            await signIn();
            return "";
        }

        public Task<string> GetAccessTokenAsync(Uri resource) => GetAccessTokenAsync(resource, []);
    }
}
