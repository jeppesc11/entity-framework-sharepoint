using Microsoft.Identity.Client;
using PnP.Core.Services;

namespace SharePoint.Lists.Tool;

/// <summary>
/// Makes PnP.Core's sign-in in the browser give up at last, and open one browser at a time. MSAL cannot tell that the browser
/// was closed, or that its page shows an error, as it does for a redirect URI the app registration does not have: it waits
/// for an answer that never comes. PnP.Core opens a browser for every request sent before the first sign-in is done.
/// </summary>
/// <param name="browser">PnP.Core's sign-in.</param>
/// <param name="patience">How long to wait for the user.</param>
internal sealed class BrowserAuthentication(IAuthenticationProvider browser, TimeSpan patience) : IAuthenticationProvider, IDisposable
{
    private readonly SemaphoreSlim _oneAtATime = new(1);

    public Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) =>
        SignInAsync(async () =>
        {
            await browser.AuthenticateRequestAsync(resource, request);
            return true;
        });

    public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) =>
        SignInAsync(() => browser.GetAccessTokenAsync(resource, scopes));

    public Task<string> GetAccessTokenAsync(Uri resource) =>
        SignInAsync(() => browser.GetAccessTokenAsync(resource));

    public void Dispose() => _oneAtATime.Dispose();

    private async Task<T> SignInAsync<T>(Func<Task<T>> signIn)
    {
        await _oneAtATime.WaitAsync();
        try
        {
            return await signIn().WaitAsync(patience);
        }
        catch (TimeoutException unanswered)
        {
            // As MSAL's own failures, so that it ends the run: a ScaffoldingException is one Site's, and the next Site is tried.
            throw new MsalClientException(
                MsalError.RequestTimeout,
                $"nobody signed in within {patience.TotalMinutes:0} minutes. Run the tool again to sign in.",
                unanswered);
        }
        finally
        {
            _oneAtATime.Release();
        }
    }
}
