using System.Net.Http.Headers;
using PnP.Core.Services;

namespace SharePoint.Lists.Tests;

/// <summary>One user's sign-in. Their name is their token.</summary>
internal sealed class SignedInAs(string name) : IAuthenticationProvider
{
    public async Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) =>
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await GetAccessTokenAsync(resource));

    public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) => GetAccessTokenAsync(resource);

    public Task<string> GetAccessTokenAsync(Uri resource) => Task.FromResult(name);
}
