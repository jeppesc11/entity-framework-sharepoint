using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// SharePoint as PnP.Core reaches it over HTTP, for tests of the production gateway: it lets a Site be opened, records each
/// request of a batch, and answers it as told. PnP.Core itself is the real one, in the pipeline <c>AddListContext</c> configures.
/// </summary>
internal sealed partial class HttpSharePoint : HttpMessageHandler, IAsyncDisposable
{
    public static readonly Uri Site = new("https://contoso.sharepoint.com/sites/a");

    private readonly ServiceProvider _services;

    private HttpSharePoint(bool withListContext)
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddPnPCore(options =>
        {
            options.DisableTelemetry = true;
            options.DefaultAuthenticationProvider = new SignedIn(this);
            options.HttpRequests.SharePointRest.DelayInSeconds = 0;
            options.HttpRequests.SharePointRest.MaxRetries = 2;
        });
        if (withListContext)
        {
            services.AddListContext<NotesContext>();
        }

        services.AddHttpClient(nameof(SharePointRestClient)).ConfigurePrimaryHttpMessageHandler(() => this);
        _services = services.BuildServiceProvider();
        Gateway = new PnPCoreSharePointGateway(_services.GetRequiredService<IPnPContextFactory>, new PnPCoreMetadataScope());
    }

    /// <summary>The production gateway, connected to <see cref="Site"/>.</summary>
    public PnPCoreSharePointGateway Gateway { get; }

    /// <summary>Every request of every batch, in the order they were sent.</summary>
    public List<BatchedRequest> Batched { get; } = [];

    /// <summary>Answers one request of a batch with its status and, unless empty, a JSON body.</summary>
    public Func<BatchedRequest, (HttpStatusCode Status, string Json)> Answer { get; set; } = _ => (HttpStatusCode.NoContent, "");

    /// <summary>When set, answers a request that PnP.Core sends by itself, as it does the only one of a batch that reads, with its status and a JSON body.</summary>
    public Func<string, (HttpStatusCode Status, string Json)>? AnswerAlone { get; set; }

    /// <summary>When set, SharePoint refuses every batch as a whole with this status.</summary>
    public HttpStatusCode? RefusesBatches { get; set; }

    /// <summary>When set, the response to a batch ends after this many answers, without the line that closes the last: it is cut short on its way.</summary>
    public int? AnswersAtMost { get; set; }

    /// <summary>When set, a batch is answered with this page instead of by SharePoint, as by a proxy that wants the user to sign in.</summary>
    public string? Page { get; set; }

    /// <summary>Whether signing in fails from now on, as when a certificate has expired.</summary>
    public bool RefusesSignIn { get; set; }

    /// <summary>Opens the Site.</summary>
    /// <param name="withListContext">Whether <c>AddListContext</c> is called too, which puts the library's handlers in PnP.Core's pipeline.</param>
    public static async Task<HttpSharePoint> ConnectAsync(bool withListContext = true)
    {
        var sharePoint = new HttpSharePoint(withListContext);
        await sharePoint.Gateway.ConnectAsync(Site, CancellationToken.None);
        return sharePoint;
    }

    /// <summary>SharePoint's error, as a refused request of a batch carries it.</summary>
    public static string Error(string code, string message) =>
        $$$$"""{"odata.error":{"code":"{{{{code}}}}","message":{"lang":"en-US","value":"{{{{message}}}}"}}}""";

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var path = request.RequestUri!.AbsolutePath;
        if (!path.EndsWith("/_api/$batch", StringComparison.Ordinal))
        {
            if (AnswerAlone is { } answer)
            {
                var (status, json) = answer(Uri.UnescapeDataString(path));
                return new HttpResponseMessage(status) { Content = new StringContent(json, Encoding.UTF8, "application/json") };
            }

            return Json(path.EndsWith("/_api/Web", StringComparison.Ordinal)
                ? $$$$"""{"Id":"22222222-2222-2222-2222-222222222222","Url":"{{{{Site}}}}","RegionalSettings":{"TimeZone":{"Id":93}}}"""
                : """{"Id":"33333333-3333-3333-3333-333333333333","GroupId":"00000000-0000-0000-0000-000000000000"}""");
        }

        var requests = Parts(await request.Content!.ReadAsStringAsync(cancellationToken)).ToList();
        Batched.AddRange(requests);
        if (RefusesBatches is { } refusal)
        {
            var refused = Json(Error("-1, Microsoft.SharePoint.Client.InvalidClientQueryException", "Refused."));
            refused.StatusCode = refusal;
            refused.Headers.RetryAfter = refusal == HttpStatusCode.ServiceUnavailable ? new RetryConditionHeaderValue(TimeSpan.Zero) : null;
            return refused;
        }

        if (Page is { } page)
        {
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(page, Encoding.UTF8, "text/html") };
        }

        var answers = new StringBuilder();
        foreach (var (status, json) in requests.Select(Answer).Take(AnswersAtMost ?? requests.Count))
        {
            answers.Append("--batchresponse_1\r\nContent-Type: application/http\r\nContent-Transfer-Encoding: binary\r\n\r\n");
            answers.Append($"HTTP/1.1 {(int)status} {status}\r\nCONTENT-TYPE: application/json;odata=minimalmetadata;streaming=true;charset=utf-8\r\n\r\n{json}\r\n");
        }

        if (AnswersAtMost is null)
        {
            answers.Append("--batchresponse_1--\r\n");
        }

        var response = new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(answers.ToString()) };
        response.Content.Headers.Remove("Content-Type");
        response.Content.Headers.TryAddWithoutValidation("Content-Type", "multipart/mixed; boundary=batchresponse_1");
        return response;
    }

    private static HttpResponseMessage Json(string json) =>
        new(HttpStatusCode.OK) { Content = new StringContent(json, Encoding.UTF8, "application/json") };

    /// <summary>The requests of a batch: each a request line, its headers, an empty line and its body.</summary>
    private static IEnumerable<BatchedRequest> Parts(string batch)
    {
        foreach (Match part in RequestPart().Matches(batch.ReplaceLineEndings("\n")))
        {
            var headers = part.Groups["headers"].Value.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(h => h.Split(": ", 2)).ToList();
            yield return new BatchedRequest(
                part.Groups["method"].Value,
                part.Groups["url"].Value.Replace($"{Site}/", ""),
                headers.Where(h => h[0].Equals("If-Match", StringComparison.OrdinalIgnoreCase)).Select(h => h[1]).ToList(),
                part.Groups["body"].Value.Trim());
        }
    }

    [GeneratedRegex(@"^(?<method>[A-Z]+) (?<url>https://\S+) HTTP/1\.1\n(?<headers>(?:[^\n]+\n)*)(?<body>.*?)(?=^--)", RegexOptions.Multiline | RegexOptions.Singleline)]
    private static partial Regex RequestPart();

    public async ValueTask DisposeAsync() => await _services.DisposeAsync();

    protected override void Dispose(bool disposing)
    {
        // The handler factory disposes it when its lifetime ends; the test's requests go on.
    }

    /// <summary>One request of a batch, as it was sent.</summary>
    /// <param name="Method">Its method.</param>
    /// <param name="Url">Its URL, from the Site's.</param>
    /// <param name="IfMatch">Every <c>If-Match</c> it carries, however the header is spelled: PnP.Core adds one of its own.</param>
    /// <param name="Body">Its body.</param>
    public sealed record BatchedRequest(string Method, string Url, IReadOnlyList<string> IfMatch, string Body);

    private sealed class SignedIn(HttpSharePoint sharePoint) : IAuthenticationProvider
    {
        public Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) => GetAccessTokenAsync(resource);

        public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) => GetAccessTokenAsync(resource);

        public Task<string> GetAccessTokenAsync(Uri resource) =>
            sharePoint.RefusesSignIn ? throw new InvalidOperationException("The certificate has expired.") : Task.FromResult("token");
    }
}
