using System.Collections.Concurrent;
using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Net.Sockets;
using System.Text;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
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

    /// <summary>The id that SharePoint gives every request: in a header, and in what CSOM answers with.</summary>
    public const string RequestId = "5f3a81a1-40a5-9000-c5f2-2bd0a3a7f1c4";

    private readonly ServiceProvider _services;

    private HttpSharePoint(bool withListContext, Action<IServiceCollection>? register = null, bool isDevelopment = false)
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
        register?.Invoke(services);
        _services = services.BuildServiceProvider(new ServiceProviderOptions { ValidateScopes = isDevelopment, ValidateOnBuild = isDevelopment });
        Gateway = new PnPCoreSharePointGateway(_services.GetRequiredService<IPnPContextFactory>, new PnPCoreMetadataScope(TimeProvider.System));
    }

    /// <summary>The production gateway, connected to <see cref="Site"/>.</summary>
    public PnPCoreSharePointGateway Gateway { get; }

    /// <summary>The URL of every request that was sent, from the Site's, in the order they were sent. A batch is one.</summary>
    public ConcurrentQueue<string> Sent { get; } = [];

    /// <summary>The query string of every request that was sent, in the order they were sent, and empty for one without. PnP.Core loads a List by the id it has there.</summary>
    public ConcurrentQueue<string> QueryStrings { get; } = [];

    /// <summary>Whom every request was sent as, by the token it had, the host that got it, and what it asked for, in the order they were sent.</summary>
    public ConcurrentQueue<(string? User, string Host, string Body)> SentAs { get; } = [];

    /// <summary>Every request of every batch, in the order they were sent.</summary>
    public List<BatchedRequest> Batched { get; } = [];

    /// <summary>Answers one request of a batch with its status and, unless empty, a JSON body. Until a test sets it, each of them fails.</summary>
    public Func<BatchedRequest, (HttpStatusCode Status, string Json)> Answer { get; set; } =
        request => throw NoAnswerTo($"{request.Method} {request.Url}", nameof(Answer));

    /// <summary>
    /// Answers a request that PnP.Core sends by itself, as it does the only one of a batch that reads, with its status and a JSON body; <c>null</c> for one
    /// that it has no answer to. That fails, unless it is one of the two that open the Site, or asks for one of <see cref="Lists"/>.
    /// </summary>
    public Func<string, (HttpStatusCode Status, string Json)?> AnswerAlone { get; set; } = _ => null;

    /// <summary>The Lists that are found by their ids, each as <see cref="ListOf"/> describes it. PnP.Core asks for one at a time, by itself.</summary>
    public Dictionary<Guid, string> Lists { get; } = [];

    /// <summary>What the regional settings of every Site call the morning. They come with the Site when it is opened.</summary>
    public string Morning { get; set; } = "AM";

    /// <summary>What every query finds: items in JSON, as CSOM has them, with a comma between.</summary>
    public string Items { get; set; } = "";

    /// <summary>What every query finds on the pages after the first, each as <see cref="Items"/>.</summary>
    public IReadOnlyList<string> NextPages { get; set; } = [];

    /// <summary>When set, SharePoint refuses every query, in these words. CSOM answers with the status of a success all the same.</summary>
    public string? RefusesQueriesWith { get; set; }

    /// <summary>When set, SharePoint refuses every batch as a whole with this status, and asks for a wait if it is a 503, as its own always do.</summary>
    public HttpStatusCode? RefusesBatches { get; set; }

    /// <summary>When set, the response to a batch ends after this many answers, without the line that closes the last: it is cut short on its way.</summary>
    public int? AnswersAtMost { get; set; }

    /// <summary>Which requests of a batch are carried out without an answer. The response is complete all the same, with the line that closes the last answer.</summary>
    public Func<BatchedRequest, bool> LeavesOut { get; set; } = _ => false;

    /// <summary>When set, a batch is answered with this page instead of by SharePoint, as by a proxy that wants the user to sign in.</summary>
    public string? Page { get; set; }

    /// <summary>
    /// The whole body of a response with the status 200 that comes instead of SharePoint's, as from a proxy on the way, by the URL as in <see cref="Arrives"/>; <c>null</c> to let
    /// SharePoint answer. It is asked for each request.
    /// </summary>
    public Func<string, string?> ComesInstead { get; set; } = _ => null;

    /// <summary>How much of an answer arrives, by the URL of its request, from the Site's. It is asked for each, once the request has come.</summary>
    public Func<string, Arrival> Arrives { get; set; } = _ => Arrival.Whole;

    /// <summary>How long SharePoint works on a request before it answers, by the URL as in <see cref="Arrives"/>.</summary>
    public Func<string, TimeSpan> Takes { get; set; } = _ => TimeSpan.Zero;

    /// <summary>What has to be done before SharePoint answers a request, by the URL as in <see cref="Arrives"/>. It is asked for each, once the request has come.</summary>
    public Func<string, Task> AnswersAfter { get; set; } = _ => Task.CompletedTask;

    /// <summary>
    /// The status of a refusal, and how long it asks to wait, if it does, by the URL as in <see cref="Arrives"/>; <c>null</c> to answer the request. It is asked for each.
    /// </summary>
    public Func<string, (HttpStatusCode Status, TimeSpan? RetryAfter)?> Refuses { get; set; } = _ => null;

    /// <summary>
    /// What a gateway on the way answers when it has lost SharePoint's response to a batch, which SharePoint has carried out by then: a status, and how long to wait if it says so;
    /// <c>null</c> to hand SharePoint's response on. It is asked for each batch.
    /// </summary>
    public Func<(HttpStatusCode Status, TimeSpan? RetryAfter)?> LosesResponse { get; set; } = () => null;

    /// <summary>Whether signing in fails from now on, as when a certificate has expired.</summary>
    public bool RefusesSignIn { get; set; }

    /// <summary>Whom a request is signed in as. It is asked for each.</summary>
    public Func<string> User { get; set; } = () => "app";

    /// <summary>Opens the Site.</summary>
    /// <param name="withListContext">Whether <c>AddListContext</c> is called too, which puts the library's handlers in PnP.Core's pipeline.</param>
    public static async Task<HttpSharePoint> ConnectAsync(bool withListContext = true)
    {
        var sharePoint = new HttpSharePoint(withListContext);
        await sharePoint.Gateway.ConnectAsync(Site, CancellationToken.None);
        return sharePoint;
    }

    /// <summary>The gateway of one more List Context of the application's, which has opened no Site yet.</summary>
    public PnPCoreSharePointGateway CreateGateway() =>
        new(_services.GetRequiredService<IPnPContextFactory>, _services.GetRequiredService<PnPCoreMetadataScope>());

    /// <summary>One that no gateway has opened the Site of yet, for List Contexts of the application's.</summary>
    /// <param name="register">Registers what the application has besides PnP.Core and the List Contexts.</param>
    /// <param name="isDevelopment">Whether .NET finds services with the wrong lifetime, as it does in Development, and by default nowhere else.</param>
    public static HttpSharePoint ForListContexts(Action<IServiceCollection>? register = null, bool isDevelopment = false) =>
        new(withListContext: true, register, isDevelopment);

    /// <summary>One for a program that uses PnP.Core without <c>AddListContext</c>, as the scaffold tool does.</summary>
    /// <param name="register">Registers what the program has besides PnP.Core.</param>
    public static HttpSharePoint ForPnPCoreAlone(Action<IServiceCollection>? register = null) => new(withListContext: false, register);

    /// <summary>The application's root service provider.</summary>
    public IServiceProvider Services => _services;

    /// <summary>A List Context as the application gets one, whose Site Role is this Site.</summary>
    public NotesContext CreateListContext(Action<ListContextOptions>? configure = null) =>
        _services.GetRequiredService<IListContextFactory<NotesContext>>().Create(options =>
        {
            options.BindSiteRole("CustomerSite", Site);
            configure?.Invoke(options);
        });

    /// <summary>A context of PnP.Core's own on the Site, as an application has one for what it does without the library.</summary>
    public Task<PnPContext> CreatePnPContextAsync() => _services.GetRequiredService<IPnPContextFactory>().CreateAsync(Site);

    /// <summary>A List with its columns and its one content type, as SharePoint gives them to PnP.Core.</summary>
    public static string ListOf(Guid id, params Field[] fields) => ListThatMayRequireApproval(id, requiresApproval: false, fields);

    /// <summary>The same, of a List that requires approval or does not.</summary>
    public static string ListThatMayRequireApproval(Guid id, bool requiresApproval, params Field[] fields) =>
        new JsonObject
        {
            ["Id"] = id,
            ["ItemCount"] = 0,
            ["EnableModeration"] = requiresApproval,
            ["ContentTypes"] = new JsonArray(new JsonObject { ["StringId"] = "0x0100A1", ["Name"] = "Item" }),
            ["Fields"] = new JsonArray([.. fields.Select(field => field.ToJson())]),
        }.ToJsonString();

    /// <summary>SharePoint's error, as a refused request of a batch carries it.</summary>
    public static string Error(string code, string message) =>
        $$$$"""{"odata.error":{"code":"{{{{code}}}}","message":{"lang":"en-US","value":"{{{{message}}}}"}}}""";

    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var path = request.RequestUri!.AbsolutePath;
        var end = path.IndexOf("/_", StringComparison.Ordinal);
        var site = new Uri(request.RequestUri, path[..Math.Max(end, 1)]); // Site, unless a test binds another. The path of the root Site is "/".
        var url = Uri.UnescapeDataString(path[(end + 1)..]);
        Sent.Enqueue(url);
        QueryStrings.Enqueue(Uri.UnescapeDataString(request.RequestUri.Query));
        var arrival = Arrives(url);
        await WorkAsync(Takes(url), AnswersAfter(url), cancellationToken);
        if (Refuses(url) is var (status, retryAfter))
        {
            return WithoutABody(status, retryAfter);
        }

        if (ComesInstead(url) is { } body)
        {
            return Json(body);
        }

        var response = await AnswerAsync(request, site, url, cancellationToken);
        if (arrival != Arrival.Whole)
        {
            response.Content = new StreamContent(new HalfAnAnswer(await response.Content.ReadAsByteArrayAsync(cancellationToken), arrival));
        }

        return response;
    }

    /// <summary>A request that is cancelled meanwhile fails as over a real connection, where the innermost error is that of an aborted I/O operation.</summary>
    private static async Task WorkAsync(TimeSpan time, Task done, CancellationToken cancellationToken)
    {
        try
        {
            await Task.Delay(time, cancellationToken);
            await done.WaitAsync(cancellationToken);
        }
        catch (OperationCanceledException)
        {
            var aborted = new IOException("Unable to read data from the transport connection.", new SocketException((int)SocketError.OperationAborted));
            throw new TaskCanceledException("The operation was canceled.", aborted, cancellationToken);
        }
    }

    private async Task<HttpResponseMessage> AnswerAsync(HttpRequestMessage request, Uri site, string url, CancellationToken cancellationToken)
    {
        var path = request.RequestUri!.AbsolutePath;
        SentAs.Enqueue((
            request.Headers.Authorization?.Parameter,
            request.RequestUri.Host,
            request.Content is { } content ? await content.ReadAsStringAsync(cancellationToken) : ""));
        if (path.EndsWith("/_vti_bin/client.svc/ProcessQuery", StringComparison.Ordinal))
        {
            return Json(FoundBy(await request.Content!.ReadAsStringAsync(cancellationToken)));
        }

        if (url != "_api/$batch") // What SharePoint does with a batch at any other address, nobody has tried.
        {
            var query = Uri.UnescapeDataString(request.RequestUri.Query);
            var (status, json) = AnswerAlone(Uri.UnescapeDataString(path)) ?? (HttpStatusCode.OK, url switch
            {
                "_api/Web" => $$$$"""{"Id":"22222222-2222-2222-2222-222222222222","Url":"{{{{site}}}}","RegionalSettings":{{{{RegionalSettings}}}}}""",
                "_api/Site" => """{"Id":"33333333-3333-3333-3333-333333333333","GroupId":"00000000-0000-0000-0000-000000000000"}""",
                "_api/web/lists" when Lists.Count > 0 && ListId().Match(query) is { Success: true } id => $$"""{"value":[{{Lists.GetValueOrDefault(Guid.Parse(id.Groups["id"].ValueSpan))}}]}""",
                _ => throw NoAnswerTo($"{request.Method} {url}{query}", nameof(AnswerAlone)),
            });
            return new HttpResponseMessage(status) { Content = new StringContent(Selected(status, json, query), Encoding.UTF8, "application/json") };
        }

        var requests = Parts(await request.Content!.ReadAsStringAsync(cancellationToken)).ToList();
        lock (Batched)
        {
            Batched.AddRange(requests);
        }

        if (RefusesBatches is { } refusal)
        {
            var refused = Json(Error("-1, Microsoft.SharePoint.Client.InvalidClientQueryException", "Refused."));
            refused.StatusCode = refusal;
            refused.Headers.Add("SPRequestGuid", RequestId);
            refused.Headers.RetryAfter = refusal == HttpStatusCode.ServiceUnavailable ? new RetryConditionHeaderValue(TimeSpan.Zero) : null;
            return refused;
        }

        if (Page is { } page)
        {
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(page, Encoding.UTF8, "text/html") };
        }

        var answers = new StringBuilder();
        foreach (var asked in requests.Take(AnswersAtMost ?? requests.Count))
        {
            var (status, json) = Answer(asked);
            if (LeavesOut(asked))
            {
                continue;
            }

            answers.Append("--batchresponse_1\r\nContent-Type: application/http\r\nContent-Transfer-Encoding: binary\r\n\r\n");
            answers.Append($"HTTP/1.1 {(int)status} {status}\r\nCONTENT-TYPE: application/json;odata=minimalmetadata;streaming=true;charset=utf-8\r\n\r\n{Selected(status, json, Uri.UnescapeDataString(asked.Url))}\r\n");
        }

        if (AnswersAtMost is null)
        {
            answers.Append("--batchresponse_1--\r\n");
        }

        if (LosesResponse() is var (instead, retryAfter))
        {
            return WithoutABody(instead, retryAfter);
        }

        var response = new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(answers.ToString()) };
        response.Headers.Add("SPRequestGuid", RequestId);
        response.Content.Headers.Remove("Content-Type");
        response.Content.Headers.TryAddWithoutValidation("Content-Type", "multipart/mixed; boundary=batchresponse_1");
        return response;
    }

    /// <summary>What a query finds on the page it asks for, after the number of the query, as CSOM has it.</summary>
    private string FoundBy(string query)
    {
        if (RefusesQueriesWith is { } words)
        {
            return $$"""[{"ErrorInfo":{"ErrorMessage":"{{words}}","ErrorValue":null,"ErrorCode":-2146232832,"ErrorTypeName":"Microsoft.SharePoint.SPException"},"TraceCorrelationId":"{{RequestId}}"}]""";
        }

        if (QueryNumber().Match(query) is not { Success: true } match)
        {
            return """[{"ErrorInfo":null}]"""; // A change that PnP.Core makes this way, such as a system update, and not a query.
        }

        var number = match.Groups["number"].Value;
        var page = NextPage().Match(query) is { Success: true } next ? int.Parse(next.Groups["page"].ValueSpan, CultureInfo.InvariantCulture) : 0;
        var items = page == 0 ? Items : NextPages[page - 1];
        var position = page < NextPages.Count ? $$"""{"_ObjectType_":"SP.ListItemCollectionPosition","PagingInfo":"Paged=TRUE&p_ID={{page + 1}}"}""" : "null";
        return $$"""[{"ErrorInfo":null},{{number}},{"_ObjectType_":"SP.ListItemCollection","ListItemCollectionPosition":{{position}},"_Child_Items_":[{{items}}]}]""";
    }

    /// <summary>What a request ends with that the test did not count on. An answer that fits anything would hide it.</summary>
    private static InvalidOperationException NoAnswerTo(string request, string property) => new($"The test has no answer to {request}. Give it one with {property}.");

    /// <summary>PnP.Core asks for all of them when it opens a Site. If one that it needs to write an item were missing, it would ask again.</summary>
    private string RegionalSettings =>
        $$$"""{"AM":"{{{Morning}}}","DateFormat":0,"DateSeparator":"/","DecimalSeparator":".","TimeZone":{"Id":93}}""";

    /// <summary>
    /// An answer with only what its request selects, as SharePoint gives it. PnP.Core throws on reading what it did not get, so if the library reads something without asking for it, that fails
    /// here too, and not only on a tenant.
    /// </summary>
    private static string Selected(HttpStatusCode status, string json, string url)
    {
        if (status != HttpStatusCode.OK || json.Length == 0 || Selection().Match(url) is not { Success: true } selection)
        {
            return json;
        }

        var answer = JsonNode.Parse(json)!;
        KeepOnly(selection.Groups["names"].Value.Split(','), answer["value"] ?? answer);
        return answer.ToJsonString();
    }

    /// <summary>Takes out of an object, or of each in an array, what is not selected. What is selected within a property is named after it, as in <c>Fields/Title</c>.</summary>
    private static void KeepOnly(IReadOnlyList<string> selected, JsonNode? value)
    {
        foreach (var one in value as JsonArray ?? [])
        {
            KeepOnly(selected, one);
        }

        foreach (var (name, inner) in (value as JsonObject)?.ToList() ?? [])
        {
            var within = selected.Where(path => path.StartsWith($"{name}/", StringComparison.Ordinal)).Select(path => path[(name.Length + 1)..]).ToList();
            if (within.Count > 0)
            {
                KeepOnly(within, inner);
            }
            else if (!selected.Contains(name) && !selected.Contains("*"))
            {
                value!.AsObject().Remove(name);
            }
        }
    }

    private static HttpResponseMessage WithoutABody(HttpStatusCode status, TimeSpan? retryAfter)
    {
        var response = new HttpResponseMessage(status);
        response.Headers.RetryAfter = retryAfter is { } wait ? new RetryConditionHeaderValue(wait) : null;
        response.Headers.Add("SPRequestGuid", RequestId);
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

    [GeneratedRegex(@"^(?<method>[A-Z]+) (?<url>https://[^\n]+) HTTP/1\.1\n(?<headers>(?:[^\n]+\n)*)(?<body>.*?)(?=^--)", RegexOptions.Multiline | RegexOptions.Singleline)]
    private static partial Regex RequestPart();

    [GeneratedRegex(@"[?&]\$select=(?<names>[^&]+)")]
    private static partial Regex Selection();

    [GeneratedRegex(@"[?&]\$filter=Id\+eq\+\(guid'(?<id>[^']+)'\)")]
    private static partial Regex ListId();

    [GeneratedRegex("<Query Id=\"(?<number>[0-9]+)\"")]
    private static partial Regex QueryNumber();

    /// <summary>The place that a query goes on from, as an earlier page has given it.</summary>
    [GeneratedRegex("Paged=TRUE&amp;p_ID=(?<page>[0-9]+)")]
    private static partial Regex NextPage();

    public async ValueTask DisposeAsync() => await _services.DisposeAsync();

    protected override void Dispose(bool disposing)
    {
        // The handler factory disposes it when its lifetime ends; the test's requests go on.
    }

    /// <summary>
    /// A column as SharePoint gives it to PnP.Core, by the names that SharePoint has for what it says. Some of that it says only of columns of some types, and PnP.Core throws on
    /// reading it of any other (verified on a tenant).
    /// </summary>
    /// <param name="InternalName">Its internal name.</param>
    /// <param name="FieldTypeKind">Its kind. That is the same for one value and for several, and <see cref="FieldType.Invalid"/> for managed metadata (verified on a tenant).</param>
    /// <param name="TypeAsString">Its type by name, if that says more than its kind, such as <c>LookupMulti</c>.</param>
    public sealed record Field(string InternalName, FieldType FieldTypeKind, string? TypeAsString = null)
    {
        public Guid Id { get; init; } = Guid.NewGuid();

        /// <summary>What it is called in the language of the one who asks; its internal name, if a test does not care.</summary>
        public string? Title { get; init; }

        public bool Required { get; init; }

        public bool ReadOnlyField { get; init; }

        public bool Hidden { get; init; }

        /// <summary>Whether it comes with the type of List, as <c>Title</c> does.</summary>
        public bool FromBaseType { get; init; }

        public string? DefaultValue { get; init; }

        /// <summary>The choices of a Choice column, for one value or several.</summary>
        public IReadOnlyList<string> Choices { get; init; } = [];

        /// <summary>Whether a Choice column takes other values too.</summary>
        public bool FillInChoice { get; init; }

        /// <summary>How a DateTime column shows its values: 0 for the date only, 1 with the time. Other columns have something else here, such as a Number column its decimals.</summary>
        public int DisplayFormat { get; init; } = 1;

        /// <summary>What a Calculated column gives.</summary>
        public FieldType OutputType { get; init; } = FieldType.Text;

        /// <summary>The List that a lookup column points at, in the format that the column was made with. SharePoint has a name here for some columns of its own.</summary>
        public string LookupList { get; init; } = "";

        /// <summary>Whether a lookup column only shows more of the item that another one leads to.</summary>
        public bool IsDependentLookup { get; init; }

        public bool Indexed { get; init; }

        public JsonNode ToJson()
        {
            var json = new JsonObject
            {
                ["Id"] = Id,
                ["InternalName"] = InternalName,
                ["Title"] = Title ?? InternalName,
                ["FieldTypeKind"] = (int)FieldTypeKind,
                ["TypeAsString"] = TypeAsString ?? $"{FieldTypeKind}",
                ["Required"] = Required,
                ["ReadOnlyField"] = ReadOnlyField,
                ["Hidden"] = Hidden,
                ["FromBaseType"] = FromBaseType,
                ["DefaultValue"] = DefaultValue,
                ["Indexed"] = Indexed,
            };
            if (FieldTypeKind is FieldType.Choice or FieldType.MultiChoice)
            {
                json["Choices"] = new JsonArray([.. Choices.Select(choice => JsonValue.Create(choice))]);
                json["FillInChoice"] = FillInChoice;
            }

            if (FieldTypeKind is FieldType.DateTime or FieldType.Number or FieldType.Currency or FieldType.Calculated or FieldType.URL)
            {
                json["DisplayFormat"] = DisplayFormat;
            }

            if (FieldTypeKind is FieldType.Calculated)
            {
                json["OutputType"] = (int)OutputType;
            }

            // Columns for people and managed metadata are lookups too, in how SharePoint makes them.
            if (FieldTypeKind is FieldType.Lookup or FieldType.User || json["TypeAsString"]!.GetValue<string>().StartsWith("TaxonomyFieldType", StringComparison.Ordinal))
            {
                json["LookupList"] = LookupList;
                json["IsDependentLookup"] = IsDependentLookup;
            }

            return json;
        }
    }

    /// <summary>One request of a batch, as it was sent.</summary>
    /// <param name="Method">Its method.</param>
    /// <param name="Url">Its URL, from the Site's.</param>
    /// <param name="IfMatch">Every <c>If-Match</c> it carries, however the header is spelled: PnP.Core adds one of its own.</param>
    /// <param name="Body">Its body.</param>
    public sealed record BatchedRequest(string Method, string Url, IReadOnlyList<string> IfMatch, string Body);

    /// <summary>The first half of an answer, and then what happens to the rest. Like a connection, it waits no longer than the token that it is read with.</summary>
    private sealed class HalfAnAnswer(byte[] whole, Arrival arrival) : MemoryStream(whole, 0, whole.Length / 2, writable: false)
    {
        public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default)
        {
            if (Position < Length)
            {
                return await base.ReadAsync(buffer, cancellationToken);
            }

            if (arrival == Arrival.BreaksOff)
            {
                throw new IOException("The connection was reset.", new SocketException((int)SocketError.ConnectionReset));
            }

            await Task.Delay(Timeout.Infinite, cancellationToken);
            return 0;
        }
    }

    private sealed class SignedIn(HttpSharePoint sharePoint) : IAuthenticationProvider
    {
        public async Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) =>
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await GetAccessTokenAsync(resource));

        public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) => GetAccessTokenAsync(resource);

        public Task<string> GetAccessTokenAsync(Uri resource) =>
            sharePoint.RefusesSignIn ? throw new InvalidOperationException("The certificate has expired.") : Task.FromResult(sharePoint.User());
    }
}

/// <summary>How much of an answer arrives.</summary>
public enum Arrival
{
    Whole,

    /// <summary>Half of it, and then nothing more, though the connection stays open: as when a firewall drops it without a word.</summary>
    Stalls,

    /// <summary>Half of it, and then the connection is reset.</summary>
    BreaksOff,
}
