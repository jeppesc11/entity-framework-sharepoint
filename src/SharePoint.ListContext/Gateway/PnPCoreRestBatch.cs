using System.Text.Json;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// The library's own REST requests to a Site, sent in one PnP.Core batch and each answered on its own: one SharePoint refuses
/// does not stop the others.
/// </summary>
/// <param name="site">The Site's context.</param>
internal sealed class PnPCoreRestBatch(PnPContext site)
{
    private readonly Batch _batch = site.NewBatch();
    private readonly List<BatchRequest> _requests = [];
    private readonly List<RestRequest> _given = [];

    /// <summary>The Site's context.</summary>
    public PnPContext Site => site;

    /// <summary>What PnP.Core was given to send, in the order it was added.</summary>
    public IReadOnlyList<RestRequest> Requests => _given;

    /// <summary>Adds a request to the batch, which sends nothing yet.</summary>
    /// <param name="method">The HTTP method.</param>
    /// <param name="url">The URL, from the Site's.</param>
    /// <param name="json">The body; <c>null</c> for none.</param>
    /// <param name="ifMatch">
    /// The <c>If-Match</c> header. PnP.Core gives a request without one <c>If-Match: *</c>, so a request that must not change
    /// whatever the item holds has to have it.
    /// </param>
    public async Task AddAsync(HttpMethod method, string url, string? json = null, string? ifMatch = null)
    {
        await site.Web.ExecuteRequestBatchAsync(_batch, new ApiRequest(method, ApiRequestType.SPORest, url, json, Headers(ifMatch)))
            .ConfigureAwait(false);
        _requests.Add(_batch.Requests.Values[^1]);
        _given.Add(new RestRequest(method, url, json, ifMatch));
    }

    /// <summary>Sends the batch, and returns SharePoint's answer to each request, in the order they were added.</summary>
    public async Task<IReadOnlyList<RestAnswer>> SendAsync()
    {
        var refusals = (await site.ExecuteAsync(_batch, throwOnError: false).ConfigureAwait(false)).ToDictionary(r => r.BatchRequestId);
        return _requests.Select(r => new RestAnswer(r.ResponseJson, refusals.GetValueOrDefault(r.Id))).ToList();
    }

    /// <summary>
    /// A request's headers: minimal metadata, so a body needs no type, and the answer to an Add carries its item's ETag. The key
    /// is spelled <c>IF-MATCH</c> on purpose: PnP.Core adds its own <c>If-Match: *</c>, which would override it, to every
    /// batched request whose headers lack that exact key. Before a write leaves, <see cref="VersionsSent"/> sees whether that still holds.
    /// </summary>
    private static Dictionary<string, string> Headers(string? ifMatch)
    {
        var headers = new Dictionary<string, string>
        {
            ["Accept"] = "application/json;odata=minimalmetadata",
            ["Content-Type"] = "application/json;odata=minimalmetadata",
        };
        if (ifMatch is not null)
        {
            headers["IF-MATCH"] = ifMatch;
        }

        return headers;
    }
}

/// <summary>One request of a <see cref="PnPCoreRestBatch"/>, as PnP.Core was given it.</summary>
/// <param name="Method">The HTTP method.</param>
/// <param name="Url">The URL, from the Site's.</param>
/// <param name="Json">The body; <c>null</c> for none.</param>
/// <param name="IfMatch">The <c>If-Match</c> header; <c>null</c> for none.</param>
internal sealed record RestRequest(HttpMethod Method, string Url, string? Json, string? IfMatch);

/// <summary>
/// What PnP.Core noted of SharePoint's answer to one request of a <see cref="PnPCoreRestBatch"/>. It passes over an answer with
/// neither JSON nor the status <c>204</c>, and then has nothing to tell a refusal from a success by, or from no answer at all.
/// </summary>
/// <param name="Json">The body of the answer, empty for a <c>204</c>; <c>null</c> if nothing was noted.</param>
/// <param name="Refusal">Why SharePoint did not carry the request out, if a refusal was noted.</param>
internal readonly record struct RestAnswer(string? Json, BatchResult? Refusal)
{
    /// <summary>The body, for a request that is answered with one.</summary>
    public JsonDocument Read() =>
        JsonDocument.Parse(Json ?? throw new InvalidOperationException("SharePoint carried out a request that it answers with JSON, but answered without."));
}
