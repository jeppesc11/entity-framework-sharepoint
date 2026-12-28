namespace SharePoint.Lists.Tool;

/// <summary>
/// Has each answer arrive whole before PnP.Core gets it, and so within the time limit for its HTTP requests. PnP.Core 1.18 and 1.19 read the answer to a <c>$batch</c>
/// outside that limit, so one that stalled halfway, as when a firewall drops the connection, would keep the tool waiting for ever.
/// </summary>
/// <remarks>
/// If an answer breaks off here, PnP.Core sends the request again. The tool only reads, and only small answers, so it does this to every request. The library does it to its
/// own only, since the application sends others through the same client.
/// </remarks>
internal sealed class WholeAnswers : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var response = await base.SendAsync(request, cancellationToken);
        await response.Content.ReadAsByteArrayAsync(cancellationToken); // Which keeps it, so that PnP.Core can still read it.
        return response;
    }
}
