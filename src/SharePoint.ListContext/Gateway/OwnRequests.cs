namespace SharePoint.Lists.Gateway;

/// <summary>
/// A request of the library's own being sent: set around what the gateway has PnP.Core send, and seen by the <see cref="WholeAnswerHandler"/> through the
/// async flow, so it is told apart from what the application sends itself through PnP.Core, which uses the same HTTP client.
/// </summary>
internal sealed class OwnRequestScope : IDisposable
{
    private static readonly AsyncLocal<OwnRequestScope?> Latest = new();

    private volatile bool _ended;

    private OwnRequestScope()
    {
    }

    /// <summary>Whether this async flow is sending a request of the library's own.</summary>
    public static bool IsActive => Latest.Value is { _ended: false };

    /// <summary>Marks the rest of the calling async flow as sending requests of the library's own.</summary>
    public static OwnRequestScope Begin() => Latest.Value = new OwnRequestScope();

    /// <summary>
    /// Ends it wherever it has flowed to, and not only here: what the application starts in the meantime, such as a log that writes in the background, may go on
    /// long after it.
    /// </summary>
    public void Dispose() => _ended = true;
}

/// <summary>
/// Has the answer to a request of the library's own arrive whole before PnP.Core gets it, and so within the time limit for PnP.Core's HTTP requests. PnP.Core
/// 1.18 and 1.19 read the answers to <c>$batch</c> and <c>ProcessQuery</c> outside that limit (its issue 1933). If the connection went silent halfway through
/// one, as when a firewall drops it, nothing ever ended the wait, and every List Context that needs the same answer waited too.
/// </summary>
/// <remarks>
/// What the application sends itself stays as it is. A file that it streams is not to be read into memory. And when an answer breaks off while a handler reads
/// it, PnP.Core's retry handler sends the request again, which for a batch of new items could create them twice. For the library's own requests neither matters:
/// PnP.Core makes a text of each answer anyway, a query only reads, asking for a user twice does nothing more than asking once, and the
/// <see cref="WriteGuardHandler"/> stops a second try of a save.
/// </remarks>
internal sealed class WholeAnswerHandler : DelegatingHandler
{
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        if (!OwnRequestScope.IsActive)
        {
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }

        var response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);

        // Reading the content buffers it, so PnP.Core can still read it. That goes for an error too, whose text PnP.Core puts in its exception.
        await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
        return response;
    }
}
