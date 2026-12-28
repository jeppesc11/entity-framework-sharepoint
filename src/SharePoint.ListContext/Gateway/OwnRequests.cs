using System.Globalization;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// A request of the library's own being sent: set around what the gateway has PnP.Core send, and seen by the <see cref="GivingUpHandler"/> through the
/// async flow, so it is told apart from what the application sends itself through PnP.Core, which uses the same HTTP client. It brings the caller's token along,
/// which PnP.Core is not given (<see cref="PnPCoreSharePointGateway.ConnectAsync"/>).
/// </summary>
/// <remarks>
/// It is sent, and its answer read, in the invariant culture. PnP.Core 1.18 and 1.19 write SharePoint's error numbers, which are negative, and find the address of the Site in that of a
/// request, by the culture of the thread. In Swedish and Arabic a number then begins with something else than <c>-</c>, and in Thai a batch goes to a wrong address. Nothing else mends the
/// address, so a sign-in, an HTTP handler and a logger of the application's see that culture too. The language of texts, <see cref="CultureInfo.CurrentUICulture"/>, stays.
/// </remarks>
internal sealed class OwnRequestScope : IDisposable
{
    private static readonly AsyncLocal<OwnRequestScope?> Latest = new();

    private volatile bool _ended;

    private OwnRequestScope(CancellationToken caller) => Caller = caller;

    /// <summary>The scope that this async flow is in, if it is sending a request of the library's own.</summary>
    public static OwnRequestScope? Current => Latest.Value is { _ended: false } own ? own : null;

    /// <summary>The token of the only one who wants the answers. What has not been sent when it is cancelled is not sent any more.</summary>
    public CancellationToken Caller { get; }

    /// <summary>
    /// Marks the rest of the calling async flow as sending requests of the library's own. Only an async method may call it: .NET gives whoever called that their own culture back, also when
    /// it fails.
    /// </summary>
    /// <param name="caller">
    /// The caller's token, or none if the answers are wanted also without the caller, since List Contexts share some.
    /// </param>
    public static OwnRequestScope Begin(CancellationToken caller)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        return Latest.Value = new OwnRequestScope(caller);
    }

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
        if (SentRequest.Current is not { } sent)
        {
            return await base.SendAsync(request, cancellationToken).ConfigureAwait(false);
        }

        try
        {
            var response = await base.SendAsync(request, cancellationToken).ConfigureAwait(false);

            // Reading the content buffers it, so PnP.Core can still read it. That goes for an error too, whose text PnP.Core puts in its exception.
            await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);
            return response;
        }
        finally
        {
            // From here on the request may be let go if its caller has gone. Not a save that SharePoint may have carried out: a handler of the application's that saw it cancelled then
            // could lose the answer, which nobody else would tell the caller of.
            if (WriteScope.Current is not { MayHaveBeenCarriedOut: true })
            {
                sent.ComesBack();
            }
        }
    }
}
