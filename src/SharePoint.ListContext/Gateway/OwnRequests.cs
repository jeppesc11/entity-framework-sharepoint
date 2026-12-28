using System.Globalization;
using System.Net;
using System.Runtime.CompilerServices;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// A request of the library's own being sent: set around what the gateway has PnP.Core send, and seen by the <see cref="GivingUpHandler"/> through the
/// async flow. It brings the caller's token along, which PnP.Core is not given (<see cref="PnPCoreSharePointGateway.ConnectAsync"/>).
/// </summary>
/// <remarks>
/// <para>
/// The application's own code runs in the flow too, such as a sign-in, an HTTP handler and a logger, and what it sends through PnP.Core uses the same HTTP client. So a request is the library's
/// only if it asks what the library does (<see cref="IsForAsync"/>). The <see cref="GivingUpHandler"/> is the outermost, and finds out once for all of them.
/// </para>
/// <para>
/// It is sent, and its answer read, in the invariant culture. PnP.Core 1.18 and 1.19 write SharePoint's error numbers, which are negative, and find the address of the Site in that of a
/// request, by the culture of the thread. In Swedish and Arabic a number then begins with something else than <c>-</c>, and in Thai a batch goes to a wrong address. Nothing else mends the
/// address, so a sign-in, an HTTP handler and a logger of the application's see that culture too. What the application starts there goes on in it, since .NET has no culture that can
/// be ended. The language of texts, <see cref="CultureInfo.CurrentUICulture"/>, stays.
/// </para>
/// </remarks>
internal sealed class OwnRequestScope : FlowMark<OwnRequestScope>, IDisposable
{
    /// <summary>
    /// How long PnP.Core has after an answer to do something with it, before it is taken to have somebody sign in for another request. It takes milliseconds, and nobody who cares waits.
    /// </summary>
    private static readonly TimeSpan ToReadAnAnswer = TimeSpan.FromSeconds(1);

    /// <summary>The contexts over which PnP.Core was left with something. It may go on with that at any time, so nobody else may use them.</summary>
    private static readonly ConditionalWeakTable<PnPContext, object> LeftBehind = new();

    private readonly object _sync = new();
    private readonly TaskCompletionSource _givenUp = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private readonly IsOwnRequest _isOwn;
    private Task? _unwanted;
    private int _underWay;
    private bool _hasSent;
    private bool _isSave;

    private OwnRequestScope(IsOwnRequest isOwn, CancellationToken caller) => (_isOwn, Caller) = (isOwn, caller);

    /// <summary>The token of the only one who wants the answers. What has not been sent when it is cancelled is not sent any more.</summary>
    public CancellationToken Caller { get; }

    /// <summary>
    /// Marks the rest of the calling async flow as sending requests of the library's own. Only an async method may call it: .NET gives whoever called that their own culture back, also when
    /// it fails.
    /// </summary>
    /// <param name="isOwn">Tells which requests they are, one of <see cref="OwnRequests"/>.</param>
    /// <param name="caller">
    /// The caller's token, or none if the answers are wanted also without the caller, since List Contexts share some.
    /// </param>
    public static OwnRequestScope Begin(IsOwnRequest isOwn, CancellationToken caller)
    {
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        var own = new OwnRequestScope(isOwn, caller);
        own.Mark();
        return own;
    }

    /// <summary>Whether a request in this flow is the library's, and not one of the application's.</summary>
    public Task<bool> IsForAsync(HttpRequestMessage request, CancellationToken cancellationToken) => _isOwn(request, cancellationToken);

    /// <summary>
    /// Has PnP.Core send something, but gives it up when nobody wants it any more while no request of it is on its way. PnP.Core has somebody sign in before it sends a request, and that may
    /// never end: no time limit holds for it, and nobody can tell whether a user has closed the window that they were to do it in. A request that is on its way is left to end by itself, and one
    /// that PnP.Core comes with after it was given up is turned back.
    /// </summary>
    /// <param name="context">What it is sent over, which nobody else may use once it was given up; <c>null</c> if it opens one.</param>
    /// <param name="ask">Has PnP.Core send it.</param>
    /// <param name="nobodyWaits">Cancelled when nobody wants it any more.</param>
    /// <exception cref="OperationCanceledException">It was given up, and nothing of it is sent any more.</exception>
    public async Task<T> AskAsync<T>(PnPContext? context, Func<Task<T>> ask, CancellationToken nobodyWaits)
    {
        nobodyWaits.ThrowIfCancellationRequested();
        var asked = ask();
        using var goes = nobodyWaits.Register(() =>
        {
            _unwanted = asked;
            _ = GiveUpAsync();
        });
        if (await Task.WhenAny(asked, _givenUp.Task).ConfigureAwait(false) == asked)
        {
            return await asked.ConfigureAwait(false);
        }

        _ = asked.Observed();
        if (context is not null)
        {
            LeftBehind.AddOrUpdate(context, this);
        }

        throw new OperationCanceledException(nobodyWaits);
    }

    /// <summary>As <see cref="AskAsync"/>, for a save, which is not given up any more once a try of it has left: nobody else would tell what came of its changes.</summary>
    public Task<T> SaveAsync<T>(PnPContext context, Func<Task<T>> save, CancellationToken cancellationToken)
    {
        _isSave = true;
        return AskAsync(context, save, cancellationToken);
    }

    /// <summary>Whether PnP.Core was left with something over this context.</summary>
    public static bool HasLeftBehind(PnPContext context) => LeftBehind.TryGetValue(context, out _);

    /// <summary>Gives up what nobody wants any more, if it goes on without a request on its way.</summary>
    private async Task GiveUpAsync()
    {
        if (_hasSent)
        {
            await Task.Delay(ToReadAnAnswer).ConfigureAwait(false);
        }

        lock (_sync)
        {
            if (_unwanted is { IsCompleted: false } && _underWay == 0 && !(_isSave && _hasSent))
            {
                _givenUp.TrySetResult();
            }
        }
    }

    /// <summary>A request of the library's own has got through to the HTTP client, so whoever sends it has signed in.</summary>
    /// <exception cref="OperationCanceledException">It was given up before that, so it is not sent.</exception>
    public void Sends()
    {
        lock (_sync)
        {
            if (_givenUp.Task.IsCompleted)
            {
                throw new OperationCanceledException("Nobody waits for the answer to this request any more.");
            }

            (_underWay, _hasSent) = (_underWay + 1, true);
        }
    }

    /// <summary>What <see cref="Sends"/> told of has ended.</summary>
    public void HasSent()
    {
        lock (_sync)
        {
            _underWay--;
        }

        if (_unwanted is not null)
        {
            _ = GiveUpAsync();
        }
    }

    /// <summary>Ends it, unless PnP.Core was left with something: that may come at any time, and is then turned back.</summary>
    public void Dispose()
    {
        if (!_givenUp.Task.IsCompleted)
        {
            End();
        }
    }
}

/// <summary>Whether a request is one that the library has PnP.Core send.</summary>
internal delegate Task<bool> IsOwnRequest(HttpRequestMessage request, CancellationToken cancellationToken);

/// <summary>
/// The requests that the library has PnP.Core send, each told by what it asks for. The object says nothing of that, since PnP.Core makes it. If the application asks for the very same, it is
/// taken for the library's.
/// </summary>
internal static class OwnRequests
{
    /// <summary>Those that PnP.Core opens a Site with: its Web, and its Site Collection.</summary>
    public static IsOwnRequest ToOpen(Uri site)
    {
        var api = $"{site.GetLeftPart(UriPartial.Path).TrimEnd('/')}/_api/";
        return (request, _) => Task.FromResult(IsRead(request) && (Is(request, $"{api}Web") || Is(request, $"{api}Site")));

        static bool Is(HttpRequestMessage request, string address) => request.RequestUri!.GetLeftPart(UriPartial.Path).Equals(address, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The one that loads a List by its id.</summary>
    public static IsOwnRequest ToLoad(Guid list) =>
        (request, _) => Task.FromResult(IsRead(request) &&
            request.RequestUri!.AbsolutePath.EndsWith("/_api/web/lists", StringComparison.OrdinalIgnoreCase) &&
            request.RequestUri.Query.Contains($"{list}", StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// A CAML query. PnP.Core puts the view into the XML of the request, where it is escaped. The answer to one that is not known for the library's would be read wrongly
    /// (<see cref="QueryAnswerHandler"/>), so this goes by nothing that another version of PnP.Core might write in another way.
    /// </summary>
    public static IsOwnRequest ToQuery(CamlQueryRequest query) =>
        async (request, cancellationToken) =>
            request.Method == HttpMethod.Post &&
            request.RequestUri!.AbsolutePath.EndsWith("/ProcessQuery", StringComparison.OrdinalIgnoreCase) &&
            await RequestsInBatch.BodyOfAsync(request, cancellationToken).ConfigureAwait(false) is var body &&
            body.Contains($"{query.ListId}", StringComparison.OrdinalIgnoreCase) &&
            WebUtility.HtmlDecode(body).Contains(query.ViewXml, StringComparison.Ordinal);

    /// <summary>A batch of the library's own requests. PnP.Core sends one that reads by itself, if it is alone in its batch.</summary>
    public static IsOwnRequest ToSend(IReadOnlyList<RestRequest> requests) =>
        async (request, cancellationToken) =>
            (IsRead(request) && requests.Any(own => own.Method == HttpMethod.Get && request.RequestUri!.AbsoluteUri.Contains($"/{own.Url}", StringComparison.OrdinalIgnoreCase))) ||
            await RequestsInBatch.IsOfAsync(request, requests, cancellationToken).ConfigureAwait(false);

    private static bool IsRead(HttpRequestMessage request) => request.Method == HttpMethod.Get && request.RequestUri is not null;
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
