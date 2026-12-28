using System.Collections.Concurrent;
using System.Linq.Expressions;
using System.Text.Json;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// A Site that is open: its <see cref="PnPContext"/>, and the PnP.Core lists loaded through it, which belong to it. PnP.Core reads items by the fields of
/// their list, so a List is loaded before the first query on it, which costs a request. One List Context at a time uses it, for one request at a time
/// (<see cref="SiteConnections"/>). Then another may, which finds the lists loaded (<see cref="IdleConnections{T}"/>).
/// </summary>
/// <param name="context">The Site's context.</param>
/// <param name="clock">Tells how long ago a List was loaded.</param>
internal sealed class PnPCoreSite(PnPContext context, TimeProvider clock) : IDisposable
{
    /// <summary>
    /// What every List is loaded with: its id, how many items it has, its content types, and the field properties PnP.Core needs to read CAML results,
    /// which are also the List's schema. With the fields loaded up front, reading the first page costs no extra Fields request.
    /// </summary>
    public static readonly Expression<Func<IList, object>>[] ListProperties =
    [
        l => l.Id,
        l => l.ItemCount,
        l => l.ContentTypes.QueryProperties(c => c.StringId, c => c.Name),
        l => l.Fields.QueryProperties(
            f => f.InternalName, f => f.FieldTypeKind, f => f.TypeAsString, f => f.Title,
            f => f.Required, f => f.ReadOnlyField, f => f.Hidden, f => f.DefaultValue, f => f.Choices, f => f.FillInChoice,
            f => f.DisplayFormat, f => f.IsDependentLookup, f => f.OutputType, f => f.Indexed),
    ];

    private readonly ConcurrentDictionary<Guid, LoadedList> _lists = new();
    private readonly Batch _nothing = context.NewBatch();

    public PnPContext Context { get; } = context;

    /// <summary>Whether PnP.Core was left with something to send while it had somebody sign in. It may go on with that at any time, so nobody else may use the Site over this.</summary>
    public bool IsLeftBehind => OwnRequestScope.HasLeftBehind(Context);

    /// <summary>
    /// SharePoint's id of the Site's time zone. PnP.Core reads a Web's regional settings when it opens a context, and copies them to its clones. They are taken from there before anybody else
    /// has the context: PnP.Core writes what it loads later to the same dictionary, which no two threads may use at a time.
    /// </summary>
    public int TimeZone { get; } = context.Web.RegionalSettings.TimeZone.Id;

    /// <summary>
    /// Keeps a list loaded with <see cref="ListProperties"/> through the context, if its fields and content types came back: a list without
    /// them would yield an empty schema, which the metadata cache would keep. One without them is loaded again by id when first used.
    /// It takes the place of the one that was loaded before it, whose columns may have changed since.
    /// </summary>
    /// <param name="list">The list.</param>
    /// <param name="askedAt">When it was asked for.</param>
    public void Loaded(IList list, DateTimeOffset askedAt)
    {
        if (list.IsPropertyAvailable(l => l.Fields) && list.Fields.Requested &&
            list.IsPropertyAvailable(l => l.ContentTypes) && list.ContentTypes.Requested)
        {
            _lists[list.Id] = LoadedList.Of(list, askedAt);
        }
    }

    /// <summary>When the list was asked for that is loaded, if one is. The context returns it as it was at the time, also if it is asked for again.</summary>
    public DateTimeOffset? LoadedAt(Guid id) => _lists.TryGetValue(id, out var loaded) ? loaded.AskedAt : null;

    /// <summary>
    /// The schema of the list as it was loaded, known since it was asked for; <c>null</c> if it is not. It may be asked for while a request is under way, since nothing of PnP.Core's is read
    /// for it.
    /// </summary>
    public ListSchema? SchemaOf(Guid id) => _lists.TryGetValue(id, out var loaded) ? loaded.Schema : null;

    /// <summary>
    /// Whether the list was loaded so long ago that no other List Context would be handed it any more. One that stays open all day has it still, with the columns it had then.
    /// </summary>
    public bool HasOutdated(Guid id) => LoadedAt(id) is { } at && clock.GetUtcNow() - at >= PnPContextTemplates.Lifetime;

    /// <summary>The list, which is loaded first if it is not yet; <c>null</c> if the Site gives none with this id.</summary>
    /// <exception cref="SharePointAnswerMissingException">The answer does not tell whether it does.</exception>
    public async Task<IList?> FindListAsync(Guid id, CancellationToken cancellationToken)
    {
        if (_lists.TryGetValue(id, out var loaded))
        {
            return loaded.List;
        }

        cancellationToken.ThrowIfCancellationRequested();
        var askedAt = clock.GetUtcNow();
        return await LoadAsync(id, cancellationToken).ConfigureAwait(false) is { } list ? _lists.GetOrAdd(id, LoadedList.Of(list, askedAt)).List : null;
    }

    /// <summary>Loads a list; <c>null</c> if the Site has none with this id.</summary>
    private async Task<IList?> LoadAsync(Guid id, CancellationToken cancellationToken)
    {
        using var own = OwnRequestScope.Begin(OwnRequests.ToLoad(id), cancellationToken);
        using var answer = ListAnswerScope.Begin();
        try
        {
            var list = await own.AskAsync(Context, () => Context.Web.Lists.GetByIdAsync(id, ListProperties), cancellationToken).ConfigureAwait(false);
            return list is null && answer.HasResult is not true ? throw new SharePointAnswerMissingException() : list;
        }
        catch (Exception error)
        {
            // PnP.Core (1.18 and 1.19) keeps a request that has failed, or was given up, in the context's current batch. It would send it again
            // along with the next one, and then find no list for that either.
            Context.CurrentBatch.Requests.Clear();
            if (error is JsonException)
            {
                throw new SharePointAnswerMissingException(error);
            }

            throw;
        }
    }

    /// <summary>
    /// Has PnP.Core let go of the answers it has read. It keeps them until the context sends its next batch: some 5 MB for 5,000 items of four columns
    /// (measured on a tenant), and an idle Site may wait for minutes. A batch with nothing in it sends nothing. It is the same one every time, since PnP.Core
    /// never lets go of that.
    /// </summary>
    public Task LetGoOfAnswersAsync() => Context.ExecuteAsync(_nothing);

    public void Dispose() => Context.Dispose();

    /// <summary>A list, when it was asked for, and its schema, which has every change that was made before that.</summary>
    private sealed record LoadedList(IList List, DateTimeOffset AskedAt, ListSchema Schema)
    {
        /// <summary>One that has just come, which nobody else uses yet.</summary>
        public static LoadedList Of(IList list, DateTimeOffset askedAt) => new(list, askedAt, PnPCoreSharePointGateway.SchemaOf(list) with { KnownSince = askedAt });
    }
}
