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
internal sealed class PnPCoreSite(PnPContext context) : IDisposable
{
    /// <summary>
    /// What every List is loaded with: its id, its content types, and the field properties PnP.Core needs to read CAML results,
    /// which are also the List's schema. With the fields loaded up front, reading the first page costs no extra Fields request.
    /// </summary>
    public static readonly Expression<Func<IList, object>>[] ListProperties =
    [
        l => l.Id,
        l => l.ContentTypes.QueryProperties(c => c.StringId, c => c.Name),
        l => l.Fields.QueryProperties(
            f => f.InternalName, f => f.FieldTypeKind, f => f.TypeAsString, f => f.Title,
            f => f.Required, f => f.ReadOnlyField, f => f.Hidden, f => f.DefaultValue, f => f.Choices, f => f.FillInChoice,
            f => f.DisplayFormat, f => f.IsDependentLookup, f => f.OutputType),
    ];

    private readonly ConcurrentDictionary<Guid, IList> _lists = new();
    private readonly Batch _nothing = context.NewBatch();

    public PnPContext Context { get; } = context;

    /// <summary>
    /// Keeps a list loaded with <see cref="ListProperties"/> through the context, if its fields and content types came back: a list without
    /// them would yield an empty schema, which the metadata cache would keep. One without them is loaded again by id when first used.
    /// It takes the place of the one that was loaded before it, whose columns may have changed since.
    /// </summary>
    public void Loaded(IList list)
    {
        if (list.IsPropertyAvailable(l => l.Fields) && list.Fields.Requested &&
            list.IsPropertyAvailable(l => l.ContentTypes) && list.ContentTypes.Requested)
        {
            _lists[list.Id] = list;
        }
    }

    /// <summary>Whether the list is loaded. The context then returns it as it was at the time, also if it is asked for again.</summary>
    public bool Has(Guid id) => _lists.ContainsKey(id);

    /// <summary>The list, which is loaded first if it is not yet; <c>null</c> if the Site gives none with this id.</summary>
    /// <exception cref="SharePointAnswerMissingException">The answer does not tell whether it does.</exception>
    public async Task<IList?> FindListAsync(Guid id, CancellationToken cancellationToken)
    {
        if (_lists.TryGetValue(id, out var loaded))
        {
            return loaded;
        }

        cancellationToken.ThrowIfCancellationRequested();
        return await LoadAsync(id).ConfigureAwait(false) is { } list ? _lists.GetOrAdd(id, list) : null;
    }

    /// <summary>Loads a list; <c>null</c> if the Site has none with this id.</summary>
    private async Task<IList?> LoadAsync(Guid id)
    {
        using var answer = ListAnswerScope.Begin();
        try
        {
            var list = await Context.Web.Lists.GetByIdAsync(id, ListProperties).ConfigureAwait(false);
            return list is null && answer.LacksResult ? throw new SharePointAnswerMissingException() : list;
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
}
