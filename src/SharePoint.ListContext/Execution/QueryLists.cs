using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// The Lists that a query reads, by the ids that it asks for them by. Those are kept for the process, and a List that is deleted and made again has another.
/// </summary>
internal sealed class QueryLists
{
    private readonly ListMetadataSource _metadata;
    private readonly IReadOnlyList<EntityModel> _entities;

    private readonly Dictionary<EntityModel, Guid> _ids = [];

    public QueryLists(LogicalQuery query, ListMetadataSource metadata)
    {
        _metadata = metadata;
        _entities = query.Entities.ToList();
        Note();
    }

    /// <summary>Notes the ids that are known by now, of the Lists that none was known of. The query looks for those itself, before it returns anything.</summary>
    public void Note()
    {
        foreach (var entity in _entities)
        {
            if (!_ids.ContainsKey(entity) && _metadata.KnownIdOf(entity) is { } id)
            {
                _ids.Add(entity, id);
            }
        }
    }

    /// <summary>Whether one of the ids is no longer taken for right: SharePoint has given no List for it, or another List has been found since.</summary>
    public bool IsAnyInDoubt => _ids.Any(known => _metadata.KnownIdOf(known.Key) != known.Value);

    /// <summary>Looks for all of the Lists again, and tells what has become of them; <c>null</c> if that fails, so that nobody knows.</summary>
    public async Task<Found?> LookAgainAsync(CancellationToken cancellationToken)
    {
        // Of many queries that fail one after another, the first to look finds them for the others.
        if (_entities.FirstOrDefault(entity => _metadata.KnownIdOf(entity) is { } now && IsAnother(entity, now)) is { } replaced)
        {
            return new Found(replaced, new HashSet<EntityModel>());
        }

        Note();
        try
        {
            var found = await _metadata.LookAgainAsync(_entities, cancellationToken).ConfigureAwait(false);
            return new Found(
                _entities.FirstOrDefault(entity => found.TryGetValue(entity, out var now) && IsAnother(entity, now)),
                _entities.Where(entity => !found.ContainsKey(entity)).ToHashSet());
        }
        catch when (!cancellationToken.IsCancellationRequested)
        {
            return null; // Whatever the reason, the query has failed for another one before, which says more.
        }
    }

    private bool IsAnother(EntityModel entity, Guid now) => _ids.TryGetValue(entity, out var id) && now != id;

    /// <summary>What has become of the Lists.</summary>
    /// <param name="MadeAgain">The Entity of one that has another id now; <c>null</c> if none has.</param>
    /// <param name="Missing">The Entities of those that their Sites do not have, or that whoever is signed in may not see.</param>
    public sealed record Found(EntityModel? MadeAgain, IReadOnlySet<EntityModel> Missing);
}
