using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Metadata;

/// <summary>
/// The List schemas and list ids as one List Context reads them: from the process-wide <see cref="ListMetadataCache"/>,
/// through its own gateway, each List on the Site bound to its Site Role (ADR 0004), a schema read again once it is older than
/// <paramref name="lifetime"/>.
/// </summary>
/// <param name="gateway">The List Context's gateway.</param>
/// <param name="model">The List Context's model.</param>
/// <param name="siteFor">The Site the List Context binds a Site Role to.</param>
/// <param name="lifetime">How long a cached schema serves this List Context.</param>
/// <param name="clock">Tells how old a schema is.</param>
internal sealed class ListMetadataSource(
    ISharePointGateway gateway, ListModel model, Func<string, Uri> siteFor, TimeSpan lifetime, TimeProvider clock)
{
    private readonly ListMetadataCache _cache = ListMetadataCache.For(gateway);

    /// <summary>
    /// Returns the id of an Entity's List on its Site, and the List's schema there. The schema may be from before a column that the
    /// Entity maps was added, so one without it is read again before the Site is said to lack it.
    /// </summary>
    /// <exception cref="InvalidOperationException">The Site does not have the List.</exception>
    public async Task<ListMetadata> GetAsync(EntityModel entity, CancellationToken cancellationToken) =>
        await FindAsync(entity, cancellationToken).ConfigureAwait(false) ?? throw Missing(entity);

    /// <summary>As <see cref="GetAsync"/>, but <c>null</c> if the Site does not have the List: whatever this throws comes from the Site or the way there.</summary>
    public async Task<ListMetadata?> FindAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        if (await _cache.ResolveAsync(gateway, model, entity, site, cancellationToken).ConfigureAwait(false) is not { } list)
        {
            return null;
        }

        var schema = await _cache.GetSchemaAsync(gateway, site, list, lifetime, clock.GetUtcNow(), cancellationToken).ConfigureAwait(false);
        if (schema is not null && !entity.IsCompleteIn(schema))
        {
            schema = await FindSchemaAgainAsync(entity, cancellationToken).ConfigureAwait(false);
        }

        return schema is null ? null : new ListMetadata(site, list, schema);
    }

    /// <summary>
    /// Returns the schema of an Entity's List as it is on its Site now, read from SharePoint: what the cached one says may have
    /// changed since.
    /// </summary>
    /// <exception cref="InvalidOperationException">The Site does not have the List.</exception>
    public async Task<ListSchema> ReloadSchemaAsync(EntityModel entity, CancellationToken cancellationToken) =>
        await FindSchemaAgainAsync(entity, cancellationToken).ConfigureAwait(false) ?? throw Missing(entity);

    /// <summary>As <see cref="ReloadSchemaAsync"/>, but <c>null</c> if the Site does not have the List.</summary>
    public async Task<ListSchema?> FindSchemaAgainAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        var now = clock.GetUtcNow();
        return await _cache.ResolveAsync(gateway, model, entity, site, cancellationToken).ConfigureAwait(false) is { } list
            ? await _cache.ReloadSchemaAsync(gateway, site, list, lifetime, now, cancellationToken).ConfigureAwait(false)
            : null;
    }

    /// <summary>The error for an Entity whose List its Site does not have.</summary>
    public InvalidOperationException Missing(EntityModel entity) =>
        new($"List {entity.List} of Entity '{entity.Name}' (Site Role {entity.SiteRole}) does not exist on Site {siteFor(entity.SiteRole)}.");
}
