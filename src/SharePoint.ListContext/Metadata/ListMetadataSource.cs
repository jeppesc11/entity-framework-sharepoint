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
    /// Returns the id of an Entity's List on its Site, and the List's schema in its Site Role. The schema may come from another
    /// Site that lacks a column the Entity maps, or from before it was added, so one without it is read again from the
    /// Entity's own Site before that Site is said to lack it.
    /// </summary>
    public async Task<ListMetadata> GetAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        var list = await _cache.ResolveAsync(gateway, model, entity, site, cancellationToken).ConfigureAwait(false);
        var schema = await _cache.GetSchemaAsync(gateway, model, entity, site, list, lifetime, clock.GetUtcNow(), cancellationToken)
            .ConfigureAwait(false);
        if (!entity.IsCompleteIn(schema))
        {
            schema = await ReloadSchemaAsync(entity, cancellationToken).ConfigureAwait(false);
        }

        return new ListMetadata(site, list, schema);
    }

    /// <summary>
    /// Returns the schema of an Entity's List as it is on its Site now, read from SharePoint: what the cached one says may have
    /// changed since, or differ on this Site.
    /// </summary>
    public async Task<ListSchema> ReloadSchemaAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        var now = clock.GetUtcNow();
        var list = await _cache.ResolveAsync(gateway, model, entity, site, cancellationToken).ConfigureAwait(false);
        return await _cache.ReloadSchemaAsync(gateway, model, entity, site, list, now, cancellationToken).ConfigureAwait(false);
    }
}
