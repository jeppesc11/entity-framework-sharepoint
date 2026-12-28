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
    public async Task<ListMetadata> GetAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        var list = await _cache.ResolveAsync(gateway, model, entity, site, cancellationToken).ConfigureAwait(false);
        var schema = await SchemaOfAsync(entity, site, _cache.GetSchemaAsync(gateway, site, list, lifetime, clock.GetUtcNow(), cancellationToken)).ConfigureAwait(false);
        if (!entity.IsCompleteIn(schema))
        {
            schema = await ReloadSchemaAsync(entity, cancellationToken).ConfigureAwait(false);
        }

        return new ListMetadata(site, list, schema);
    }

    /// <summary>
    /// Returns the schema of an Entity's List as it is on its Site now, read from SharePoint: what the cached one says may have
    /// changed since.
    /// </summary>
    public async Task<ListSchema> ReloadSchemaAsync(EntityModel entity, CancellationToken cancellationToken)
    {
        var site = siteFor(entity.SiteRole);
        var now = clock.GetUtcNow();
        var list = await _cache.ResolveAsync(gateway, model, entity, site, cancellationToken).ConfigureAwait(false);
        return await SchemaOfAsync(entity, site, _cache.ReloadSchemaAsync(gateway, site, list, lifetime, now, cancellationToken)).ConfigureAwait(false);
    }

    /// <summary>Waits for a schema. The List may be gone since its id was found, or have been found by somebody else, who may see it.</summary>
    private static async Task<ListSchema> SchemaOfAsync(EntityModel entity, Uri site, Task<ListSchema> schema)
    {
        try
        {
            return await schema.ConfigureAwait(false);
        }
        catch (SharePointListNotFoundException missing)
        {
            throw new InvalidOperationException(entity.NoList(site), missing);
        }
    }
}
