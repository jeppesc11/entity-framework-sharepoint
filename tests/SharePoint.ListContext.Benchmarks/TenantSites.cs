using PnP.Core.Admin.Model.SharePoint;
using PnP.Core.Services;

namespace SharePoint.Lists.Benchmarks;

/// <summary>The Sites of the tenant, through PnP.Core.Admin.</summary>
/// <param name="pnp">Signs in as an app that may create and delete Sites.</param>
/// <param name="anchor">A Site that exists. Its administrator comes to own those that are created, since they need an owner and an app is none.</param>
internal sealed class TenantSites(IPnPContextFactory pnp, Uri anchor) : ISites
{
    public async Task<IReadOnlyList<Uri>> AllAsync()
    {
        using var context = await pnp.CreateAsync(anchor);
        return (await context.GetSiteCollectionManager().GetSiteCollectionsAsync(ignoreUserIsSharePointAdmin: true)).Select(site => site.Url).ToList();
    }

    public async Task CreateAsync(Uri site)
    {
        using var context = await pnp.CreateAsync(anchor);
        var manager = context.GetSiteCollectionManager();
        var owner = (await manager.GetSiteCollectionAdminsAsync(anchor))
            .First(admin => admin.LoginName.Contains("membership", StringComparison.OrdinalIgnoreCase)).LoginName;
        using var created = await manager.CreateSiteCollectionAsync(
            new CommunicationSiteOptions(site, $"ListContext benchmark {site.Segments[^1]}") { Owner = owner, Language = Language.English });
    }

    public async Task DeleteAsync(Uri site)
    {
        using var context = await pnp.CreateAsync(anchor);
        var manager = context.GetSiteCollectionManager();

        // The tenant's list of Sites lags: it still has a Site for a while after it is deleted, and deleting that again fails with 404.
        if (await manager.SiteExistsAsync(site))
        {
            await manager.DeleteSiteCollectionAsync(site);
        }
    }
}
