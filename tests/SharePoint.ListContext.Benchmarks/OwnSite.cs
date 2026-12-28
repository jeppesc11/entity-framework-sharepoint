namespace SharePoint.Lists.Benchmarks;

/// <summary>The Sites of a tenant, for <see cref="OwnSite"/>.</summary>
internal interface ISites
{
    Task<IReadOnlyList<Uri>> AllAsync();

    Task CreateAsync(Uri site);

    /// <summary>Deletes it, recycle bin included. If there is none, it does nothing.</summary>
    Task DeleteAsync(Uri site);
}

/// <summary>
/// A Site that is there only while the benchmark uses it, so that everything the benchmark writes goes where nobody else has anything. If a run ended before it could delete
/// its Site, as when the process was stopped, the next one does.
/// </summary>
internal static class OwnSite
{
    /// <summary>What the URL of each begins with after <c>/sites/</c>, which nothing else on the tenant may.</summary>
    public const string Prefix = "listcontext-bm-";

    /// <param name="sites">The Sites of the tenant.</param>
    /// <param name="anchor">A Site of the tenant.</param>
    /// <param name="work">What to do on the new Site. If it fails, the Site is deleted all the same.</param>
    public static async Task UseAsync(ISites sites, Uri anchor, Func<Uri, Task> work)
    {
        foreach (var leftover in (await sites.AllAsync()).Where(site => IsOurs(anchor, site)))
        {
            await sites.DeleteAsync(leftover);
        }

        var own = new Uri(anchor, $"/sites/{Prefix}{Guid.NewGuid().ToString("N")[..8]}");
        try
        {
            await sites.CreateAsync(own);
            await work(own);
        }
        catch (Exception failure) // Whatever it is, the Site has to go. It may be there also if creating it failed.
        {
            try
            {
                await sites.DeleteAsync(own);
            }
            catch (Exception another)
            {
                throw new AggregateException($"The benchmark failed, and then {own} could not be deleted. The next run deletes it.", failure, another);
            }

            throw;
        }

        await sites.DeleteAsync(own);
    }

    private static bool IsOurs(Uri anchor, Uri site) =>
        site.Host.Equals(anchor.Host, StringComparison.OrdinalIgnoreCase) &&
        site.AbsolutePath.StartsWith($"/sites/{Prefix}", StringComparison.OrdinalIgnoreCase);
}
