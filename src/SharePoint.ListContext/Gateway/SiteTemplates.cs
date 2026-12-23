namespace SharePoint.Lists.Gateway;

/// <summary>
/// One template per Site, opened once and then copied for every user of that Site, so only the first user pays for
/// opening it. The template itself is never handed out: callers get copies.
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item>Concurrent first use of a Site shares one open, as a <see cref="SharedTask{T}"/>: a cancelled caller only stops
/// waiting, and an open that failed is not kept, so the next copy opens again.</item>
/// <item>A template is kept for <c>lifetime</c> from when it was opened, then the next copy opens a new one. Copies
/// already made are unaffected.</item>
/// <item>Copies of one template are made one at a time, so copying needs only to be safe from one thread.</item>
/// </list>
/// </remarks>
/// <typeparam name="T">The template.</typeparam>
internal sealed class SiteTemplates<T>(TimeSpan lifetime, TimeProvider clock)
    where T : class
{
    private readonly object _sync = new();
    private readonly Dictionary<Uri, Entry> _templates = [];

    /// <summary>Copies the Site's template, opening it first if the Site has none or its lifetime has ended.</summary>
    public async Task<TCopy> CopyAsync<TCopy>(
        Uri site,
        Func<Task<T>> open,
        Func<T, Task<TCopy>> copy,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        Entry? entry;
        lock (_sync)
        {
            var now = clock.GetUtcNow();
            if (!_templates.TryGetValue(site, out entry) || entry.ExpiresAt <= now)
            {
                entry = new Entry(new SharedTask<T>(_ => open(), failed => Forget(site, failed)), now + lifetime);
                _templates[site] = entry;
            }
        }

        var template = await entry.Template.WaitAsync(cancellationToken).ConfigureAwait(false);
        await entry.Gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            return await copy(template).ConfigureAwait(false);
        }
        finally
        {
            entry.Gate.Release();
        }
    }

    private void Forget(Uri site, SharedTask<T> failed)
    {
        lock (_sync)
        {
            if (_templates.TryGetValue(site, out var current) && current.Template == failed)
            {
                _templates.Remove(site);
            }
        }
    }

    /// <remarks>
    /// The gate is never disposed: a <see cref="SemaphoreSlim"/> holds nothing to release unless its wait handle is used.
    /// </remarks>
    private sealed record Entry(SharedTask<T> Template, DateTimeOffset ExpiresAt)
    {
        public SemaphoreSlim Gate { get; } = new(1, 1);
    }
}
