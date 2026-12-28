using System.Runtime.CompilerServices;
using PnP.Core.Services;

namespace SharePoint.Lists.Gateway;

/// <summary>
/// One template per Site and authentication provider, opened once and then copied for everybody who needs that Site, so only the
/// first pays for opening it. The template itself is never handed out: callers get copies.
/// </summary>
/// <remarks>
/// <list type="bullet">
/// <item>Concurrent first use of a Site shares one open, as a <see cref="SharedTask{T}"/>: a cancelled caller only stops
/// waiting, and an open that failed is not kept, so the next copy opens again. So does one that waited for another's, or that has waited <c>longestWait</c> for it.</item>
/// <item>A template is kept for <c>lifetime</c> from when it was opened, then the next copy opens a new one. Copies
/// already made are unaffected.</item>
/// <item>One that is too old is dropped when another is kept, whichever provider opened it, since an application may go through
/// thousands of Sites. That takes no timer. There is no limit on how many are kept: each that is not too old saves requests.</item>
/// <item>One is copied only for a caller with the very same authentication provider, since the copy goes on signing in with it.</item>
/// <item>Copies of one template are made one at a time, so copying needs only to be safe from one thread.</item>
/// </list>
/// </remarks>
/// <typeparam name="T">The template.</typeparam>
internal sealed class SiteTemplates<T>(TimeSpan lifetime, TimeSpan longestWait, TimeProvider clock)
    where T : class
{
    private readonly object _sync = new();

    /// <summary>
    /// Those that each provider has opened, for as long as the application holds on to it: a template holds on to its provider, as a connection does
    /// (<see cref="IdleConnections{T}"/>).
    /// </summary>
    private readonly ConditionalWeakTable<IAuthenticationProvider, Dictionary<Uri, Entry>> _keptBy = new();

    /// <summary>Copies the provider's template of the Site, opening it first if there is none or its lifetime has ended.</summary>
    /// <param name="site">The Site.</param>
    /// <param name="provider">Who signs in.</param>
    /// <param name="open">Opens a template. Its token is cancelled once nobody waits for it any more.</param>
    /// <param name="copy">Copies one.</param>
    /// <param name="cancellationToken">Ends the waiting.</param>
    public async Task<TCopy> CopyAsync<TCopy>(
        Uri site,
        IAuthenticationProvider provider,
        Func<CancellationToken, Task<T>> open,
        Func<T, Task<TCopy>> copy,
        CancellationToken cancellationToken)
    {
        var (template, gate) = await SharedTask.WaitAsync(
            () => FindOrKeep(site, provider, open), () => OpenAloneAsync(site, provider, open, cancellationToken), longestWait, cancellationToken).ConfigureAwait(false);
        await gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            return await copy(template).ConfigureAwait(false);
        }
        finally
        {
            gate.Release();
        }
    }

    /// <summary>Has every provider open a new template of the Site for the next copy.</summary>
    public void Forget(Uri site)
    {
        lock (_sync)
        {
            foreach (var (_, templates) in _keptBy)
            {
                templates.Remove(site);
            }
        }
    }

    private (SharedTask<Gated> Work, bool IsOwn) FindOrKeep(Uri site, IAuthenticationProvider provider, Func<CancellationToken, Task<T>> open)
    {
        lock (_sync)
        {
            var now = clock.GetUtcNow();
            var templates = _keptBy.GetOrCreateValue(provider);
            if (templates.TryGetValue(site, out var kept) && now < kept.ExpiresAt)
            {
                return (kept.Open, IsOwn: false);
            }

            DropOld(now);
            var opening = new SharedTask<Gated>(work => OpenAsync(open, work.NobodyWaits), failed => Forget(templates, site, failed));
            templates[site] = new Entry(opening, now + lifetime);
            return (opening, IsOwn: true);
        }
    }

    /// <summary>
    /// Opens a template for one caller, unless one is open. It is kept, in place of one that another is still opening: the Site may refuse that one.
    /// </summary>
    private async Task<Gated> OpenAloneAsync(Uri site, IAuthenticationProvider provider, Func<CancellationToken, Task<T>> open, CancellationToken cancellationToken)
    {
        if (FindOpen(site, provider) is { } template)
        {
            return template;
        }

        var expiresAt = clock.GetUtcNow() + lifetime;
        var opened = await OpenAsync(open, cancellationToken).ConfigureAwait(false);
        lock (_sync)
        {
            if (FindOpen(site, provider) is null)
            {
                DropOld(clock.GetUtcNow());
                _keptBy.GetOrCreateValue(provider)[site] = new Entry(new SharedTask<Gated>(opened), expiresAt);
            }
        }

        return opened;
    }

    /// <summary>The template that is kept, if it is open and not too old.</summary>
    private Gated? FindOpen(Uri site, IAuthenticationProvider provider)
    {
        lock (_sync)
        {
            return _keptBy.TryGetValue(provider, out var templates) && templates.TryGetValue(site, out var kept) && clock.GetUtcNow() < kept.ExpiresAt &&
                   kept.Open.TryGetResult(out var open)
                ? open
                : null;
        }
    }

    private static async Task<Gated> OpenAsync(Func<CancellationToken, Task<T>> open, CancellationToken nobodyWaits) =>
        new(await open(nobodyWaits).ConfigureAwait(false), new SemaphoreSlim(1, 1));

    private void DropOld(DateTimeOffset now)
    {
        foreach (var (_, templates) in _keptBy)
        {
            foreach (var (old, _) in templates.Where(kept => kept.Value.ExpiresAt <= now).ToList())
            {
                templates.Remove(old);
            }
        }
    }

    private void Forget(Dictionary<Uri, Entry> templates, Uri site, SharedTask<Gated> failed)
    {
        lock (_sync)
        {
            if (templates.TryGetValue(site, out var current) && current.Open == failed)
            {
                templates.Remove(site);
            }
        }
    }

    private sealed record Entry(SharedTask<Gated> Open, DateTimeOffset ExpiresAt);

    /// <summary>A template, and what lets one copy of it be made at a time.</summary>
    /// <remarks>
    /// The gate is never disposed: a <see cref="SemaphoreSlim"/> holds nothing to release unless its wait handle is used.
    /// </remarks>
    private sealed record Gated(T Template, SemaphoreSlim Gate);
}
