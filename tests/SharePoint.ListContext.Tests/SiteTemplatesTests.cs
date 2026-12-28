using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// The process-wide template per Site that the PnP.Core gateway copies a new List Context's PnPContext from, so only
/// the first List Context on a Site pays the requests that open one.
/// </summary>
public sealed class SiteTemplatesTests
{
    private static readonly Uri Site = new("https://contoso.sharepoint.com/sites/hub");
    private static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(2);
    private static readonly TimeSpan LongestWait = TimeSpan.FromSeconds(100);
    private static readonly IAuthenticationProvider App = new SignedInAs("app");

    [Fact]
    public async Task Concurrent_first_copies_of_a_Site_open_its_template_once()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opens = 0;
        var opened = new TaskCompletionSource<Template>();

        var copies = Enumerable.Range(0, 8)
            .Select(_ => templates.CopyAsync(Site, App, _ => { Interlocked.Increment(ref opens); return opened.Task; }, Copy, CancellationToken.None))
            .ToList();
        opened.SetResult(new Template());
        var results = await Task.WhenAll(copies);

        Assert.Equal(1, opens);
        Assert.Equal(8, results.Distinct(ReferenceEqualityComparer.Instance).Count());
        Assert.Single(results.Select(r => r.From).Distinct());
    }

    [Fact]
    public async Task Each_Site_has_a_template_of_its_own()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opens = new List<Uri>();

        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);
        var other = new Uri("https://contoso.sharepoint.com/sites/other");
        await templates.CopyAsync(other, App, _ => Open(opens, other), Copy, CancellationToken.None);
        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Equal([Site, other], opens);
    }

    /// <summary>A copy goes on signing in with the provider that its template was opened with.</summary>
    [Fact]
    public async Task A_template_is_copied_only_for_the_provider_that_opened_it()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opens = new List<Uri>();

        var first = await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);
        var ofAnother = await templates.CopyAsync(Site, new SignedInAs("app"), _ => Open(opens, Site), Copy, CancellationToken.None);
        var second = await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Equal(2, opens.Count);
        Assert.NotSame(first.From, ofAnother.From);
        Assert.Same(first.From, second.From);
    }

    [Fact]
    public async Task A_template_is_reused_until_its_lifetime_ends_then_opened_again()
    {
        var clock = new Clock();
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, clock);
        var opens = new List<Uri>();

        var first = await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);
        clock.Advance(Lifetime - TimeSpan.FromSeconds(1));
        var second = await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);
        clock.Advance(TimeSpan.FromSeconds(1));
        var third = await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Equal(2, opens.Count);
        Assert.Same(first.From, second.From);
        Assert.NotSame(first.From, third.From);
    }

    [Fact]
    public async Task A_failed_open_is_not_kept_so_the_next_copy_opens_again()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());

        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            templates.CopyAsync(Site, App, _ => Task.FromException<Template>(new InvalidOperationException()), Copy, CancellationToken.None));
        var opens = new List<Uri>();
        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Single(opens);
    }

    /// <summary>Whoever asks first opens it for all who wait, and may be a user whom the Site refuses.</summary>
    [Fact]
    public async Task A_copy_does_not_fail_because_the_one_it_waits_for_could_not_open_the_template()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opened = new TaskCompletionSource<Template>();
        var opens = new List<Uri>();
        var refused = templates.CopyAsync(Site, App, _ => opened.Task, Copy, CancellationToken.None);
        var waiting = templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        opened.SetException(new HttpRequestException("Access denied."));

        await Assert.ThrowsAsync<HttpRequestException>(() => refused);
        await waiting;
        Assert.Single(opens);
    }

    [Fact]
    public async Task A_cancelled_caller_stops_waiting_but_the_template_still_opens_for_the_next()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opened = new TaskCompletionSource<Template>();
        var opens = 0;
        Task<Template> OpenOnce(CancellationToken nobodyWaits) { Interlocked.Increment(ref opens); return opened.Task; }
        using var cancellation = new CancellationTokenSource();

        var cancelled = templates.CopyAsync(Site, App, OpenOnce, Copy, cancellation.Token);
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelled);
        opened.SetResult(new Template());
        await templates.CopyAsync(Site, App, OpenOnce, Copy, CancellationToken.None);

        Assert.Equal(1, opens);
    }

    [Fact]
    public async Task A_template_that_was_forgotten_is_opened_again_for_whoever_comes_next()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opens = new List<Uri>();
        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        templates.Forget(Site);
        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Equal([Site, Site], opens);
    }

    [Fact]
    public async Task A_caller_cancelled_before_it_starts_opens_nothing_and_leaves_the_next_to_open_its_own()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opens = new List<Uri>();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            templates.CopyAsync(Site, App, _ => throw new InvalidOperationException("Opened."), Copy, new CancellationToken(canceled: true)));
        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Single(opens);
    }

    [Fact]
    public async Task An_open_that_fails_after_its_only_caller_gave_up_is_not_kept_for_the_next()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opened = new TaskCompletionSource<Template>();
        using var cancellation = new CancellationTokenSource();
        var cancelled = templates.CopyAsync(Site, App, _ => opened.Task, Copy, cancellation.Token);
        cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => cancelled);

        // Away from the test's synchronization context, where all that waits for the open has run once this returns.
        await Task.Run(() => opened.SetException(new InvalidOperationException()));
        var opens = new List<Uri>();
        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Single(opens);
    }

    [Fact]
    public async Task Copies_of_one_template_never_run_at_the_same_time()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var running = 0;
        var overlapped = false;

        async Task<Copied> SlowCopy(Template template)
        {
            if (Interlocked.Increment(ref running) > 1)
            {
                overlapped = true;
            }

            await Task.Delay(5);
            Interlocked.Decrement(ref running);
            return new Copied(template);
        }

        await Task.WhenAll(Enumerable.Range(0, 8)
            .Select(_ => Task.Run(() => templates.CopyAsync(Site, App, _ => Task.FromResult(new Template()), SlowCopy, CancellationToken.None))));

        Assert.False(overlapped);
    }

    [Fact]
    public async Task A_failed_copy_keeps_the_template_and_lets_the_next_copy_through()
    {
        var templates = new SiteTemplates<Template>(Lifetime, LongestWait, new Clock());
        var opens = new List<Uri>();

        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            templates.CopyAsync<Copied>(Site, App, _ => Open(opens, Site), _ => throw new InvalidOperationException(), CancellationToken.None));
        await templates.CopyAsync(Site, App, _ => Open(opens, Site), Copy, CancellationToken.None);

        Assert.Single(opens);
    }

    private sealed class Template;

    private sealed record Copied(Template From);

    private static Task<Copied> Copy(Template template) => Task.FromResult(new Copied(template));

    private static Task<Template> Open(List<Uri> opens, Uri site)
    {
        opens.Add(site);
        return Task.FromResult(new Template());
    }

    private sealed class Clock : TimeProvider
    {
        private DateTimeOffset _now = new(2026, 1, 1, 0, 0, 0, TimeSpan.Zero);

        public override DateTimeOffset GetUtcNow() => _now;

        public void Advance(TimeSpan by) => _now += by;
    }
}
