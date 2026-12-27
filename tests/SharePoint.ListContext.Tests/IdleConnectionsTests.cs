using Microsoft.Extensions.Time.Testing;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>The connections to Sites that no List Context uses at the moment, which the PnP.Core gateway hands on to the next.</summary>
public sealed class IdleConnectionsTests
{
    private const int Most = 3;

    private static readonly Uri Site = new("https://contoso.sharepoint.com/sites/hub");
    private static readonly Uri Other = new("https://contoso.sharepoint.com/sites/other");
    private static readonly TimeSpan Lifetime = TimeSpan.FromMinutes(2);

    private readonly FakeTimeProvider _clock = new(new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero));
    private readonly IdleConnections<Connection> _connections;

    public IdleConnectionsTests() => _connections = new IdleConnections<Connection>(Lifetime, Most, _clock);

    [Fact]
    public async Task One_given_back_goes_to_whoever_asks_for_its_Site_next()
    {
        var first = await TakeAsync(Site);
        _connections.GiveBack(first);

        var other = await TakeAsync(Other);
        var second = await TakeAsync(Site);

        Assert.NotSame(first.Connection, other.Connection);
        Assert.Same(first.Connection, second.Connection);
        Assert.False(first.Connection.IsDisposed);
    }

    [Fact]
    public async Task One_in_use_is_nobody_elses()
    {
        var first = await TakeAsync(Site);
        _connections.GiveBack(first);

        var taken = new[] { await TakeAsync(Site), await TakeAsync(Site), await TakeAsync(Site) };

        Assert.Equal(3, taken.Select(t => t.Connection).Distinct().Count());
    }

    [Fact]
    public async Task The_one_given_back_last_is_taken_first_so_that_no_more_are_kept_busy_than_are_needed()
    {
        var (first, second) = (await TakeAsync(Site), await TakeAsync(Site));
        _connections.GiveBack(first);
        _connections.GiveBack(second);

        Assert.Same(second.Connection, (await TakeAsync(Site)).Connection);
        Assert.Same(first.Connection, (await TakeAsync(Site)).Connection);
    }

    [Fact]
    public async Task One_is_given_out_until_its_lifetime_from_when_it_was_opened_ends_however_late_it_comes_back()
    {
        var connection = await TakeAsync(Site);
        _clock.Advance(Lifetime - TimeSpan.FromSeconds(1));
        _connections.GiveBack(connection);
        Assert.Same(connection.Connection, (await TakeAsync(Site)).Connection);

        _clock.Advance(TimeSpan.FromSeconds(1));
        _connections.GiveBack(connection);

        Assert.True(connection.Connection.IsDisposed);
        Assert.NotSame(connection.Connection, (await TakeAsync(Site)).Connection);
    }

    [Fact]
    public async Task One_that_grows_too_old_while_it_is_idle_is_not_given_out()
    {
        var connection = await TakeAsync(Site);
        _connections.GiveBack(connection);
        _clock.Advance(Lifetime);

        Assert.NotSame(connection.Connection, (await TakeAsync(Site)).Connection);
        Assert.True(connection.Connection.IsDisposed);
    }

    /// <summary>They know the Site as it was. The one in use may stay with its user, who may be in the middle of something.</summary>
    [Fact]
    public async Task Once_a_Site_is_forgotten_nobody_gets_one_opened_before_that()
    {
        var (idle, used, other) = (await TakeAsync(Site), await TakeAsync(Site), await TakeAsync(Other));
        _connections.GiveBack(idle);
        _connections.GiveBack(other);

        _connections.Forget(Site);
        Assert.True(idle.Connection.IsDisposed);
        Assert.False(used.Connection.IsDisposed);
        _clock.Advance(TimeSpan.FromSeconds(1));
        var after = await TakeAsync(Site);
        _connections.GiveBack(used);
        _connections.GiveBack(after);

        Assert.True(used.Connection.IsDisposed);
        Assert.Same(after.Connection, (await TakeAsync(Site)).Connection);
        Assert.Same(other.Connection, (await TakeAsync(Other)).Connection);
    }

    [Fact]
    public async Task So_many_are_kept_in_all_and_the_one_given_back_first_goes()
    {
        var sites = Enumerable.Range(1, Most + 1).Select(i => new Uri($"https://contoso.sharepoint.com/sites/{i}")).ToList();
        var taken = new List<Opened<Connection>>();
        foreach (var site in sites)
        {
            taken.Add(await TakeAsync(site));
        }

        foreach (var connection in taken)
        {
            _connections.GiveBack(connection);
        }

        Assert.Equal([true, false, false, false], taken.Select(t => t.Connection.IsDisposed));
        Assert.Same(taken[^1].Connection, (await TakeAsync(sites[^1])).Connection);
    }

    [Fact]
    public async Task One_that_does_not_open_is_not_kept()
    {
        await Assert.ThrowsAsync<InvalidOperationException>(() => _connections.TakeAsync(Site, () => throw new InvalidOperationException()));

        Assert.False((await TakeAsync(Site)).Connection.IsDisposed);
    }

    private Task<Opened<Connection>> TakeAsync(Uri site) => _connections.TakeAsync(site, () => Task.FromResult(new Connection()));

    private sealed class Connection : IDisposable
    {
        public bool IsDisposed { get; private set; }

        public void Dispose() => IsDisposed = true;
    }
}
