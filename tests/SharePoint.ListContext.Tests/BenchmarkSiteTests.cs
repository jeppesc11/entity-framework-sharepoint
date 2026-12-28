using SharePoint.Lists.Benchmarks;

namespace SharePoint.Lists.Tests;

/// <summary>The Site that the benchmark makes for what it writes: it is gone afterwards, whatever happens, and no other is touched.</summary>
public sealed class BenchmarkSiteTests
{
    private static readonly Uri Anchor = new("https://contoso.sharepoint.com/sites/charlie");

    private readonly SitesOfATenant _sites = new() { All = { Anchor, new("https://contoso.sharepoint.com/sites/listcontext-it-1-hub"), new("https://contoso.sharepoint.com/sites/sales") } };

    [Fact]
    public async Task The_Site_is_there_for_the_work_and_gone_afterwards()
    {
        var before = _sites.All.ToList();

        await OwnSite.UseAsync(_sites, Anchor, own =>
        {
            Assert.Equal([.. before, own], _sites.All);
            return Task.CompletedTask;
        });

        Assert.Equal(before, _sites.All);
        Assert.Equal(_sites.Created, _sites.Deleted);
    }

    [Fact]
    public async Task The_Site_is_gone_also_if_a_run_fails_and_that_failure_is_told()
    {
        var before = _sites.All.ToList();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => OwnSite.UseAsync(_sites, Anchor, _ => throw new InvalidOperationException("The run failed.")));

        Assert.Equal("The run failed.", error.Message);
        Assert.Equal(before, _sites.All);
    }

    [Fact]
    public async Task The_Site_is_gone_also_if_creating_it_fails_when_it_is_there_already()
    {
        var before = _sites.All.ToList();
        _sites.CreatingEndsWith = new TimeoutException();

        await Assert.ThrowsAsync<TimeoutException>(() => OwnSite.UseAsync(_sites, Anchor, _ => Task.CompletedTask));

        Assert.Equal(before, _sites.All);
    }

    [Fact]
    public async Task What_failed_is_told_also_if_the_Site_cannot_be_deleted_then()
    {
        _sites.DeletingEndsWith = new TimeoutException();

        var error = await Assert.ThrowsAsync<AggregateException>(() => OwnSite.UseAsync(_sites, Anchor, _ => throw new InvalidOperationException()));

        Assert.Contains(_sites.Created.Single().ToString(), error.Message);
        Assert.Collection(error.InnerExceptions, first => Assert.IsType<InvalidOperationException>(first), second => Assert.IsType<TimeoutException>(second));
    }

    [Fact]
    public async Task Sites_that_an_earlier_run_left_are_deleted_and_no_others()
    {
        var before = _sites.All.ToList();
        Uri[] left = [new("https://contoso.sharepoint.com/sites/listcontext-bm-12345678"), new("https://contoso.sharepoint.com/sites/LISTCONTEXT-BM-87654321")];
        Uri[] others = [new("https://contoso.sharepoint.com/teams/listcontext-bm-12345678"), new("https://contoso-my.sharepoint.com/sites/listcontext-bm-12345678")];
        _sites.All.AddRange([.. left, .. others]);

        await OwnSite.UseAsync(_sites, Anchor, _ => Task.CompletedTask);

        Assert.Equal([.. before, .. others], _sites.All);
    }

    private sealed class SitesOfATenant : ISites
    {
        public List<Uri> All { get; } = [];

        public List<Uri> Created { get; } = [];

        public List<Uri> Deleted { get; } = [];

        /// <summary>What creating a Site ends with, though the Site is there.</summary>
        public Exception? CreatingEndsWith { get; set; }

        public Exception? DeletingEndsWith { get; set; }

        public Task<IReadOnlyList<Uri>> AllAsync() => Task.FromResult<IReadOnlyList<Uri>>(All.ToList());

        public Task CreateAsync(Uri site)
        {
            All.Add(site);
            Created.Add(site);
            return CreatingEndsWith is { } error ? Task.FromException(error) : Task.CompletedTask;
        }

        public Task DeleteAsync(Uri site)
        {
            if (DeletingEndsWith is { } error)
            {
                return Task.FromException(error);
            }

            All.Remove(site);
            Deleted.Add(site);
            return Task.CompletedTask;
        }
    }
}
