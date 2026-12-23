using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>An Update told to overwrite: named columns, by the item's id, without a version check.</summary>
public sealed class OverwriteTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Job
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public int? Version { get; set; }
    }

    public sealed class JobsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Job> Jobs { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Job>().ToList("Lists/Jobs").InSiteRole("CustomerSite").HasVersion(j => j.Version);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, JobsContext Context) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Jobs").Column("Title", FieldType.Text).Column("Stage", FieldType.Text)
            .Row(5, ("Title", "a"), ("Stage", "Planned"), ("owshiddenversion", 3))
            .Row(6, ("Title", "b"), ("Stage", "Planned"), ("owshiddenversion", 1));
        return (gateway, list, new JobsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    [Fact]
    public async Task The_named_columns_are_written_by_id_without_reading_the_item_and_the_others_are_left_alone()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;

        context.Jobs.UpdateRange([new Job { Id = 5, Stage = "Closed" }, new Job { Id = 6, Stage = "Closed" }], j => j.Stage, overwrite: true);
        await context.SaveChangesAsync();

        Assert.Equal(
            [new WriteRequest.Overwrite(list.Id, 5, """{"Stage":"Closed"}"""), new WriteRequest.Overwrite(list.Id, 6, """{"Stage":"Closed"}""")],
            gateway.WriteBatches.Single().Requests);
        Assert.Equal([("a", "Closed"), ("b", "Closed")], list.Rows.Select(r => ((string)r.Values["Title"]!, (string)r.Values["Stage"]!)));
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task It_overwrites_what_others_changed_and_the_version_read_before_is_forgotten()
    {
        var (_, list, context) = Fake();
        await using var _1 = context;
        var job = await context.Jobs.FirstAsync();
        list.ChangeElsewhere(5, ("Stage", "Theirs"));

        job.Stage = "Mine";
        context.Jobs.Update(job, j => j.Stage, overwrite: true);
        await context.SaveChangesAsync();
        Assert.Equal(("Mine", 5), (list.Rows[0].Values["Stage"], list.Rows[0].Values["owshiddenversion"]));
        Assert.Null(job.Version);

        // Checked again, it is refused rather than sent with a version that may skip somebody's change.
        context.Jobs.Update(job, j => j.Stage);
        Assert.Contains("pass overwrite: true", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
    }

    [Fact]
    public async Task Without_it_a_changed_item_is_still_a_Version_Conflict()
    {
        var (_, list, context) = Fake();
        await using var _1 = context;
        var job = await context.Jobs.FirstAsync();
        list.ChangeElsewhere(5, ("Stage", "Theirs"));

        context.Jobs.Update(job, j => j.Stage);
        var failure = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.True(Assert.Single(failure.Changes).IsVersionConflict);
        Assert.Equal("Theirs", list.Rows[0].Values["Stage"]);
    }

    [Fact]
    public async Task An_item_that_is_gone_fails_and_one_without_an_id_is_refused()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        var gone = new Job { Id = 99, Stage = "Closed" };
        context.Jobs.Update(gone, j => j.Stage, overwrite: true);
        Assert.Equal(404, Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes).Error!.StatusCode);
        context.DiscardPendingChange(gone);

        context.Jobs.Update(new Job { Stage = "Closed" }, j => j.Stage, overwrite: true);
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
    }
}
