using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// An object is the item that a List Context has read, added or updated it as. Saved as another, it would go with the version of its own item, and
/// overwrite the other wherever that has the same, as most new items do.
/// </summary>
public sealed class ChangedIdTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private const string OtherSite = "https://contoso.sharepoint.com/sites/customer-2";

    [Theory]
    [InlineData("read", false)]
    [InlineData("read", true)]
    [InlineData("made by a Select", false)]
    [InlineData("made by a Select", true)]
    [InlineData("added", false)]
    [InlineData("added", true)]
    [InlineData("updated", true)]
    [InlineData("overwritten", false)]
    [InlineData("overwritten", true)]
    [InlineData("read and recycled", false)]
    [InlineData("read and recycled", true)]
    public async Task An_object_given_another_id_is_refused_before_anything_is_sent(string before, bool hasVersion)
    {
        var (gateway, _, context) = Fake(hasVersion);
        await using var _1 = context;
        var job = await JobAsync(context, before);
        var (own, sent) = (job.Id, gateway.WriteBatches.Count());

        (job.Id, job.Version) = (6, 1); // The right version of item 6, too.
        foreach (var change in new Action[]
                 {
                     () => context.Jobs.Update(job),
                     () => context.Jobs.Update(job, j => j.Title),
                     () => context.Jobs.Remove(job, permanently: true),
                 })
        {
            change();
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

            Assert.Contains("Job item 6 in List Lists/Jobs", error.Message);
            Assert.Contains($"read or saved the object as item {own}, and 'Job.Id' has been changed since", error.Message);
            Assert.Contains("make a new object", error.Message);
            context.DiscardPendingChange(job);
        }

        Assert.Equal(sent, gateway.WriteBatches.Count());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task An_Overwrite_a_Recycle_and_an_Add_need_no_version_and_go_by_the_id_an_object_has_now(bool hasVersion)
    {
        var (gateway, list, context) = Fake(hasVersion);
        await using var _1 = context;
        var jobs = await context.Jobs.ToListAsync();
        var (overwritten, recycled, copy) = (jobs[0], jobs[1], jobs[2]);

        (overwritten.Id, recycled.Id, copy.Id) = (6, 5, 0);
        context.Jobs.Update(overwritten, j => j.Title, overwrite: true);
        context.Jobs.Remove(recycled);
        context.Jobs.Add(copy);
        await context.SaveChangesAsync();

        Assert.Equal(
            [
                new WriteRequest.Overwrite(list.Id, 6, """{"Title":"Five"}"""),
                new WriteRequest.Recycle(list.Id, 5),
                new WriteRequest.Add(list.Id, """{"Title":"Seven"}"""),
            ],
            Assert.Single(gateway.WriteBatches).Requests);

        // The copy is the new item now.
        copy.Title = "Eight";
        context.Jobs.Update(copy);
        await context.SaveChangesAsync();
        Assert.Equal(new WriteRequest.Update(list.Id, 8, new ItemVersion(1), """{"Title":"Eight"}"""), Assert.Single(gateway.WriteBatches.Last().Requests));
    }

    [Fact]
    public async Task An_object_overwritten_as_another_item_is_that_one_from_then_on()
    {
        var (gateway, list, context) = Fake(hasVersion: true);
        await using var _1 = context;
        var job = await JobAsync(context, "read");
        job.Id = 6;
        context.Jobs.Update(job, j => j.Title, overwrite: true);
        await context.SaveChangesAsync();

        job.Version = 2;
        context.Jobs.Update(job, j => j.Title);
        await context.SaveChangesAsync();
        Assert.Equal(new WriteRequest.Update(list.Id, 6, new ItemVersion(2), """{"Title":"Five"}"""), Assert.Single(gateway.WriteBatches.Last().Requests));

        (job.Id, job.Version) = (5, 1);
        context.Jobs.Update(job, j => j.Title);
        Assert.Contains("as item 6", (await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync())).Message);
    }

    /// <summary>As the refusal says to do, also with the values of an object that is another item.</summary>
    [Fact]
    public async Task A_new_object_with_the_id_and_the_version_of_an_item_is_saved_as_that()
    {
        var (gateway, list, context) = Fake(hasVersion: true);
        await using var _1 = context;
        var jobs = await context.Jobs.ToListAsync();

        context.Jobs.Update(new Job { Id = 6, Title = jobs[0].Title, Version = 1 });
        context.Jobs.Remove(new Job { Id = 7, Version = 1 }, permanently: true);
        await context.SaveChangesAsync();

        Assert.Equal(
            [new WriteRequest.Update(list.Id, 6, new ItemVersion(1), """{"Title":"Five"}"""), new WriteRequest.Delete(list.Id, 7, new ItemVersion(1))],
            Assert.Single(gateway.WriteBatches).Requests);
    }

    /// <summary>There, its id is that of another item, which mostly has the same version. The List Context for that Site has not met the object, but another of the process has.</summary>
    [Theory]
    [InlineData("read", false)]
    [InlineData("read", true)]
    [InlineData("made by a Select", true)]
    [InlineData("added", true)]
    [InlineData("updated", true)]
    [InlineData("overwritten", false)]
    [InlineData("read and recycled", true)]
    public async Task An_object_of_one_Site_is_refused_on_another_before_any_request(string before, bool hasVersion)
    {
        var (gateway, _, context) = Fake(hasVersion);
        await using var _1 = context;
        var job = await JobAsync(context, before);
        job.Version = 1;
        var there = AddOther(gateway);
        await using var other = Context(gateway, OtherSite, hasVersion);
        var asked = gateway.Requests.Count;

        foreach (var (verb, change) in new (string, Action)[]
                 {
                     ("update", () => other.Jobs.Update(job)),
                     ("update", () => other.Jobs.Update(job, j => j.Title, overwrite: true)),
                     ("recycle", () => other.Jobs.Remove(job)),
                     ("permanently delete", () => other.Jobs.Remove(job, permanently: true)),
                 })
        {
            change();
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => other.SaveChangesAsync());

            Assert.StartsWith($"Cannot {verb} Job item {job.Id} in List Lists/Jobs on Site {OtherSite}: the object was read or saved as an item on Site {SiteUrl}, ", error.Message);
            Assert.Same(job, error.Entity);
            Assert.True(other.DiscardPendingChange(job));
        }

        Assert.Equal(asked, gateway.Requests.Count);
        Assert.Equal("Another", Assert.Single(there.Rows).Values["Title"]);
    }

    /// <summary>What the refusal says to do.</summary>
    [Fact]
    public async Task An_item_of_the_other_Site_is_changed_by_an_object_of_its_own()
    {
        var (gateway, _, context) = Fake(hasVersion: true);
        await using var _1 = context;
        var job = (await context.Jobs.ToListAsync())[0];
        var there = AddOther(gateway);
        await using var other = Context(gateway, OtherSite, hasVersion: true);

        other.Jobs.Update(new Job { Id = 5, Title = job.Title }, j => j.Title, overwrite: true);
        await other.SaveChangesAsync();
        Assert.Equal("Five", Assert.Single(there.Rows).Values["Title"]);

        var read = Assert.Single(await other.Jobs.ToListAsync());
        read.Title = "Read there";
        other.Jobs.Update(read);
        await other.SaveChangesAsync();
        Assert.Equal("Read there", Assert.Single(there.Rows).Values["Title"]);
    }

    /// <summary>An Add makes an item of its own, and from then on the object is that one.</summary>
    [Fact]
    public async Task An_object_that_is_added_on_another_Site_belongs_there_from_then_on()
    {
        var (gateway, _, context) = Fake(hasVersion: true);
        await using var _1 = context;
        var job = (await context.Jobs.ToListAsync())[0];
        AddOther(gateway);
        await using var other = Context(gateway, OtherSite, hasVersion: true);

        job.Id = 0;
        other.Jobs.Add(job);
        await other.SaveChangesAsync();
        job.Title = "Changed there";
        other.Jobs.Update(job);
        await other.SaveChangesAsync();

        context.Jobs.Remove(job);
        Assert.Contains($"as an item on Site {OtherSite}, ", (await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync())).Message);
    }

    [Theory]
    [InlineData(SiteUrl)]
    [InlineData(SiteUrl + "/")]
    [InlineData("https://CONTOSO.sharepoint.com/Sites/Customer-1")]
    public async Task Another_List_Context_for_the_same_Site_saves_it_however_the_address_is_written(string address)
    {
        var (gateway, _, context) = Fake(hasVersion: true);
        await using var _1 = context;
        var job = (await context.Jobs.ToListAsync())[0];
        var there = address == SiteUrl ? null : gateway.AddList(address, "Lists/Jobs").Column("Title", FieldType.Text).Row(5, ("Title", "Five"), ("owshiddenversion", 1));
        await using var other = Context(gateway, address, hasVersion: true);

        other.Jobs.Remove(job);

        Assert.Equal(1, await other.SaveChangesAsync());
        Assert.Empty(there?.Rows ?? []);
    }

    /// <summary>It has values of an item, but is none yet.</summary>
    [Fact]
    public async Task An_object_that_a_Select_made_without_an_id_may_be_given_one()
    {
        var (gateway, list, context) = Fake(hasVersion: true);
        await using var _1 = context;
        var job = (await context.Jobs.Select(j => new Job { Title = j.Title }).ToListAsync())[0];

        (job.Id, job.Version) = (6, 1);
        context.Jobs.Update(job, j => j.Title);
        await context.SaveChangesAsync();

        Assert.Equal(
            new WriteRequest.Update(list.Id, 6, new ItemVersion(1), """{"Title":"Five"}"""),
            Assert.Single(Assert.Single(gateway.WriteBatches).Requests));
    }

    /// <summary>What the List Context has done with an object: it is item 5, or 8 if it was added.</summary>
    private static async Task<Job> JobAsync(JobsContext context, string before)
    {
        var job = before switch
        {
            "read" or "read and recycled" => (await context.Jobs.ToListAsync())[0],
            "made by a Select" => (await context.Jobs.Select(j => new Job { Id = j.Id, Title = j.Title }).ToListAsync())[0],
            "added" => new Job { Title = "Eight" },
            _ => new Job { Id = 5, Title = "Five, edited", Version = 1 },
        };
        switch (before)
        {
            case "added":
                context.Jobs.Add(job);
                break;
            case "updated":
                context.Jobs.Update(job);
                break;
            case "overwritten":
                context.Jobs.Update(job, j => j.Title, overwrite: true);
                break;
            case "read and recycled":
                context.Jobs.Remove(job);
                break;
        }

        await context.SaveChangesAsync();
        return job;
    }

    /// <summary>Items 5, 6 and 7, none of them changed since it was added.</summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, JobsContext Context) Fake(bool hasVersion)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Jobs").Column("Title", FieldType.Text)
            .Row(5, ("Title", "Five"), ("owshiddenversion", 1))
            .Row(6, ("Title", "Six"), ("owshiddenversion", 1))
            .Row(7, ("Title", "Seven"), ("owshiddenversion", 1));
        return (gateway, list, Context(gateway, SiteUrl, hasVersion));
    }

    /// <summary>The same List on another Site, with another item 5 in the same version.</summary>
    private static FakeSharePointGateway.FakeList AddOther(FakeSharePointGateway gateway) =>
        gateway.AddList(OtherSite, "Lists/Jobs").Column("Title", FieldType.Text).Row(5, ("Title", "Another"), ("owshiddenversion", 1));

    private static JobsContext Context(FakeSharePointGateway gateway, string site, bool hasVersion)
    {
        var options = new ListContextOptions().BindSiteRole("CustomerSite", new Uri(site)).UseGateway(gateway);
        return hasVersion ? new VersionedJobsContext(options) : new PlainJobsContext(options);
    }

    public sealed class Job
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? Version { get; set; }
    }

    private abstract class JobsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Job> Jobs { get; set; } = null!;
    }

    private sealed class VersionedJobsContext(ListContextOptions options) : JobsContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Job>().ToList("Lists/Jobs").InSiteRole("CustomerSite").HasVersion(j => j.Version);
    }

    /// <summary>Whose jobs have no version property.</summary>
    private sealed class PlainJobsContext(ListContextOptions options) : JobsContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Job>().ToList("Lists/Jobs").InSiteRole("CustomerSite").Ignore(j => j.Version);
    }
}
