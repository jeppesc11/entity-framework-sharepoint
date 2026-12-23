using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>An Add that names its columns, so SharePoint gives the others their default values.</summary>
public sealed class AddNamedColumnsTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Job
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public string? Code { get; set; }
        public DateTime? Created { get; set; }
        public int? Version { get; set; }
    }

    public sealed class JobsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Job> Jobs { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Job>().ToList("Lists/Jobs").InSiteRole("CustomerSite").HasVersion(j => j.Version);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, JobsContext Context) Fake(bool codeRequired = false)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Jobs")
            .Column("Title", FieldType.Text)
            .Column("Stage", FieldType.Text, required: true, defaultValue: "Planned")
            .Column("Code", FieldType.Text, required: codeRequired)
            .Column("Created", FieldType.DateTime, readOnlyField: true);
        return (gateway, list, new JobsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    [Fact]
    public async Task Only_the_named_columns_are_sent_and_the_others_get_their_defaults()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var one = new Job { Title = "a" };

        context.Jobs.Add(one, j => j.Title);
        context.Jobs.AddRange([new Job { Title = "b", Code = "B" }, new Job { Title = "c" }], j => new { j.Title, j.Code });
        await context.SaveChangesAsync();

        Assert.Equal(
            ["""{"Title":"a"}""", """{"Title":"b","Code":"B"}""", """{"Title":"c","Code":null}"""],
            gateway.WriteBatches.Single().Requests.Select(r => r.Body));
        Assert.Equal(["Planned", "Planned", "Planned"], list.Rows.Select(r => r.Values["Stage"]));
        Assert.Equal((1, 1), (one.Id, one.Version));
    }

    [Fact]
    public async Task The_Entity_lacks_the_defaults_so_a_whole_Update_of_it_is_refused_and_a_named_one_is_not()
    {
        var (_, list, context) = Fake();
        await using var _1 = context;
        var job = new Job { Title = "a" };
        context.Jobs.Add(job, j => j.Title);
        await context.SaveChangesAsync();

        context.Jobs.Update(job);
        Assert.Contains("an Add that wrote, only some of its columns", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
        context.DiscardPendingChange(job);

        job.Title = "b";
        context.Jobs.Update(job, j => j.Title);
        await context.SaveChangesAsync();
        Assert.Equal(("b", "Planned"), (list.Rows.Single().Values["Title"], list.Rows.Single().Values["Stage"]));
    }

    [Fact]
    public async Task A_required_column_without_a_default_must_be_named()
    {
        var (gateway, _, context) = Fake(codeRequired: true);
        await using var _1 = context;
        context.Jobs.Add(new Job { Title = "a", Code = "A" }, j => j.Title);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("required column 'Code' is left empty, since it is not among the columns the Add names", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task What_no_change_writes_cannot_be_named()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;

        Assert.Contains("SharePoint gives it", Assert.Throws<ArgumentException>(() => context.Jobs.Add(new Job(), j => j.Id)).Message);
        Assert.Contains("a new item has none of", Assert.Throws<ArgumentException>(() => context.Jobs.Add(new Job(), j => j.Version)).Message);
        Assert.Throws<ArgumentException>(() => context.Jobs.AddRange([new Job()], j => new { Code = j.Title + "x" }));
        Assert.Throws<ArgumentException>(() => context.Jobs.AddRange([new Job(), null!], j => j.Title));
        Assert.Equal(0, await context.SaveChangesAsync());

        context.Jobs.Add(new Job(), j => j.Created);
        Assert.Contains("the columns the Add names", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);
    }
    [Fact]
    public async Task A_navigation_cannot_be_named_and_the_refusal_says_which_property_can()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        var one = Assert.Throws<ArgumentException>(() => context.Items.Add(new TypedItem(), t => t.Engagement));
        var several = Assert.Throws<ArgumentException>(() => context.Items.Add(new TypedItem(), t => t.Engagements));

        Assert.Contains("'TypedItem.Engagement' is a navigation, and navigations are never saved: name its id property 'EngagementId' instead.", one.Message);
        Assert.Contains("'TypedItem.Engagements' is a navigation, and navigations are never saved: name its ids property 'EngagementIds' instead.", several.Message);
    }
}
