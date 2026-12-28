using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Tests.RandomQueries;

namespace SharePoint.Lists.Tests;

/// <summary>
/// An enum with two names for one member, as one has after a choice was renamed while items from before still hold the old one. Both choices are read as that member, so a filter
/// on it finds both, and a save writes the one that the column has.
/// </summary>
public sealed class RenamedChoiceTests
{
    private static readonly Step?[] Some = [Step.Planned, null];

    public static TheoryData<Expression<Func<Job, bool>>> Filters() => new()
    {
        { j => j.Step == Step.Planned },
        { j => j.Step != Step.Planned },
        { j => !(j.Step == Step.New) },
        { j => j.Step != Step.Closed },
        { j => (int?)j.Step == 1 },
        { j => Some.Contains(j.Step) },
        { j => !Some.Contains(j.Step) },
        { j => j.Step != null && new[] { Step.New, Step.Planned, Step.Closed }.Contains(j.Step!.Value) },
        { j => Some.Any(step => j.Step == step) },
        { j => j.After!.Step == Step.Planned },
        { j => j.After!.Step != Step.Planned },
    };

    [Theory]
    [MemberData(nameof(Filters))]
    public async Task A_filter_on_the_member_finds_both_choices(Expression<Func<Job, bool>> filter)
    {
        var sharePoint = new SimulatedSharePoint();
        await using var context = new JobsContext(Options().UseGateway(sharePoint));
        string?[] steps = ["New", "Planned", "Closed", null];
        sharePoint.Hold(context.Model, context.SiteFor, _ => steps.Select((step, i) =>
            new SimulatedItem(i + 1, 1, new Dictionary<string, object?> { ["Title"] = "T", ["Step"] = step, ["After"] = i == 0 ? null : i })));
        var all = await context.Jobs.Include(j => j.After).ToListAsync();

        // As in Entity Framework, a job that comes after none has no step before it, where C# throws.
        foreach (var job in all)
        {
            job.After ??= new Job();
        }

        var found = await context.Jobs.Where(filter).ToListAsync();

        Assert.Equal(all.Where(filter.Compile()).Select(j => j.Id), found.Select(j => j.Id).Order());
    }

    [Fact]
    public async Task Of_a_list_that_has_the_member_twice_each_choice_is_asked_for_once()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Jobs").Column("Step", FieldType.Choice);
        await using var context = new JobsContext(Options().UseGateway(gateway));
        Step[] steps = [Step.New, Step.Planned];

        var plan = await context.Jobs.Where(j => steps.Contains(j.Step!.Value)).ToQueryPlanAsync();

        Assert.Equal(1, plan.Steps[0].Caml.Split(">New<").Length - 1);
        Assert.Equal(1, plan.Steps[0].Caml.Split(">Planned<").Length - 1);
    }

    [Theory]
    [InlineData("New")]
    [InlineData("Planned")]
    public async Task A_save_writes_the_name_that_is_a_choice_of_the_column(string choice)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Jobs").Column("Title", FieldType.Text).Column("After", FieldType.Lookup);
        list.Columns.Add(new("Step", FieldType.Choice) { Choices = [choice, "Closed"] });
        await using var context = new JobsContext(Options().UseGateway(gateway));
        context.Jobs.Add(new Job { Step = Step.Planned });

        await context.SaveChangesAsync();

        Assert.Equal(choice, Assert.Single(list.Rows).Values["Step"]);
    }

    private static ListContextOptions Options() => new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl));

    public enum Step
    {
        New = 1,
        Planned = 1,
        Closed = 2,
    }

    public sealed class Job
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Step? Step { get; set; }
        public int? AfterId { get; set; }
        public Job? After { get; set; }
    }

    private sealed class JobsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Job> Jobs { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Job>().ToList("Lists/Jobs").InSiteRole("CustomerSite").HasOne(j => j.After).ViaLookup("After");
    }
}
