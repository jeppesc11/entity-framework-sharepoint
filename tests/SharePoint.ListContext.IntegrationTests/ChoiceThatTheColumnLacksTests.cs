using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// The warning of a filter on a choice that the column does not have, held against what SharePoint finds: nothing for a choice that never was, and the item for one that is written in another
/// case, or was taken off the column after the item got it. On a List of its own on the hub.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class ChoiceThatTheColumnLacksTests : IAsyncLifetime
{
    private static readonly TimeSpan SchemaKept = TimeSpan.FromSeconds(20);

    private readonly CrossSites _sites;
    private readonly RecordingLoggerProvider _log = new();
    private readonly ILoggerFactory _loggerFactory;
    private readonly Tenant _tenant;

    public ChoiceThatTheColumnLacksTests(CrossSites sites, ITestOutputHelper output)
    {
        _sites = sites;
        _loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(_log));
        _tenant = new(output, services => services.AddListContext<ItChoicesContext>(options =>
            options.BindSiteRole("Hub", sites.Hub).KeepListSchemasFor(SchemaKept).UseLoggerFactory(_loggerFactory)));
    }

    private IEnumerable<string> Warnings => _log.Entries.Where(entry => entry.EventId.Name == "NoSuchChoice").Select(entry => entry.Message);

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync()
    {
        await _tenant.DisposeAsync();
        _loggerFactory.Dispose();
    }

    [TenantFact]
    public async Task A_choice_that_never_was_is_warned_of_and_one_that_an_item_holds_is_not()
    {
        using var hub = await _tenant.PnPContextAsync(_sites.Hub);
        var list = await hub.Web.Lists.AddAsync("ItChoices", ListTemplateType.GenericList);
        await list.Fields.AddChoiceAsync("Stage", new FieldChoiceOptions { Choices = ["Planned", "Closed"], FillInChoice = false });
        await list.Fields.AddChoiceMultiAsync("Tags", new FieldChoiceMultiOptions { Choices = ["Red", "Blue"], FillInChoice = false });
        await using var context = _tenant.Context<ItChoicesContext>();
        context.Items.Add(new ItChoice { Title = "One", Stage = "Planned", Tags = ["Red"] });
        await context.SaveChangesAsync();

        Assert.Single(await context.Items.Where(i => i.Stage == "Planned").ToListAsync());
        Assert.Single(await context.Items.Where(i => i.Stage == "planned").ToListAsync());
        Assert.Single(await context.Items.Where(i => i.Stage == "Planlagt" || i.Stage == "Planned").ToListAsync());
        Assert.Single(await context.Items.Where(i => i.Tags!.Contains("Red")).ToListAsync());
        Assert.Empty(await context.Items.Where(i => i.Stage == "Closed").ToListAsync());
        Assert.Empty(Warnings);

        Assert.Empty(await context.Items.Where(i => i.Stage == "Planlagt").ToListAsync());
        Assert.Empty(await context.Items.Where(i => i.Tags!.Contains("Green")).ToListAsync());
        Assert.Collection(
            Warnings,
            warning => Assert.Contains("asks for no choice that column 'Stage' of List Lists/ItChoices", warning),
            warning => Assert.Contains("Those are: Red, Blue.", warning));
    }

    [TenantFact]
    public async Task An_item_is_found_by_a_choice_that_was_taken_off_the_column_without_a_warning()
    {
        using var hub = await _tenant.PnPContextAsync(_sites.Hub);
        var list = await hub.Web.Lists.AddAsync("ItChoicesTakenOff", ListTemplateType.GenericList);
        var stage = await list.Fields.AddChoiceAsync("Stage", new FieldChoiceOptions { Choices = ["Planned", "Closed"], FillInChoice = false });
        await using var context = _tenant.Context<ItChoicesContext>();
        context.TakenOff.Add(new ItChoiceTakenOff { Title = "One", Stage = "Planned" });
        await context.SaveChangesAsync();

        await stage.LoadAsync(f => f.SchemaXml);
        stage.SchemaXml = stage.SchemaXml.Replace("<CHOICE>Planned</CHOICE>", "");
        await stage.UpdateAsync();
        await Task.Delay(SchemaKept + TimeSpan.FromSeconds(1));

        var planned = context.TakenOff.Where(i => i.Stage == "Planned");
        Assert.Contains("with no choice that column 'Stage' has. Those are: Closed", (await planned.ToQueryPlanAsync()).ToString());
        Assert.Single(await planned.ToListAsync());
        Assert.Empty(Warnings);
    }

    public sealed class ItChoice
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public IReadOnlyList<string>? Tags { get; set; }
    }

    public sealed class ItChoiceTakenOff
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
    }

    public sealed class ItChoicesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<ItChoice> Items { get; set; } = null!;
        public ListSet<ItChoiceTakenOff> TakenOff { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<ItChoice>().ToList("Lists/ItChoices").InSiteRole("Hub");
            model.Entity<ItChoiceTakenOff>().ToList("Lists/ItChoicesTakenOff").InSiteRole("Hub");
        }
    }
}
