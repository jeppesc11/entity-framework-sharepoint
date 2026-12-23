using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// A List's owner changes its columns while a List Context that has already read the List is in use: the schema it reads
/// again is the List's as it is now, not the one its connection loaded. On a List of its own on the hub.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class SchemaChangeTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItRulesContext>(options => options.BindSiteRole("Hub", sites.Hub).KeepListSchemasFor(TimeSpan.FromSeconds(20))));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Columns_changed_in_SharePoint_are_followed_by_a_List_Context_that_read_the_List_before()
    {
        using var hub = await _tenant.PnPContextAsync(sites.Hub);
        var list = await hub.Web.Lists.AddAsync("ItRules", ListTemplateType.GenericList);
        await list.Fields.AddChoiceAsync("Stage", new FieldChoiceOptions { Choices = ["Planned"], FillInChoice = false });

        await using var context = _tenant.Context<ItRulesContext>();
        Assert.Empty(await context.Rules.ToListAsync());

        // Title is required and Closed is no choice yet: refused, by the List as it is.
        var untitled = new ItRule { Stage = "Planned" };
        context.Rules.Add(untitled);
        Assert.Contains("required column 'Title'", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);

        // The owner makes Title optional and adds the choice: the same List Context saves both at once.
        await SetRequiredAsync(required: false);
        var stage = await FieldAsync("Stage");
        stage.SchemaXml = stage.SchemaXml.Replace("<CHOICE>Planned</CHOICE>", "<CHOICE>Planned</CHOICE><CHOICE>Closed</CHOICE>");
        await stage.UpdateAsync();
        var closed = new ItRule { Title = "Closed", Stage = "Closed" };
        context.Rules.Add(closed);
        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.True(untitled.Id > 0 && closed.Id > 0);

        // The owner makes Title required again: enforced once the kept schema is older than its 20 seconds.
        await SetRequiredAsync(required: true);
        await Task.Delay(TimeSpan.FromSeconds(21));
        context.Rules.Add(new ItRule { Stage = "Planned" });
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.Contains("required column 'Title'", error.Message);

        async Task SetRequiredAsync(bool required)
        {
            var title = await FieldAsync("Title");
            title.Required = required;
            await title.UpdateAsync();
        }

        async Task<IField> FieldAsync(string name)
        {
            using var fresh = await _tenant.PnPContextAsync(sites.Hub);
            var rules = await fresh.Web.Lists.GetByTitleAsync("ItRules", l => l.Fields.QueryProperties(
                f => f.Id, f => f.InternalName, f => f.FieldTypeKind, f => f.Required, f => f.SchemaXml));
            return rules.Fields.AsRequested().Single(f => f.InternalName == name);
        }
    }
}

public sealed class ItRule
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Stage { get; set; }
}

public sealed class ItRulesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItRule> Rules { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItRule>().ToList("Lists/ItRules").InSiteRole("Hub");
}
