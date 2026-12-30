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
        Assert.Contains("required column 'Title'", (await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync())).Message);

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
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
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

    /// <summary>One List Context has read the old List, and has it loaded. The other gets the ids that the library has kept.</summary>
    [TenantTheory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_List_deleted_and_made_again_is_found_by_the_next_query_and_by_the_save_after_one_that_failed(bool inTheSameListContext)
    {
        await using var tenant = new Tenant(output, services => services.AddListContext<ItRemadeContext>(options => options.BindSiteRole("Hub", sites.Hub)));
        await MakeAsync();
        await using var before = tenant.Context<ItRemadeContext>();
        before.Items.Add(new ItRemade { Title = "Old" });
        await before.SaveChangesAsync();
        Assert.Equal("Old", Assert.Single(await before.Items.ToListAsync()).Title);

        // Between two queries.
        await MakeAsync();
        await using var other = tenant.Context<ItRemadeContext>();
        var context = inTheSameListContext ? before : other;
        Assert.Empty(await context.Items.ToListAsync());
        context.Items.Add(new ItRemade { Title = "New" });
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("New", Assert.Single(await context.Items.ToListAsync()).Title);

        // Between two saves.
        await MakeAsync();
        context.Items.Add(new ItRemade { Title = "Newer" });
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        var change = Assert.Single(error.Changes);
        AssertSaysThatTheListIsGone(change);
        Assert.Equal(1, await context.SaveChangesAsync());
        var item = Assert.Single(await context.Items.ToListAsync());
        Assert.Equal("Newer", item.Title);

        // The changes of an item find out as an Add does, each on its own. Before it is deleted for good, SharePoint is asked whether an item is a folder if it was only added, and
        // refuses that already.
        foreach (var (register, isAsked) in new (Action<ItRemade>, bool)[]
                 {
                     (old => context.Items.Update(old), false),
                     (old => context.Items.Remove(old), false),
                     (old => context.Items.Remove(old, permanently: true), true),
                 })
        {
            await MakeAsync();
            register(item);
            var failed = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
            if (isAsked)
            {
                output.WriteLine($"SharePoint says what an item of a List that is gone is with {failed.InnerException}");
                Assert.Equal(ChangeOutcome.NotSent, Assert.Single(failed.Changes).Outcome);
            }
            else
            {
                AssertSaysThatTheListIsGone(Assert.Single(failed.Changes));
            }

            context.DiscardPendingChange(item);

            item = new ItRemade { Title = "Newest" };
            context.Items.Add(item);
            Assert.Equal(1, await context.SaveChangesAsync());
            Assert.Equal("Newest", Assert.Single(await context.Items.ToListAsync()).Title);
        }

        // Gone for good.
        await DeleteAsync();
        var gone = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Items.ToListAsync());
        output.WriteLine($"SharePoint answers a query on a List that is gone with {gone.InnerException}");
        Assert.StartsWith($"List Lists/ItRemade of Entity 'ItRemade' (Site Role Hub) does not exist on Site {sites.Hub}", gone.Message);

        void AssertSaysThatTheListIsGone(ChangeResult failed)
        {
            output.WriteLine($"SharePoint answers a change of a List that is gone with {failed.Error}");
            Assert.Equal((ChangeOutcome.Failed, 404), (failed.Outcome, failed.Error?.StatusCode));
            Assert.StartsWith("-2130575322", failed.Error?.Code, StringComparison.Ordinal);
        }

        async Task MakeAsync()
        {
            await DeleteAsync();
            using var hub = await _tenant.PnPContextAsync(sites.Hub);
            await hub.Web.Lists.AddAsync("ItRemade", ListTemplateType.GenericList);
        }

        async Task DeleteAsync()
        {
            using var hub = await _tenant.PnPContextAsync(sites.Hub);
            if (await hub.Web.Lists.GetByTitleAsync("ItRemade") is { } list)
            {
                await list.DeleteAsync();
            }
        }
    }

    /// <summary>
    /// The Site itself has another id then, which PnP.Core asks for items by. Its web has the same as before (tried on a tenant). One List Context is open all the while and finds out, one is
    /// open too and hears of it, and one comes after that.
    /// </summary>
    [TenantFact]
    public async Task A_Site_deleted_and_made_again_is_found_by_the_next_query_of_every_List_Context()
    {
        var site = await sites.MakeSiteAsync("remade");
        await using var tenant = new Tenant(output, services => services.AddListContext<ItRemadeContext>(options => options.BindSiteRole("Hub", site)));
        await FillAsync("Old");
        await using var open = tenant.Context<ItRemadeContext>();
        await using var alsoOpen = tenant.Context<ItRemadeContext>();
        Assert.Equal("Old", Assert.Single(await open.Items.ToListAsync()).Title);
        Assert.Equal("Old", Assert.Single(await alsoOpen.Items.ToListAsync()).Title);

        await sites.DeleteSiteAsync(site);
        Assert.Equal(site, await sites.MakeSiteAsync("remade"));
        await FillAsync("New");

        Assert.Equal("New", Assert.Single(await open.Items.ToListAsync()).Title);
        Assert.Equal("New", Assert.Single(await alsoOpen.Items.ToListAsync()).Title);
        await using var next = tenant.Context<ItRemadeContext>();
        Assert.Equal("New", Assert.Single(await next.Items.ToListAsync()).Title);

        // A save, by a List Context that has the Site as it is now.
        open.Items.Add(new ItRemade { Title = "Newer" });
        Assert.Equal(1, await open.SaveChangesAsync());

        async Task FillAsync(string title)
        {
            using var made = await _tenant.PnPContextAsync(site);
            var list = await made.Web.Lists.AddAsync("ItRemade", ListTemplateType.GenericList);
            await list.Items.AddAsync(new Dictionary<string, object> { ["Title"] = title });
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

public sealed class ItRemade
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

public sealed class ItRemadeContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItRemade> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItRemade>().ToList("Lists/ItRemade").InSiteRole("Hub");
}
