using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of customer Site 1's ItTagged: a Hyperlink and a single-value managed metadata column.</summary>
public sealed class ItTaggedItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IFieldUrlValue? Website { get; set; }
    public IFieldTaxonomyValue? Department { get; set; }
    public int? Version { get; set; }
}

/// <summary>An item of ItTagged with its multi-value managed metadata column Topics, which the library does not write.</summary>
public sealed class ItTopicsItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IFieldValueCollection? Topics { get; set; }
}

/// <summary>An item of ItTagged with its columns in the library's own types.</summary>
public sealed class ItTagged
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public HyperlinkValue? Website { get; set; }
    public TermValue? Department { get; set; }
    public IReadOnlyList<TermValue>? Topics { get; set; }
}

public sealed class ItTaggedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItTaggedItem> Items { get; set; } = null!;
    public ListSet<ItTopicsItem> Topics { get; set; } = null!;
    public ListSet<ItTagged> Tagged { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTaggedItem>().ToList("Lists/ItTagged").InSiteRole("CustomerSite").HasVersion(i => i.Version);
        model.Entity<ItTopicsItem>().ToList("Lists/ItTagged").InSiteRole("CustomerSite");
        model.Entity<ItTagged>().ToList("Lists/ItTagged").InSiteRole("CustomerSite").HasReadOnlyColumn(i => i.Topics);
    }
}

/// <summary>
/// Writing Hyperlink and managed metadata columns to customer Site 1's ItTagged, which the run provisions empty,
/// on a term set of the Site's own site collection term group (Cloud, AI and R&amp;D).
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class HyperlinkAndTaxonomyWriteTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItTaggedContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task The_model_mapping_a_hyperlink_and_a_term_value_matches_ItTagged()
    {
        await using var context = Context();

        await context.ValidateModelAsync();
    }

    [TenantFact]
    public async Task A_hyperlink_and_a_term_added_then_updated_then_emptied_read_back_as_written_and_each_Update_raises_the_Item_Version_by_exactly_one()
    {
        var terms = sites.Terms!.Terms;
        var run = Guid.NewGuid().ToString("N")[..8];
        var item = new ItTaggedItem
        {
            Title = run,
            Website = new FieldUrlValue("https://contoso.com/a?b=1&c=%C3%A6", "Contoso \"æøå\""),
            Department = new FieldTaxonomyValue(terms["Cloud"], "Cloud"),
        };
        await using (var adding = Context())
        {
            adding.Items.Add(item);
            Assert.Equal(1, await adding.SaveChangesAsync());
        }

        Assert.Equal(1, item.Version);
        await using var context = Context();
        var read = await ReadAsync(context, run);
        AssertHyperlink(("https://contoso.com/a?b=1&c=%C3%A6", "Contoso \"æøå\""), read.Website);
        Assert.Equal((terms["Cloud"], "Cloud"), (read.Department!.TermId, read.Department.Label));

        read.Website = new FieldUrlValue("https://contoso.com/y");
        read.Department = new FieldTaxonomyValue(terms["AI"], "AI");
        context.Items.Update(read);
        await context.SaveChangesAsync();
        Assert.Equal(2, read.Version);
        var updated = await ReadFreshAsync(run);
        Assert.Equal(2, updated.Version);
        AssertHyperlink(("https://contoso.com/y", "https://contoso.com/y"), updated.Website);
        Assert.Equal((terms["AI"], "AI"), (updated.Department!.TermId, updated.Department.Label));

        read.Website = null;
        read.Department = null;
        context.Items.Update(read);
        await context.SaveChangesAsync();
        Assert.Equal(3, read.Version);
        var emptied = await ReadFreshAsync(run);
        Assert.Equal(3, emptied.Version);
        Assert.Null(emptied.Website!.Url);
        Assert.Equal(Guid.Empty, emptied.Department!.TermId);

        // Read back empty, both columns arrive as values, not null: updating the whole item keeps them empty.
        emptied.Title = $"{run} again";
        context.Items.Update(emptied);
        await context.SaveChangesAsync();
        Assert.Equal(4, emptied.Version);
        var again = await ReadFreshAsync($"{run} again");
        Assert.Equal(4, again.Version);
        Assert.Null(again.Website!.Url);
        Assert.Equal(Guid.Empty, again.Department!.TermId);
    }

    [TenantFact]
    public async Task A_hyperlink_and_a_term_in_the_library_s_own_types_are_saved_read_again_as_they_were_and_emptied()
    {
        var terms = sites.Terms!.Terms;
        var run = Guid.NewGuid().ToString("N")[..8];
        var item = new ItTagged
        {
            Title = run,
            Website = new HyperlinkValue("https://contoso.com/a?b=1&c=%C3%A6", "Contoso \"æøå\""),
            Department = new TermValue(terms["Cloud"], "Cloud"),
        };
        await using var context = Context();
        context.Tagged.Add(item);
        await context.SaveChangesAsync();
        var read = await ReadTaggedAsync();
        Assert.Equal((item.Website, item.Department), (read.Website, read.Department));
        Assert.Empty(read.Topics!);
        await FindsAsync(1, i => i.Title == run && i.Website != null && i.Department != null);

        // Without a description, a hyperlink gets its address for one, and without a label, a term gets its own.
        (item.Website, item.Department) = (new HyperlinkValue("https://contoso.com/y"), new TermValue(terms["AI"]));
        context.Tagged.Update(item);
        await context.SaveChangesAsync();
        read = await ReadTaggedAsync();
        Assert.Equal((new HyperlinkValue("https://contoso.com/y", "https://contoso.com/y"), new TermValue(terms["AI"], "AI")), (read.Website, read.Department));

        (item.Website, item.Department) = (null, null);
        context.Tagged.Update(item);
        await context.SaveChangesAsync();
        read = await ReadTaggedAsync();
        Assert.Equal((null, null), (read.Website, read.Department));
        await FindsAsync(1, i => i.Title == run && i.Website == null && i.Department == null && !i.Topics!.Any());
        await FindsAsync(0, i => i.Title == run && i.Topics!.Any());

        async Task<ItTagged> ReadTaggedAsync()
        {
            await using var reader = Context();
            return await reader.Tagged.Where(i => i.Title == run).SingleAsync();
        }

        async Task FindsAsync(int count, System.Linq.Expressions.Expression<Func<ItTagged, bool>> filter)
        {
            await using var reader = Context();
            Assert.Equal(count, (await reader.Tagged.Where(filter).ToListAsync()).Count);
        }
    }

    [TenantFact]
    public async Task A_term_is_stored_by_its_id_with_the_term_stores_own_label_whatever_label_is_sent()
    {
        var terms = sites.Terms!.Terms;
        var run = Guid.NewGuid().ToString("N")[..8];
        await using (var adding = Context())
        {
            adding.Items.Add(new ItTaggedItem { Title = run, Department = new FieldTaxonomyValue(terms["Cloud"], "Not the label") });
            adding.Items.Add(new ItTaggedItem { Title = $"{run} r&d", Department = new FieldTaxonomyValue(terms["R&D"], "R&D") });
            await adding.SaveChangesAsync();
        }

        Assert.Equal((terms["Cloud"], "Cloud"), ((await ReadFreshAsync(run)).Department!.TermId, (await ReadFreshAsync(run)).Department!.Label));
        var research = (await ReadFreshAsync($"{run} r&d")).Department!;
        Assert.Equal((terms["R&D"], "R\uFF06D"), (research.TermId, research.Label));
    }

    [TenantFact]
    public async Task A_multi_value_managed_metadata_column_fails_the_save_before_any_request()
    {
        var run = Guid.NewGuid().ToString("N")[..8];
        await using var context = Context();
        context.Topics.Add(new ItTopicsItem { Title = run });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("multi-value managed metadata column 'Topics'", error.Message);
        await using var reader = Context();
        Assert.DoesNotContain(await reader.Items.ToListAsync(), i => i.Title == run);
    }

    [TenantFact]
    public async Task A_multi_value_managed_metadata_column_reads_every_term_with_its_label_and_id()
    {
        // The items are added with PnP.Core, since the library does not write the column.
        var terms = sites.Terms!.Terms;
        var run = Guid.NewGuid().ToString("N")[..8];
        string[][] tagged = [[], ["Cloud"], ["AI", "R&D", "Cloud"]];
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var list = await site.Web.Lists.GetByTitleAsync("ItTagged");
            foreach (var labels in tagged)
            {
                var values = new Dictionary<string, object> { ["Title"] = $"{run} {labels.Length}" };
                if (labels.Length > 0)
                {
                    values["Topics"] = new FieldValueCollection(labels.Select(label => new FieldTaxonomyValue(terms[label], label)));
                }

                await list.Items.AddAsync(values);
            }
        }

        await using var context = Context();
        Assert.Empty(await TopicsOfAsync(context, $"{run} 0"));
        Assert.Equal([(terms["Cloud"], "Cloud")], await TopicsOfAsync(context, $"{run} 1"));
        // The term store keeps "&" as a full-width one.
        (Guid, string)[] several = [(terms["AI"], "AI"), (terms["R&D"], "R\uFF06D"), (terms["Cloud"], "Cloud")];
        Assert.Equal(several, await TopicsOfAsync(context, $"{run} 3"));

        // An Update naming other columns leaves the terms as they are.
        var item = await context.Topics.Where(i => i.Title == $"{run} 3").SingleAsync();
        item.Title = $"{run} renamed";
        context.Topics.Update(item, i => i.Title);
        await context.SaveChangesAsync();
        await using var reader = Context();
        Assert.Equal(several, await TopicsOfAsync(reader, $"{run} renamed"));
    }

    private static async Task<IEnumerable<(Guid, string)>> TopicsOfAsync(ItTaggedContext context, string title) =>
        (await context.Topics.Where(i => i.Title == title).SingleAsync()).Topics!.Values.Cast<IFieldTaxonomyValue>().Select(t => (t.TermId, t.Label));

    private static void AssertHyperlink((string Url, string Description) expected, IFieldUrlValue? actual) =>
        Assert.Equal(expected, (actual!.Url, actual.Description));

    private ItTaggedContext Context() => _tenant.Context<ItTaggedContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1));

    private static async Task<ItTaggedItem> ReadAsync(ItTaggedContext context, string title) =>
        (await context.Items.ToListAsync()).Single(i => i.Title == title);

    private async Task<ItTaggedItem> ReadFreshAsync(string title)
    {
        await using var context = Context();
        return await ReadAsync(context, title);
    }
}
