using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItMixed: columns with a default, people as person values, and columns holding several values.</summary>
public sealed class ItMixed
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Stage { get; set; }
    public double? Rank { get; set; }
    public IFieldUrlValue? Link { get; set; }
    public IFieldTaxonomyValue? Department { get; set; }
    public IFieldUserValue? Boss { get; set; }
    public IReadOnlyList<int>? Crew { get; set; }
    public IReadOnlyList<string>? Colors { get; set; }
    public IReadOnlyList<int>? EngagementIds { get; set; }
    public IReadOnlyList<ItTypedEngagement>? Engagements { get; set; }
}

public sealed class ItMixedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItMixed> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTypedEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite");
        model.Entity<ItMixed>().ToList("Lists/ItMixed").InSiteRole("CustomerSite").HasMany(i => i.Engagements).ViaLookup("Engagements");
    }
}

/// <summary>An item of ItColumns, whose Topics holds terms.</summary>
public sealed class ItTopical
{
    public int Id { get; set; }
    public IFieldValueCollection? Topics { get; set; }
}

public sealed class ItTopicalContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItTopical> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItTopical>().ToList("Lists/ItColumns").InSiteRole("CustomerSite");
}

/// <summary>Adding with defaults, people by e-mail and as person values, and filters on empty columns and those with several values, on customer Site 1.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class AddPeopleAndFilterTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItMixedContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItTopicalContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Defaults_people_and_filters_work_as_the_fake_does()
    {
        var logins = new List<string>();
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var list = await site.Web.Lists.AddAsync("ItMixed", ListTemplateType.GenericList);
            await list.Fields.AddFieldAsXmlAsync("""<Field Type="Choice" Name="Stage" StaticName="Stage" DisplayName="Stage" Required="TRUE"><Default>Planned</Default><CHOICES><CHOICE>Planned</CHOICE><CHOICE>Closed</CHOICE></CHOICES></Field>""");
            await list.Fields.AddFieldAsXmlAsync("""<Field Type="Number" Name="Rank" StaticName="Rank" DisplayName="Rank"><Default>7</Default></Field>""");
            await list.Fields.AddUrlAsync("Link", new FieldUrlOptions { DisplayFormat = UrlFieldFormatType.Hyperlink });
            await list.Fields.AddTaxonomyAsync("Department", new FieldTaxonomyOptions { TermStoreId = sites.Terms!.TermStoreId, TermSetId = sites.Terms.TermSetId });
            await list.Fields.AddUserAsync("Boss", new FieldUserOptions());
            await list.Fields.AddUserMultiAsync("Crew", new FieldUserOptions());
            await list.Fields.AddChoiceMultiAsync("Colors", new FieldChoiceMultiOptions { Choices = ["Red", "Reddish", "Dark Red"], FillInChoice = false });
            await list.Fields.AddLookupMultiAsync("Engagements", new FieldLookupOptions
            {
                LookupListId = (await site.Web.Lists.GetByTitleAsync("ItEngagements", l => l.Id)).Id,
                LookupFieldName = "Title",
            });
            foreach (var id in sites.Customer1People)
            {
                logins.Add((await site.Web.GetUserByIdAsync(id)).LoginName);
            }
        }

        var (first, second) = (sites.Customer1People[0], sites.Customer1People[1]);
        await using var context = _tenant.Context<ItMixedContext>();
        await context.ValidateModelAsync();

        // By login name, and by what follows the last | in it, the user principal name. More than a batch, one not found in each.
        var upn = logins[1].Split('|')[^1];
        var strangers = Enumerable.Range(1, 101).Select(i => $"nobody-{i}@contoso.com");
        var ids = await context.EnsureUsersAsync("CustomerSite", [logins[0], .. strangers, upn.ToUpperInvariant()]);
        Assert.Equal((2, first, second), (ids.Count, ids[logins[0]], ids[upn]));

        var defaulted = new ItMixed { Title = "defaulted" };
        context.Items.Add(defaulted, i => i.Title);
        var full = new ItMixed
        {
            Title = "full",
            Stage = "Closed",
            Link = new FieldUrlValue("https://contoso.com"),
            Boss = new FieldUserValue(ids[upn]),
            Crew = [second, first],
            Department = new FieldTaxonomyValue(sites.Terms!.Terms["Cloud"], "Cloud"),
            Colors = ["Reddish"],
            EngagementIds = [1, 2],
        };
        var other = new ItMixed { Title = "other", Stage = "Closed", Crew = [second], Colors = ["Red", "Dark Red"], EngagementIds = [2] };
        context.Items.AddRange([full, other]);
        await context.SaveChangesAsync();

        // A default is given only where the column is not sent: Rank is sent as empty for the two others.
        var read = (await context.Items.ToListAsync()).ToDictionary(i => i.Title!);
        Assert.Equal(("Planned", 7d, null), (read["defaulted"].Stage, read["defaulted"].Rank, read["full"].Rank));
        Assert.Equal(second, read["full"].Boss!.LookupId);

        // A person value is written back as it was read, an empty one too.
        foreach (var item in read.Values.Where(i => i.Title != "defaulted"))
        {
            item.Rank = 1;
        }

        context.Items.UpdateRange(read.Values);
        await context.SaveChangesAsync();
        var again = (await context.Items.ToListAsync()).ToDictionary(i => i.Title!);
        Assert.Equal((second, -1), (again["full"].Boss!.LookupId, again["other"].Boss!.LookupId));

        await FindsAsync(["full"], i => i.Link != null);
        await FindsAsync(["defaulted", "other"], i => i.Link == null);
        await FindsAsync(["full"], i => i.Department != null);
        await FindsAsync(["full"], i => i.Boss != null);
        await FindsAsync(["full", "other"], i => i.Crew!.Any());
        await FindsAsync(["defaulted"], i => i.Colors == null);
        await FindsAsync(["defaulted"], i => !i.EngagementIds!.Any());
        await FindsAsync(["full"], i => i.Crew!.Contains(first));
        await FindsAsync(["full", "other"], i => i.Crew!.Contains(second));
        await FindsAsync(["defaulted", "other"], i => !i.Crew!.Contains(first));
        await FindsAsync(["other"], i => i.Colors!.Contains("Red"));
        await FindsAsync(["defaulted", "full"], i => !i.Colors!.Contains("Red"));
        await FindsAsync(["full"], i => i.EngagementIds!.Contains(1));
        await FindsAsync(["other"], i => !i.EngagementIds!.Contains(1) && i.EngagementIds!.Contains(2));

        // One of some. In an Or, and of choices, SharePoint would answer an In wrongly without an error.
        int[] both = [1, 2], unknown = [98, 99];
        string[] reds = ["Reddish", "Dark Red"];
        await FindsAsync(["full", "other"], i => i.EngagementIds!.Any(id => both.Contains(id)));
        await FindsAsync([], i => i.EngagementIds!.Any(id => unknown.Contains(id)));
        await FindsAsync(["defaulted"], i => !i.EngagementIds!.Any(id => both.Contains(id)));
        await FindsAsync(["defaulted", "full"], i => i.EngagementIds!.Contains(1) || i.Title == "defaulted");
        await FindsAsync(["full", "other"], i => i.Colors!.Any(c => reds.Contains(c)));
        await FindsAsync(["defaulted"], i => !i.Colors!.Any(c => reds.Contains(c)));
        await FindsAsync(["full", "other"], i => i.Crew!.Any(who => who == first || who == second));
        await FindsAsync(["full"], i => i.Crew!.Any(who => who == first || who == second) && i.EngagementIds!.Contains(1) && i.Colors!.Contains("Reddish"));

        // An item that they lead to.
        await FindsAsync(["full", "other"], i => i.Engagements!.Any(e => e.Title == "Fabrikam setup"));
        await FindsAsync(["full"], i => i.Engagements!.Any(e => e.Title!.StartsWith("Contoso")) && i.Stage == "Closed");
        await FindsAsync(["defaulted"], i => !i.Engagements!.Any());

        async Task FindsAsync(string[] titles, System.Linq.Expressions.Expression<Func<ItMixed, bool>> filter) =>
            Assert.Equal(titles, (await context.Items.Where(filter).ToListAsync()).Select(i => i.Title).Order());
    }

    [TenantFact]
    public async Task A_managed_metadata_column_with_several_terms_is_told_from_an_empty_one()
    {
        await using var context = _tenant.Context<ItTopicalContext>();
        var all = await context.Items.ToListAsync();

        var filled = await context.Items.Where(i => i.Topics != null).ToListAsync();
        var empty = await context.Items.Where(i => i.Topics == null).ToListAsync();

        Assert.NotEmpty(filled);
        Assert.All(filled, i => Assert.NotEmpty(i.Topics!.Values));
        Assert.Equal(all.Count, filled.Count + empty.Count);
    }
}
