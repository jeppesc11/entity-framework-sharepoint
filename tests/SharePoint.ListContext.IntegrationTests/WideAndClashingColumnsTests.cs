using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItWidePeople: ten lookups, two Person columns, a multi-person column, and who made and changed it.</summary>
public sealed class ItWide
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IFieldLookupValue? Link1 { get; set; }
    public IFieldLookupValue? Link2 { get; set; }
    public IFieldLookupValue? Link3 { get; set; }
    public IFieldLookupValue? Link4 { get; set; }
    public IFieldLookupValue? Link5 { get; set; }
    public IFieldLookupValue? Link6 { get; set; }
    public IFieldLookupValue? Link7 { get; set; }
    public IFieldLookupValue? Link8 { get; set; }
    public IFieldLookupValue? Link9 { get; set; }
    public IFieldLookupValue? Link10 { get; set; }
    public int? Person1 { get; set; }
    public int? Person2 { get; set; }

    /// <summary>The same person, with the name.</summary>
    public IFieldUserValue? Person2Named { get; set; }
    public IReadOnlyList<int>? Crew { get; set; }
    public int? Author { get; set; }
    public int? Editor { get; set; }
}

public sealed class ItWideContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItWide> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItWide>().ToList("Lists/ItWidePeople").InSiteRole("CustomerSite").HasColumnName(i => i.Person2Named, "Person2");
}

/// <summary>An item of ItClash, whose lookup Owner and Number OwnerId SharePoint's REST API has one name for.</summary>
public sealed class ItClash
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? OwnerRef { get; set; }
    public ItTypedEngagement? Owner { get; set; }
    public double? OwnerId { get; set; }
}

public class ItClashContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItClash> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTypedEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite");
        model.Entity<ItClash>()
            .ToList("Lists/ItClash")
            .InSiteRole("CustomerSite")
            .HasColumnName(c => c.OwnerId, "OwnerId")
            .HasOne(c => c.Owner).ViaLookup("Owner", c => c.OwnerRef);
    }
}

/// <summary>The same model with Owner marked as only read.</summary>
public sealed class ItReadClashContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItClash> Items { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTypedEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite");
        model.Entity<ItClash>()
            .ToList("Lists/ItClash")
            .InSiteRole("CustomerSite")
            .HasColumnName(c => c.OwnerId, "OwnerId")
            .HasOne(c => c.Owner).ViaLookup("Owner", c => c.OwnerRef)
            .HasReadOnlyColumn(c => c.OwnerRef);
    }
}

/// <summary>User ids past the lookup column threshold, and a lookup next to a column named like its id.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class WideAndClashingColumnsTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItWideContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItClashContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItReadClashContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Ten_lookups_and_five_Person_columns_are_all_read_in_one_request()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var engagements = (await site.Web.Lists.GetByTitleAsync("ItEngagements", l => l.Id)).Id;
            var list = await site.Web.Lists.AddAsync("ItWidePeople", ListTemplateType.GenericList);
            for (var i = 1; i <= 10; i++)
            {
                await list.Fields.AddLookupAsync($"Link{i}", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
            }

            await list.Fields.AddUserAsync("Person1", new FieldUserOptions());
            await list.Fields.AddUserAsync("Person2", new FieldUserOptions());
            await list.Fields.AddUserMultiAsync("Crew", new FieldUserOptions());
            var values = Enumerable.Range(1, 10).ToDictionary(i => $"Link{i}", i => (object)new FieldLookupValue(1 + i % 4));
            values["Title"] = "wide";
            await list.Items.AddAsync(values);
        }

        var (first, second) = (sites.Customer1People[0], sites.Customer1People[1]);
        await using var context = _tenant.Context<ItWideContext>();
        await context.ValidateModelAsync();
        var plan = await context.Items.ToQueryPlanAsync();
        output.WriteLine(plan.ToString());
        Assert.Contains("would look up as many as 15 columns for the step, more than its limit of 12, so Person1, Author, Editor are read by id", plan.ToString());
        Assert.Equal(1, plan.ExpectedRequests);
        var item = await context.Items.SingleAsync();
        (item.Person1, item.Person2, item.Crew) = (first, second, [second, first]);
        context.Items.Update(item, i => new { i.Person1, i.Person2, i.Crew });
        await context.SaveChangesAsync();

        var read = (await context.Items.FindAsync(item.Id))!;

        Assert.Equal((first, second), (read.Person1, read.Person2));
        Assert.Equal(second, read.Person2Named!.LookupId);
        Assert.Matches("[A-Za-z]", read.Person2Named.LookupValue); // The name, and not the id in its place.
        Assert.Equal([second, first], read.Crew);
        Assert.True(read.Author > 0 && read.Editor > 0);
        Assert.Equal([2, 3, 4, 1, 2, 3, 4, 1, 2, 3], new[] { read.Link1, read.Link2, read.Link3, read.Link4, read.Link5, read.Link6, read.Link7, read.Link8, read.Link9, read.Link10 }.Select(l => l!.LookupId));
        Assert.Equal(read.Id, (await context.Items.SingleAsync(i => i.Person2 == second)).Id);
    }

    [TenantFact]
    public async Task A_lookup_next_to_a_column_named_like_its_id_is_refused_when_written_and_read_all_the_same()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var engagements = (await site.Web.Lists.GetByTitleAsync("ItEngagements", l => l.Id)).Id;
            var list = await site.Web.Lists.AddAsync("ItClash", ListTemplateType.GenericList);
            await list.Fields.AddLookupAsync("Owner", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
            await list.Fields.AddNumberAsync("OwnerId", new FieldNumberOptions());
            await list.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "a", ["Owner"] = new FieldLookupValue(1), ["OwnerId"] = 2 });
        }

        await using var context = _tenant.Context<ItClashContext>();
        Assert.Contains("calls it 'OwnerId'", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync())).Message);
        var item = await context.Items.Include(i => i.Owner).SingleAsync();
        Assert.Equal((1, "Contoso audit", 2d), (item.OwnerRef, item.Owner!.Title, item.OwnerId));

        item.OwnerId = 3;
        context.Items.Update(item, i => i.OwnerId!);
        await context.SaveChangesAsync();
        context.Items.Update(item, i => i.OwnerRef!);
        Assert.Contains("SharePoint would write that one instead", (await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync())).Message);

        await using var reading = _tenant.Context<ItReadClashContext>();
        await reading.ValidateModelAsync();
        var again = await reading.Items.Select(i => new { Owner = i.OwnerRef, i.OwnerId }).SingleAsync();
        Assert.Equal((1, 3d), (again.Owner, again.OwnerId));
        reading.Items.Add(new ItClash { Title = "b", OwnerId = 4 });
        Assert.Equal(1, await reading.SaveChangesAsync());
    }
}
