using System.Linq.Expressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItChores, by a class whose properties cannot be null, as if every column had a value on every item.</summary>
public sealed class ItHastyChore
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public bool Done { get; set; }
    public double Amount { get; set; }
    public DateTime Due { get; set; }
    public DateOnly Day { get; set; }
    public ItStage Stage { get; set; }
    public int? AfterId { get; set; }
    public ItHastyChore? After { get; set; }
}

/// <summary>The same item, as the tool would write its class.</summary>
public sealed class ItChore
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public bool? Done { get; set; }
    public double? Amount { get; set; }
    public DateTime? Due { get; set; }
    public DateOnly? Day { get; set; }
    public ItStage? Stage { get; set; }
    public int? AfterId { get; set; }
    public ItChore? After { get; set; }
}

public sealed class ItChoresContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItChore> Chores { get; set; } = null!;
    public ListSet<ItHastyChore> Hasty { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItChore>().ToList("Lists/ItChores").InSiteRole("CustomerSite").HasOne(c => c.After).ViaLookup("After");
        model.Entity<ItHastyChore>().ToList("Lists/ItChores").InSiteRole("CustomerSite").HasOne(c => c.After).ViaLookup("After");
    }
}

/// <summary>A List that got its columns after its first item, one that is required among them, on customer Site 1.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class EmptyColumnTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItChoresContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task A_column_is_empty_on_the_items_from_before_it_and_a_condition_that_says_not_finds_them()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var list = await site.Web.Lists.AddAsync("ItChores", ListTemplateType.GenericList);
            await list.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "before" });
            await list.Fields.AddFieldAsXmlAsync("""<Field Type="Boolean" Name="Done" StaticName="Done" DisplayName="Done"><Default>0</Default></Field>""");
            await list.Fields.AddFieldAsXmlAsync("""<Field Type="Number" Name="Amount" StaticName="Amount" DisplayName="Amount" Required="TRUE" />""");
            await list.Fields.AddDateTimeAsync("Due", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateTime });
            await list.Fields.AddDateTimeAsync("Day", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateOnly });
            await list.Fields.AddChoiceAsync("Stage", new FieldChoiceOptions { Choices = ["Planned", "Active", "Closed"] });
            await list.Fields.AddLookupAsync("After", new FieldLookupOptions { LookupListId = list.Id, LookupFieldName = "Title" });
        }

        await using var context = _tenant.Context<ItChoresContext>();
        await context.ValidateModelAsync();
        var (due, day) = (new DateTime(2027, 3, 1, 12, 0, 0, DateTimeKind.Utc), new DateOnly(2027, 3, 1));
        var before = await context.Chores.SingleAsync();
        Assert.Equal((null, null, null, null, null), (before.Done, before.Amount, before.Due, before.Day, before.Stage));

        var early = new ItChore { Title = "early", Done = false, Amount = 5, Due = due, Day = day, Stage = ItStage.Planned, AfterId = before.Id };
        context.Chores.Add(early);
        await context.SaveChangesAsync();
        context.Chores.Add(new ItChore { Title = "late", Done = true, Amount = 10, Due = due.AddDays(7), Day = day.AddDays(7), Stage = ItStage.Closed, AfterId = early.Id });
        await context.SaveChangesAsync();

        await FindsAsync(c => !c.Done, "before", "early");
        await FindsAsync(c => c.Done == false, "before", "early");
        await FindsAsync(c => c.Done != true, "before", "early");
        await FindsAsync(c => c.Done, "late");
        await FindsAsync(c => c.Amount != 5, "before", "late");
        await FindsAsync(c => !(c.Amount < 10), "before", "late");
        await FindsAsync(c => c.Amount < 10, "early");
        await FindsAsync(c => c.Due != due, "before", "late");
        await FindsAsync(c => !(c.Due > due), "before", "early");
        await FindsAsync(c => c.Day != day, "before", "late");
        await FindsAsync(c => !(c.Day > day), "before", "early");
        await FindsAsync(c => c.Stage != ItStage.Planned, "before", "late");
        await FindsAsync(c => c.Stage == ItStage.Planned, "early");

        // Of the one it comes after: that is there and not done, or nobody has said so. The first comes after none.
        await FindsAsync(c => !c.After!.Done, "early", "late");
        await FindsAsync(c => c.After!.Done != true, "before", "early", "late");

        Assert.True(await context.Hasty.AnyAsync(c => !c.Done && c.Title == "before"));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Hasty.Where(c => !c.Done).ToListAsync());
        Assert.Contains("'ItHastyChore.Done'", error.Message);

        async Task FindsAsync(Expression<Func<ItHastyChore, bool>> condition, params string[] titles) =>
            Assert.Equal(titles, await context.Hasty.Where(condition).OrderBy(c => c.Title).Select(c => c.Title).ToListAsync());
    }
}
