using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A machine, by its code, and the one repair of it.</summary>
public sealed class ItMachine
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public ItRepair? Repair { get; set; }
}

/// <summary>The repair of a machine, by the machine's code as somebody else writes it.</summary>
public sealed class ItRepair
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public ItMachine? Machine { get; set; }
}

public sealed class ItRepairsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItMachine> Machines { get; set; } = null!;
    public ListSet<ItRepair> Repairs { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItMachine>().ToList("Lists/ItMachines").InSiteRole("CustomerSite").HasOne(m => m.Repair).ViaKey(m => m.Code, r => r.Code);
        model.Entity<ItRepair>().ToList("Lists/ItRepairs").InSiteRole("CustomerSite").HasOne(r => r.Machine).ViaKey(r => r.Code, m => m.Code);
    }
}

/// <summary>
/// Logical Relationships whose text keys two Lists write differently, though SharePoint takes them for one. On Lists of their own on both customer Sites,
/// each of which leads to the other, so that SharePoint is asked by either way of writing for the other.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class TextKeyTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    /// <summary>Each code as the machine has it, and as the repair does.</summary>
    private static readonly (string? Machine, string? Repair)[] Codes = [("C-100", "C-100 "), ("Kærby", "Kaerby"), ("Straße 1", "STRASSE 1")];

    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItRepairsContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantTheory]
    [InlineData("English")]
    [InlineData("Danish")]
    public async Task What_equals_finds_by_a_text_key_In_finds_too_and_the_navigation_holds_it(string language)
    {
        var uri = language == "Danish" ? sites.Customer2 : sites.Customer1;
        using var site = await _tenant.PnPContextAsync(uri);
        var columns = new List<IField>();
        foreach (var title in new[] { "ItMachines", "ItRepairs" })
        {
            var list = await site.Web.Lists.AddAsync(title, ListTemplateType.GenericList);
            columns.Add(await list.Fields.AddTextAsync("Code", new FieldTextOptions()));
        }

        await using var context = _tenant.Context<ItRepairsContext>(bind => bind.BindSiteRole("CustomerSite", uri));
        await context.ValidateModelAsync();
        context.Machines.AddRange(Codes.Select(code => new ItMachine { Title = "a machine", Code = code.Machine }));
        context.Repairs.AddRange(Codes.Select(code => code.Repair).Concat(["C-200", null, "  "]).Select(code => new ItRepair { Title = "a repair", Code = code }));
        await context.SaveChangesAsync();
        await FindsAllAsync(context);

        // From an index, SharePoint may compare otherwise.
        foreach (var column in columns)
        {
            column.Indexed = true;
            await column.UpdateAsync();
        }

        await FindsAllAsync(context);

        // The two codes agree, so the repair is saved whole.
        var repair = await context.Repairs.Include(r => r.Machine).OrderBy(r => r.Id).FirstAsync();
        repair.Title = "done";
        context.Repairs.Update(repair);
        await context.SaveChangesAsync();

        var copy = new ItMachine { Title = "a copy", Code = "strasse 1 " };
        context.Machines.Add(copy);
        await context.SaveChangesAsync();
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Repairs.Include(r => r.Machine).ToListAsync());
        Assert.Contains($"and {copy.Id} both hold it", error.Message);
    }

    /// <summary>Checks that each machine and its repair are found by the code of the other, and that each code is given back as it was written.</summary>
    private static async Task FindsAllAsync(ItRepairsContext context)
    {
        foreach (var code in Codes.SelectMany(code => new[] { code.Machine, code.Repair }))
        {
            string?[] several = [code, "no such code"];
            var machine = Assert.Single(await context.Machines.Where(m => m.Code == code).ToListAsync());
            var repair = Assert.Single(await context.Repairs.Where(r => r.Code == code).ToListAsync());

            Assert.Equal(machine.Id, Assert.Single(await context.Machines.Where(m => several.Contains(m.Code)).ToListAsync()).Id);
            Assert.Equal(repair.Id, Assert.Single(await context.Repairs.Where(r => several.Contains(r.Code)).ToListAsync()).Id);
        }

        // The last three repairs are of no machine.
        var repairs = await context.Repairs.Include(r => r.Machine).OrderBy(r => r.Id).ToListAsync();
        var machines = await context.Machines.Include(m => m.Repair).OrderBy(m => m.Id).ToListAsync();
        var selected = await context.Repairs.Where(r => r.Machine!.Title == "a machine").Select(r => new { Of = r.Machine!.Code, r.Code }).ToListAsync();
        Assert.Equal(Codes, repairs.Take(3).Select(r => (r.Machine?.Code, r.Code)));
        Assert.Equal([null, null, null], repairs.Skip(3).Select(r => r.Machine));
        Assert.Equal(Codes, machines.Select(m => (m.Code, m.Repair?.Code)));
        Assert.Equal(Codes.Order(), selected.Select(r => (r.Of, r.Code)).Order());
    }
}
