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
/// Which texts SharePoint takes for one, on an English and on a Danish Site, and that a Logical Relationship leads where SharePoint says. On Lists of their own
/// on both customer Sites, each of which leads to the other, so that SharePoint is asked by either way of writing for the other.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class TextKeyTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    /// <summary>Codes as the machine has them, and as the repair does, that either Site takes for one.</summary>
    private static readonly (string Machine, string Repair)[] One =
    [
        ("C-100", "C-100 "), ("Straße 1", "STRASSE 1"), ("Cœur", "Coeur"), ("ﬁn", "fin"), ("ĳs", "ijs"), ("ΟΔΟΣ", "οδος"), ("K\u00E1", "Ka\u0301"),
    ];

    /// <summary>Codes that both of them tell apart.</summary>
    private static readonly (string Machine, string Repair)[] Two =
    [
        ("Ålborg", "Aalborg"), ("Bølge", "Boelge"), ("Møre", "Möre"), ("Ørsted", "Orsted"), ("Þor", "Thor"), ("naïve", "naive"), ("Müller", "Muller"),
        ("Grün", "Gruen"), ("Äsch", "Æsch"), ("résumé", "resume"), ("co-op", "coop"), ("①", "1"), ("ŋa", "na"), ("đa", "da"), ("ıa", "ia"), ("İb", "ib"),
        ("space\u00A0", "space"), ("tab\t", "tab"), (" C-300", "C-300"),
    ];

    private static readonly (string Machine, string Repair)[] OneToEnglish = [("Kærby", "Kaerby")];

    private static readonly (string Machine, string Repair)[] OneToDanish = [("２ x", "2 x"), ("H²O", "H2O")];

    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItRepairsContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantTheory]
    [InlineData("English")]
    [InlineData("Danish")]
    public async Task What_equals_finds_by_a_text_key_In_finds_too_and_the_navigation_holds_it(string language)
    {
        var uri = language == "Danish" ? sites.Customer2 : sites.Customer1;
        var (ofThis, ofTheOther) = language == "Danish" ? (OneToDanish, OneToEnglish) : (OneToEnglish, OneToDanish);
        (string Machine, string Repair, bool AreOne)[] codes =
        [
            .. One.Concat(ofThis).Select(code => (code.Machine, code.Repair, true)),
            .. Two.Concat(ofTheOther).Select(code => (code.Machine, code.Repair, false)),
        ];
        using var site = await _tenant.PnPContextAsync(uri);
        var columns = new List<IField>();
        foreach (var title in new[] { "ItMachines", "ItRepairs" })
        {
            var list = await site.Web.Lists.AddAsync(title, ListTemplateType.GenericList);
            columns.Add(await list.Fields.AddTextAsync("Code", new FieldTextOptions()));
        }

        await using var context = _tenant.Context<ItRepairsContext>(bind => bind.BindSiteRole("CustomerSite", uri));
        await context.ValidateModelAsync();
        context.Machines.AddRange(codes.Select(code => new ItMachine { Title = "a machine", Code = code.Machine }));
        context.Repairs.AddRange(codes.Select(code => code.Repair).Concat(["C-200", null, "  "]).Select(code => new ItRepair { Title = "a repair", Code = code }));
        await context.SaveChangesAsync();
        await FindsAllAsync(context, codes);

        // From an index, SharePoint may compare otherwise.
        foreach (var column in columns)
        {
            column.Indexed = true;
            await column.UpdateAsync();
        }

        await FindsAllAsync(context, codes);

        // The codes that SharePoint takes for one agree, so the repairs are saved whole.
        var repaired = (await context.Repairs.Include(r => r.Machine).ToListAsync()).Where(r => r.Machine is not null).ToList();
        Assert.Equal(codes.Count(code => code.AreOne), repaired.Count);
        repaired.ForEach(repair => repair.Title = "done");
        context.Repairs.UpdateRange(repaired);
        await context.SaveChangesAsync();

        // Now a query reads both ways to write each code, and there is a machine for one of them.
        var written = codes.Select(code => new ItRepair { Title = "written alike", Code = code.Machine }).ToList();
        context.Repairs.AddRange(written);
        await context.SaveChangesAsync();
        var both = await context.Repairs.Include(r => r.Machine).OrderBy(r => r.Id).ToListAsync();
        Assert.Equal(codes.Select(code => code.AreOne ? code.Machine : null), both.Take(codes.Length).Select(r => r.Machine?.Code));
        Assert.Equal(codes.Select(code => code.Machine), both.TakeLast(codes.Length).Select(r => r.Machine?.Code));

        // And then one for each, which is no duplicate, whatever SharePoint takes for one, unless they differ in case or in spaces at the end alone.
        context.Machines.AddRange(codes.Where(code => !IsDuplicate(code)).Select(code => new ItMachine { Title = "written alike", Code = code.Repair }));
        await context.SaveChangesAsync();
        var each = await context.Repairs.Include(r => r.Machine).OrderBy(r => r.Id).Take(codes.Length).ToListAsync();
        Assert.Equal(codes.Select(code => IsDuplicate(code) ? code.Machine : code.Repair), each.Select(r => r.Machine?.Code));

        var copy = new ItMachine { Title = "a copy", Code = "strasse 1 " };
        context.Machines.Add(copy);
        await context.SaveChangesAsync();
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Repairs.Include(r => r.Machine).ToListAsync());
        Assert.Contains($"and {copy.Id} both hold it", error.Message);

        static bool IsDuplicate((string Machine, string Repair, bool AreOne) code) =>
            string.Equals(code.Machine.TrimEnd(' '), code.Repair.TrimEnd(' '), StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Checks that each machine and its repair are found by the code of the other, if SharePoint takes the two for one, and that each code is given back as it
    /// was written.
    /// </summary>
    private static async Task FindsAllAsync(ItRepairsContext context, IReadOnlyList<(string Machine, string Repair, bool AreOne)> codes)
    {
        foreach (var (ofMachine, ofRepair, areOne) in codes)
        {
            string?[] machine = [ofMachine, "no such code"], repair = [ofRepair, "no such code"];
            string?[] expectedMachines = areOne ? [ofMachine] : [], expectedRepairs = areOne ? [ofRepair] : [];

            Assert.Equal(expectedMachines, (await context.Machines.Where(m => m.Code == ofRepair).ToListAsync()).Select(m => m.Code));
            Assert.Equal(expectedMachines, (await context.Machines.Where(m => repair.Contains(m.Code)).ToListAsync()).Select(m => m.Code));
            Assert.Equal(expectedRepairs, (await context.Repairs.Where(r => r.Code == ofMachine).ToListAsync()).Select(r => r.Code));
            Assert.Equal(expectedRepairs, (await context.Repairs.Where(r => machine.Contains(r.Code)).ToListAsync()).Select(r => r.Code));
        }

        // The last three repairs are of no machine.
        var repairs = await context.Repairs.Include(r => r.Machine).OrderBy(r => r.Id).ToListAsync();
        var machines = await context.Machines.Include(m => m.Repair).OrderBy(m => m.Id).ToListAsync();
        var selected = await context.Repairs.Where(r => r.Machine!.Title == "a machine").Select(r => new { r.Id, r.Machine!.Code }).ToListAsync();
        Assert.Equal(codes.Select(code => (code.AreOne ? code.Machine : null, (string?)code.Repair)), repairs.SkipLast(3).Select(r => (r.Machine?.Code, r.Code)));
        Assert.Equal([null, null, null], repairs.TakeLast(3).Select(r => r.Machine));
        Assert.Equal(codes.Select(code => ((string?)code.Machine, code.AreOne ? code.Repair : null)), machines.Select(m => (m.Code, m.Repair?.Code)));
        Assert.Equal(codes.Where(code => code.AreOne).Select(code => code.Machine), selected.OrderBy(r => r.Id).Select(r => r.Code));
    }
}
