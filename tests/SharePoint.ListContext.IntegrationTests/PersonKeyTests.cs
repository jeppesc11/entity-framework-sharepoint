using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>Somebody on the staff: their user account, and what the staff List knows of them.</summary>
public sealed class ItStaffer
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? AccountId { get; set; }
}

/// <summary>A user of the Site, from its own hidden user list, whose item ids are the user ids.</summary>
public sealed class ItSiteUser
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>A shift, worked by a user: related by the user id to the staff, and to the Site's users.</summary>
public sealed class ItShift
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? WorkerId { get; set; }
    public ItStaffer? Staffer { get; set; }
    public ItSiteUser? User { get; set; }
}

public sealed class ItShiftsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItShift> Shifts { get; set; } = null!;
    public ListSet<ItStaffer> Staff { get; set; } = null!;
    public ListSet<ItSiteUser> Users { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItSiteUser>().ToList("_catalogs/users").InSiteRole("CustomerSite");
        model.Entity<ItStaffer>().ToList("Lists/ItStaff").InSiteRole("CustomerSite").HasColumnName(s => s.AccountId, "Account");
        model.Entity<ItShift>().ToList("Lists/ItShifts").InSiteRole("CustomerSite").HasColumnName(s => s.WorkerId, "Worker")
            .HasOne(s => s.Staffer).ViaKey(s => s.WorkerId, s => s.AccountId)
            .HasOne(s => s.User).ViaKey(s => s.WorkerId, u => u.Id);
    }
}

/// <summary>A kind of paper, by the content type its papers have.</summary>
public sealed class ItPaperKind
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? TypeId { get; set; }
}

public sealed class ItPaper
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ContentTypeId { get; set; }
    public ItPaperKind? Kind { get; set; }
}

public sealed class ItPapersContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItPaper> Papers { get; set; } = null!;
    public ListSet<ItPaperKind> Kinds { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItPaperKind>().ToList("Lists/ItPaperKinds").InSiteRole("CustomerSite");
        model.Entity<ItPaper>().ToList("Lists/ItPapers").InSiteRole("CustomerSite")
            .HasOne(p => p.Kind).ViaKey(p => p.ContentTypeId, k => k.TypeId);
    }
}

/// <summary>
/// Logical Relationships whose key SharePoint does not compare like a number or a text: a Person column, compared by user id
/// only with <c>LookupId="TRUE"</c>, and a content type, for which it finds nothing with <c>In</c>. On Lists of their own on
/// customer Site 1.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class PersonKeyTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItShiftsContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1))
        .AddListContext<ItPapersContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Items_related_by_a_Person_column_are_included_and_filtered_on_by_user_id()
    {
        var (ann, bo) = (sites.Customer1People[0], sites.Customer1People[1]);
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var staff = await site.Web.Lists.AddAsync("ItStaff", ListTemplateType.GenericList);
            await staff.Fields.AddUserAsync("Account", new FieldUserOptions());
            var shifts = await site.Web.Lists.AddAsync("ItShifts", ListTemplateType.GenericList);
            await shifts.Fields.AddUserAsync("Worker", new FieldUserOptions());
        }

        await using var context = _tenant.Context<ItShiftsContext>();
        await context.ValidateModelAsync();

        // Their items have other ids than the users, so an item is never found by the wrong one of the two.
        context.Staff.AddRange([new() { Title = "vacant" }, new() { Title = "Bo", AccountId = bo }, new() { Title = "Ann", AccountId = ann }]);
        context.Shifts.AddRange([
            new() { Title = "early", WorkerId = ann }, new() { Title = "late", WorkerId = bo }, new() { Title = "night", WorkerId = ann }, new() { Title = "open" }]);
        await context.SaveChangesAsync();

        var shiftsRead = (await context.Shifts.Include(s => s.Staffer).Include(s => s.User).ToListAsync()).ToDictionary(s => s.Title!);
        Assert.Equal(("Ann", "Bo", "Ann", null), (
            shiftsRead["early"].Staffer?.Title, shiftsRead["late"].Staffer?.Title, shiftsRead["night"].Staffer?.Title, shiftsRead["open"].Staffer?.Title));
        Assert.Equal((ann, bo, ann, null), (
            shiftsRead["early"].User?.Id, shiftsRead["late"].User?.Id, shiftsRead["night"].User?.Id, shiftsRead["open"].User?.Id));

        // The walk's keys come from a Person column, one of them empty, and from the ids of the Site's users.
        Assert.Equal(["early", "night"], await TitlesAsync(context.Shifts.Where(s => s.Staffer!.Title == "Ann")));
        Assert.Equal(["early", "late", "night"], await TitlesAsync(context.Shifts.Where(s => s.Staffer!.Id > 0)));
        Assert.Equal(["late"], await TitlesAsync(context.Shifts.Where(s => s.User!.Id == bo)));

        static async Task<IEnumerable<string?>> TitlesAsync(IListQueryable<ItShift> query) => (await query.ToListAsync()).Select(s => s.Title).Order();
    }

    [TenantFact]
    public async Task Items_related_by_their_content_type_are_included_and_filtered_on()
    {
        string contract, item;
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            const string siteContract = "0x0100B1C2D3E4F5061728394A5B6C7D8E9FA0";
            await site.Web.ContentTypes.AddAsync(siteContract, "ItContract", "", "ListContext integration");
            var kinds = await site.Web.Lists.AddAsync("ItPaperKinds", ListTemplateType.GenericList);
            await kinds.Fields.AddTextAsync("TypeId", new FieldTextOptions());
            var papers = await site.Web.Lists.AddAsync("ItPapers", ListTemplateType.GenericList);
            papers.ContentTypesEnabled = true;
            await papers.UpdateAsync();
            await papers.ContentTypes.AddAvailableContentTypeAsync(siteContract);
            var types = (await site.Web.Lists.GetByTitleAsync("ItPapers", l => l.ContentTypes.QueryProperties(c => c.StringId, c => c.Name))).ContentTypes.AsRequested().ToList();
            contract = types.Single(c => c.Name == "ItContract").StringId;
            item = types.Single(c => c.Name == "Item").StringId;
        }

        await using var context = _tenant.Context<ItPapersContext>();
        await context.ValidateModelAsync();
        context.Kinds.AddRange([new() { Title = "Contract", TypeId = contract }, new() { Title = "Anything", TypeId = item }]);
        context.Papers.AddRange([new() { Title = "lease", ContentTypeId = contract }, new() { Title = "note" }]);
        await context.SaveChangesAsync();

        var read = await context.Papers.Include(p => p.Kind).OrderBy(p => p.Id).ToListAsync();
        Assert.Equal(["Contract", "Anything"], read.Select(p => p.Kind?.Title));

        // One key, and two.
        Assert.Equal(["lease"], (await context.Papers.Where(p => p.Kind!.Title == "Contract").ToListAsync()).Select(p => p.Title));
        Assert.Equal(["lease", "note"], (await context.Papers.Where(p => p.Kind!.Id > 0).ToListAsync()).Select(p => p.Title).Order());
    }
}
