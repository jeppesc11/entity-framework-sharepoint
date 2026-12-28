using System.Xml.Linq;
using PnP.Core.Admin.Model.SharePoint;
using PnP.Core.Model.Security;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A client on the hub Site, identified across Sites by its client number.</summary>
public sealed class ItClient
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ClientNumber { get; set; }
    public double? Revenue { get; set; }
}

/// <summary>An engagement on a customer Site, pointing at its hub client by client number: a Logical Relationship.</summary>
public sealed class ItEngagement
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ClientNumber { get; set; }
    public ItClient? Client { get; set; }

    /// <summary>The item's Item Version, mapped with HasVersion.</summary>
    public int? Version { get; set; }
}

/// <summary>A task on a customer Site, pointing at an engagement on the same Site through a lookup column.</summary>
public sealed class ItTask
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? EngagementId { get; set; }
    public ItEngagement? Engagement { get; set; }
}

public sealed class CrossSiteContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItClient> Clients { get; set; } = null!;
    public ListSet<ItEngagement> Engagements { get; set; } = null!;
    public ListSet<ItTask> Tasks { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItClient>().ToList("Lists/ItClients").InSiteRole("Hub");
        model.Entity<ItEngagement>()
            .ToList("Lists/ItEngagements")
            .InSiteRole("CustomerSite")
            .HasVersion(e => e.Version)
            .HasOne(e => e.Client).ViaKey(e => e.ClientNumber, c => c.ClientNumber);
        model.Entity<ItTask>()
            .ToList("Lists/ItTasks")
            .InSiteRole("CustomerSite")
            .HasOne(t => t.Engagement).ViaLookup("itEngagement");
    }
}

/// <summary>A note on the hub Site, written by the tests: Text and Number columns, its code unique in the List.</summary>
public sealed class ItNote
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public double? Amount { get; set; }
}

/// <summary>Writes to the hub's ItNotes, a List no read test depends on.</summary>
public sealed class ItNotesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItNote> Notes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItNote>().ToList("Lists/ItNotes").InSiteRole("Hub");
}

/// <summary>A note of the hub's ItNotes carrying its Item Version, so it can be read in one List Context and saved in another.</summary>
public sealed class ItVersionedNote
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public double? Amount { get; set; }
    public int? Version { get; set; }
}

public sealed class ItVersionedNotesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItVersionedNote> Notes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItVersionedNote>().ToList("Lists/ItNotes").InSiteRole("Hub").HasVersion(n => n.Version);
}

/// <summary>A note on a customer Site, saved in the same unit of work as the hub's <see cref="ItNote"/>s.</summary>
public sealed class ItCustomerNote
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
    public double? Amount { get; set; }
}

/// <summary>Writes to the ItNotes of the hub and of a customer Site in one unit of work.</summary>
public sealed class ItNotesAcrossSitesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItNote> HubNotes { get; set; } = null!;
    public ListSet<ItCustomerNote> CustomerNotes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItNote>().ToList("Lists/ItNotes").InSiteRole("Hub");
        model.Entity<ItCustomerNote>().ToList("Lists/ItNotes").InSiteRole("CustomerSite");
    }
}

/// <summary>A ticket on the hub Site, whose Reference column is required: a rule SharePoint's REST API does not enforce, so the library does.</summary>
public sealed class ItTicket
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Reference { get; set; }
}

/// <summary>Writes to the hub's ItTickets, a List no read test depends on.</summary>
public sealed class ItTicketsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItTicket> Tickets { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItTicket>().ToList("Lists/ItTickets").InSiteRole("Hub");
}

/// <summary>The tickets as a class that was scaffolded before they had their required Reference has them.</summary>
public sealed class ItTicketsBeforeReferenceContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItTicket> Tickets { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItTicket>().ToList("Lists/ItTickets").InSiteRole("Hub").Ignore(t => t.Reference);
}

public enum ItStage
{
    Planned,
    Active,
    Closed,
}

/// <summary>An item of a customer Site's ItTyped: a column of every type the library writes.</summary>
public sealed class ItTypedItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Body { get; set; }
    public double? Amount { get; set; }
    public decimal? Price { get; set; }
    public int? Quantity { get; set; }
    public bool? Done { get; set; }
    public DateTime? Due { get; set; }
    public ItStage? Stage { get; set; }
    public IReadOnlyList<string>? Tags { get; set; }
    public int? EngagementId { get; set; }
    public ItTypedEngagement? Engagement { get; set; }
    public IReadOnlyList<int>? EngagementIds { get; set; }
    public IReadOnlyList<ItTypedEngagement>? Engagements { get; set; }
    public int? Version { get; set; }
}

/// <summary>An engagement of a customer Site, as ItTyped's lookups point at it.</summary>
public sealed class ItTypedEngagement
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>An item of ItTyped with its Choice column read and written as text and its Integer column as a double.</summary>
public sealed class ItLooseTypedItem
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Stage { get; set; }
    public double? Quantity { get; set; }
}

/// <summary>Writes every column type to a customer Site's ItTyped.</summary>
public sealed class ItTypedContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItTypedItem> Items { get; set; } = null!;
    public ListSet<ItLooseTypedItem> LooseItems { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTypedEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite");
        model.Entity<ItTypedItem>()
            .ToList("Lists/ItTyped")
            .InSiteRole("CustomerSite")
            .HasVersion(t => t.Version)
            .HasOne(t => t.Engagement).ViaLookup("itEngagement", t => t.EngagementId)
            .HasMany(t => t.Engagements).ViaLookup("itEngagements", t => t.EngagementIds);
        model.Entity<ItLooseTypedItem>().ToList("Lists/ItTyped").InSiteRole("CustomerSite");
    }
}

/// <summary>
/// The test classes that use the <see cref="CrossSites"/>: they share one instance, since each instance deletes every
/// Site an earlier run left behind when it starts, which would include the Sites of another instance.
/// </summary>
[CollectionDefinition(Name)]
public sealed class CrossSitesCollection : ICollectionFixture<CrossSites>
{
    public const string Name = "Sites provisioned per run";
}

/// <summary>
/// A hub Site and two customer Sites, provisioned for one test run and deleted after it, recycle bin included. Their URLs
/// start with <see cref="Prefix"/>, which nothing else on the tenant uses; Sites with it left by a run that ended before
/// deleting them are deleted first. Nothing is provisioned unless the tenant tests run.
/// </summary>
/// <remarks>
/// The hub holds ItClients (C-001 Contoso 1,500; C-002 Fabrikam 250; C-003 Northwind 98,000.5), and an empty ItNotes for
/// the tests that write (Title, Code unique, Amount), as customer Site 1 does too, and an empty ItPeople (Title, a Person
/// column Owner and a multi-person column Reviewers) for the tests that write people, by the ids in <see cref="People"/>,
/// and an empty ItTickets (Title, a required Text column Reference) for the tests that leave a required column empty.
/// Customer Site 1 holds engagements for C-001, C-002, an unknown C-999 and none, and a task on each of the first three
/// plus one without an engagement; customer Site 2 engagements for C-003 and C-001, and one task. On each customer Site the second engagement
/// was edited twice after it was added, so its Item Version is 3; every other item's is 1. Each customer Site also holds an
/// empty ItTyped, with a column of every type the library writes. Customer Site 2 is Danish (locale 1030, a decimal comma)
/// in Auckland's time zone; the others are English (United States). Customer Site 1 also holds an empty ItTagged (a
/// Hyperlink and two managed metadata columns) on a term set of its site collection term group (<see cref="Terms"/>),
/// which is deleted before the Sites, and swept like them when an earlier run left it behind. For the scaffolding it holds
/// "It orders", with a space in its URL and one item; "It names", whose column names are hard to turn into C#; ItColumns, with
/// a column of every type and one item; and ItPhases and ItStrays, whose lookups point at Lists that can be scaffolded with
/// them, and that cannot.
/// </remarks>
public sealed class CrossSites : IAsyncLifetime
{
    public const string Prefix = "listcontext-it-";

    /// <summary>The display name of a column of "It names": code, were it not escaped.</summary>
    public const string HostileColumn = "</summary> */ public class X { } \"{x}\"";

    private readonly HashSet<Uri> _sites = [];
    private Tenant? _tenant;

    /// <summary>Who owns the Sites: creating one with application permissions needs an owner.</summary>
    private string _owner = "";

    public Uri Hub { get; private set; } = null!;
    public Uri Customer1 { get; private set; } = null!;
    public Uri Customer2 { get; private set; } = null!;

    /// <summary>The ids on the hub of two real users of the tenant (users of the anchor Site), for Person columns.</summary>
    public IReadOnlyList<int> People { get; private set; } = [];

    /// <summary>The ids on customer Site 1 of the same two users: a user's id is the Site's own.</summary>
    public IReadOnlyList<int> Customer1People { get; private set; } = [];

    /// <summary>
    /// The term set of customer Site 1's managed metadata columns, in that Site's site collection term group: the terms
    /// Cloud, AI and R&amp;D (which the term store keeps as R＆D, with a full-width ampersand).
    /// </summary>
    public SiteTermGroup? Terms { get; private set; }

    public async Task InitializeAsync()
    {
        if (Environment.GetEnvironmentVariable(TenantFactAttribute.Variable) != "1")
        {
            return;
        }

        _tenant = new Tenant(output: null);
        var anchor = new Uri(_tenant.Configuration["ProjectCharlie:SiteRoles:Project"]!);
        var run = Guid.NewGuid().ToString("N")[..8];
        Hub = SiteUrl(anchor, $"{Prefix}{run}-hub");
        Customer1 = SiteUrl(anchor, $"{Prefix}{run}-c1");
        Customer2 = SiteUrl(anchor, $"{Prefix}{run}-c2");
        try
        {
            using (var admin = await _tenant.PnPContextAsync(anchor))
            {
                var manager = admin.GetSiteCollectionManager();
                foreach (var leftover in (await manager.GetSiteCollectionsAsync(ignoreUserIsSharePointAdmin: true)).Where(s => IsOurs(anchor, s.Url)))
                {
                    // The tenant's list of Sites lags: it still lists a Site for a while after it is deleted, and
                    // deleting it again fails with 404.
                    if (await manager.SiteExistsAsync(leftover.Url))
                    {
                        await manager.DeleteSiteCollectionAsync(leftover.Url);
                    }
                }

                // The site collection term group of a run's customer Site 1 outlives the Site: delete those an earlier run
                // left behind (named after their Sites, so after the prefix).
                foreach (var (group, _) in await SiteTermGroup.FindGroupsAsync(admin, SiteTermGroup.SiteCollectionGroupName(SiteUrl(anchor, Prefix))))
                {
                    await SiteTermGroup.DeleteGroupAsync(admin, group);
                }

                // Creating a Site with application permissions needs an owner: the anchor Site's own administrator.
                _owner = (await manager.GetSiteCollectionAdminsAsync(anchor))
                    .First(a => a.LoginName.Contains("membership", StringComparison.OrdinalIgnoreCase)).LoginName;
                foreach (var site in new[] { Hub, Customer1, Customer2 })
                {
                    await CreateAsync(manager, site);
                }
            }

            await ProvisionHubAsync(anchor);
            await ProvisionCustomerSiteAsync(Customer1,
                [("Contoso audit", "C-001"), ("Fabrikam setup", "C-002"), ("Orphan", "C-999"), ("No client", null)],
                [("Plan audit", 1), ("Install", 2), ("Chase", 3), ("Unassigned", null)]);
            await ProvisionCustomerSiteAsync(Customer2,
                [("Northwind rollout", "C-003"), ("Contoso support", "C-001")],
                [("Roll out", 1)]);
            using (var customer = await _tenant.PnPContextAsync(Customer1))
            {
                await AddNotesListAsync(customer);
                Terms = await SiteTermGroup.CreateAsync(customer, "ItDepartments", ["Cloud", "AI", "R&D"]);
                await AddTaggedListAsync(customer, Terms);
                await AddOrdersListAsync(customer);
                await AddNamesListAsync(customer);
                Customer1People = await RealUsersAsync(anchor, customer);
                await AddColumnsListAsync(customer, Terms, Customer1People);
                using var hub = await _tenant.PnPContextAsync(Hub);
                await AddLookupListsAsync(customer, (await hub.Web.Lists.GetByTitleAsync("ItClients", l => l.Id)).Id);
            }
        }
        catch
        {
            await DisposeAsync();
            throw;
        }
    }

    public async Task DisposeAsync()
    {
        if (_tenant is null)
        {
            return;
        }

        if (Terms is { } terms && _sites.Contains(Customer1))
        {
            try
            {
                using var customer = await _tenant.PnPContextAsync(Customer1);
                await SiteTermGroup.DeleteGroupAsync(customer, terms.GroupId);
            }
            catch (Exception error) when (error is InvalidOperationException or HttpRequestException)
            {
                // The Sites are deleted all the same; the next run deletes the term group, which is named after its Site.
            }

            Terms = null;
        }

        if (_sites.Count > 0)
        {
            using var admin = await _tenant.PnPContextAsync(new Uri(_tenant.Configuration["ProjectCharlie:SiteRoles:Project"]!));
            var manager = admin.GetSiteCollectionManager();
            foreach (var site in _sites)
            {
                if (await manager.SiteExistsAsync(site))
                {
                    await manager.DeleteSiteCollectionAsync(site);
                }
            }

            _sites.Clear();
        }

        await _tenant.DisposeAsync();
        _tenant = null;
    }

    /// <summary>Makes one more Site for the run, <c>/sites/listcontext-it-&lt;run&gt;-&lt;name&gt;</c>, which is deleted with the others.</summary>
    public async Task<Uri> MakeSiteAsync(string name)
    {
        var site = new Uri(Hub.ToString().Replace("-hub", $"-{name}", StringComparison.Ordinal));
        using var admin = await AdminAsync();
        await CreateAsync(admin.GetSiteCollectionManager(), site);
        return site;
    }

    /// <summary>Deletes a Site that <see cref="MakeSiteAsync"/> made, recycle bin included, so that it can be made again.</summary>
    public async Task DeleteSiteAsync(Uri site)
    {
        using var admin = await AdminAsync();
        await admin.GetSiteCollectionManager().DeleteSiteCollectionAsync(site);
    }

    private Task<PnPContext> AdminAsync() => _tenant!.PnPContextAsync(new Uri(_tenant.Configuration["ProjectCharlie:SiteRoles:Project"]!));

    private async Task CreateAsync(ISiteCollectionManager manager, Uri site)
    {
        _sites.Add(site);

        // Customer Site 2 is in another locale and time zone than the others: Danish (a decimal comma) and
        // Auckland (UTC+13 in December, so a time near midnight UTC is on another day there).
        var options = new CommunicationSiteOptions(site, $"ListContext integration {site.Segments[^1]}") { Owner = _owner, Language = Language.English };
        if (site == Customer2)
        {
            options.Language = Language.Danish;
            options.TimeZone = PnP.Core.Admin.Model.SharePoint.TimeZone.UTCPLUS1200_AUCKLAND_WELLINGTON;
        }

        using var created = await manager.CreateSiteCollectionAsync(options);
    }

    private async Task ProvisionHubAsync(Uri anchor)
    {
        using var hub = await _tenant!.PnPContextAsync(Hub);
        var clients = await AddListAsync(hub, "ItClients");
        await clients.Fields.AddTextAsync("ClientNumber", new FieldTextOptions());
        await clients.Fields.AddNumberAsync("Revenue", new FieldNumberOptions());
        foreach (var (title, number, revenue) in new[] { ("Contoso", "C-001", 1500.0), ("Fabrikam", "C-002", 250.0), ("Northwind", "C-003", 98000.5) })
        {
            await clients.Items.AddAsync(new Dictionary<string, object> { ["Title"] = title, ["ClientNumber"] = number, ["Revenue"] = revenue });
        }

        await AddNotesListAsync(hub);

        // Empty, for the tests that leave a required column empty.
        var tickets = await AddListAsync(hub, "ItTickets");
        await tickets.Fields.AddTextAsync("Reference", new FieldTextOptions { Required = true });

        // Empty, for the tests that write people: one person and several, by the ids of two real users.
        var people = await AddListAsync(hub, "ItPeople");
        await people.Fields.AddUserAsync("Owner", new FieldUserOptions());
        await people.Fields.AddUserMultiAsync("Reviewers", new FieldUserOptions());
        People = await RealUsersAsync(anchor, hub);
    }

    /// <summary>An empty ItNotes, for the tests that write. A unique Code gives SharePoint a rule of its own to refuse an Add for.</summary>
    private static async Task AddNotesListAsync(PnPContext site)
    {
        var notes = await AddListAsync(site, "ItNotes");
        var code = await notes.Fields.AddTextAsync("Code", new FieldTextOptions());
        code.Indexed = true;
        code.EnforceUniqueValues = true;
        await code.UpdateAsync();
        await notes.Fields.AddNumberAsync("Amount", new FieldNumberOptions());
    }

    /// <summary>Two real users of the anchor Site, ensured on <paramref name="site"/>: their ids there.</summary>
    private async Task<IReadOnlyList<int>> RealUsersAsync(Uri anchor, PnPContext site)
    {
        using var source = await _tenant!.PnPContextAsync(anchor);
        await source.Web.SiteUsers.LoadAsync();
        var names = source.Web.SiteUsers.AsRequested()
            .Where(u => u.PrincipalType == PnP.Core.Model.Security.PrincipalType.User &&
                        u.LoginName.StartsWith("i:0#.f|membership|", StringComparison.OrdinalIgnoreCase))
            .Select(u => u.LoginName)
            .Take(2)
            .ToList();
        if (names.Count < 2)
        {
            throw new InvalidOperationException($"Site {anchor} has {names.Count} real users; the Person column tests need two.");
        }

        var ids = new List<int>();
        foreach (var name in names)
        {
            ids.Add((await site.Web.EnsureUserAsync(name)).Id);
        }

        return ids;
    }

    private async Task ProvisionCustomerSiteAsync(Uri site, (string Title, string? ClientNumber)[] engagements, (string Title, int? Engagement)[] tasks)
    {
        using var context = await _tenant!.PnPContextAsync(site);
        var engagementList = await AddListAsync(context, "ItEngagements");
        await engagementList.Fields.AddTextAsync("ClientNumber", new FieldTextOptions());
        var ids = new List<int>();
        foreach (var (title, clientNumber) in engagements)
        {
            var values = new Dictionary<string, object> { ["Title"] = title };
            if (clientNumber is not null)
            {
                values["ClientNumber"] = clientNumber;
            }

            var item = await engagementList.Items.AddAsync(values);
            ids.Add(item.Id);

            // The second engagement is edited twice after it is added, so its Item Version (3) differs from the others' (1)
            // and from its id (2).
            if (ids.Count == 2)
            {
                foreach (var edit in new[] { $"{title} (draft)", title })
                {
                    item["Title"] = edit;
                    await item.UpdateAsync();
                }
            }
        }

        await AddTypedListAsync(context, engagementList.Id);

        var taskList = await AddListAsync(context, "ItTasks");
        var lookup = await taskList.Fields.AddLookupAsync("itEngagement", new FieldLookupOptions { LookupListId = engagementList.Id, LookupFieldName = "Title" });
        foreach (var (title, engagement) in tasks)
        {
            var values = new Dictionary<string, object> { ["Title"] = title };
            if (engagement is { } index)
            {
                values["itEngagement"] = lookup.NewFieldLookupValue(ids[index - 1]);
            }

            await taskList.Items.AddAsync(values);
        }
    }

    /// <summary>
    /// An empty ItTyped, for the tests that write every column type: Body (Note), Amount (Number), Price (Currency),
    /// Quantity (Integer), Done (Boolean), Due (DateTime with time), Stage (Choice: Planned, Active, Closed), Tags
    /// (MultiChoice: Red, Green, Blue), and itEngagement and itEngagements, a lookup and a multi-value lookup on the Site's
    /// ItEngagements.
    /// </summary>
    private static async Task AddTypedListAsync(PnPContext site, Guid engagements)
    {
        var typed = await AddListAsync(site, "ItTyped");
        await typed.Fields.AddMultilineTextAsync("Body", new FieldMultilineTextOptions { RichText = false });
        await typed.Fields.AddNumberAsync("Amount", new FieldNumberOptions());
        await typed.Fields.AddCurrencyAsync("Price", new FieldCurrencyOptions());
        await typed.Fields.AddFieldAsXmlAsync("""<Field Type="Integer" Name="Quantity" StaticName="Quantity" DisplayName="Quantity" />""");
        await typed.Fields.AddBooleanAsync("Done", new FieldBooleanOptions());
        await typed.Fields.AddDateTimeAsync("Due", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateTime });
        await typed.Fields.AddChoiceAsync("Stage", new FieldChoiceOptions { Choices = ["Planned", "Active", "Closed"], FillInChoice = false });
        await typed.Fields.AddChoiceMultiAsync("Tags", new FieldChoiceMultiOptions { Choices = ["Red", "Green", "Blue"], FillInChoice = false });
        await typed.Fields.AddLookupAsync("itEngagement", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
        await typed.Fields.AddLookupMultiAsync("itEngagements", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
    }

    /// <summary>
    /// An empty ItTagged, for the tests that write Hyperlink and managed metadata columns: Website (Hyperlink),
    /// Department (managed metadata, one term) and Topics (managed metadata, several terms), both on the run's term set.
    /// </summary>
    private static async Task AddTaggedListAsync(PnPContext site, SiteTermGroup terms)
    {
        var tagged = await AddListAsync(site, "ItTagged");
        await tagged.Fields.AddUrlAsync("Website", new FieldUrlOptions { DisplayFormat = UrlFieldFormatType.Hyperlink });
        var options = new FieldTaxonomyOptions { TermStoreId = terms.TermStoreId, TermSetId = terms.TermSetId };
        await tagged.Fields.AddTaxonomyAsync("Department", options);
        await tagged.Fields.AddTaxonomyMultiAsync("Topics", options);
    }

    /// <summary>
    /// A List for the scaffolding: Title, Reference (Text, shown as "Order reference"), Amount (Number) and
    /// Doubled (Calculated), with one item.
    /// </summary>
    private static async Task AddOrdersListAsync(PnPContext site)
    {
        var orders = await AddListAsync(site, "It orders");
        await orders.Fields.AddFieldAsXmlAsync(
            """<Field Type="Text" Name="Reference" StaticName="Reference" DisplayName="Order reference" />""",
            options: AddFieldOptionsFlags.AddFieldInternalNameHint);
        await orders.Fields.AddNumberAsync("Amount", new FieldNumberOptions());
        await orders.Fields.AddCalculatedAsync("Doubled", new FieldCalculatedOptions { Formula = "=[Amount]*2", OutputType = FieldType.Number });
        await orders.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "Chairs", ["Reference"] = "R-1", ["Amount"] = 12.5 });
    }

    /// <summary>
    /// A List whose column names are hard to turn into C#: with a space, two that give the same property, Danish
    /// letters, one long enough for SharePoint to cut its internal name in the middle of an escape, a keyword, an Excel import's
    /// <c>field_7</c>, and one that is code. Each column of the one item holds its display name.
    /// </summary>
    private static async Task AddNamesListAsync(PnPContext site)
    {
        var names = await AddListAsync(site, "It names");
        var item = new Dictionary<string, object> { ["Title"] = "Title" };
        foreach (var displayName in new[] { "Due Date", "Due-Date", "Påmindelse", "Ansvarlig medarbejder på projektet", "class", HostileColumn })
        {
            var column = await names.Fields.AddFieldAsXmlAsync(new XElement("Field", new XAttribute("Type", "Text"), new XAttribute("DisplayName", displayName)).ToString());
            item[column.InternalName] = displayName;
        }

        await names.Fields.AddFieldAsXmlAsync(
            """<Field Type="Text" Name="field_7" StaticName="field_7" DisplayName="Order no." />""",
            options: AddFieldOptionsFlags.AddFieldInternalNameHint);
        item["field_7"] = "Order no.";
        await names.Items.AddAsync(item);
    }

    /// <summary>
    /// A List for the scaffolding with a column of every type, the ones it leaves out included: Large (Calculated, yes or no),
    /// Place (Location), Picture (Image) and what Engagement projects. Due holds a time, and Day does not. Stage is required. One item fills every column of a
    /// supported type, but for StageText and Doubled, which SharePoint calculates; its lookups point at the Site's first and second ItEngagements.
    /// </summary>
    private static async Task AddColumnsListAsync(PnPContext site, SiteTermGroup terms, IReadOnlyList<int> people)
    {
        var engagements = (await site.Web.Lists.GetByTitleAsync("ItEngagements", l => l.Id)).Id;
        var list = await AddListAsync(site, "ItColumns");
        await list.Fields.AddMultilineTextAsync("Body", new FieldMultilineTextOptions { RichText = false });
        await list.Fields.AddNumberAsync("Amount", new FieldNumberOptions());
        await list.Fields.AddCurrencyAsync("Price", new FieldCurrencyOptions());
        await list.Fields.AddFieldAsXmlAsync("""<Field Type="Integer" Name="Quantity" StaticName="Quantity" DisplayName="Quantity" />""");
        await list.Fields.AddBooleanAsync("Done", new FieldBooleanOptions());
        await list.Fields.AddDateTimeAsync("Due", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateTime });
        await list.Fields.AddDateTimeAsync("Day", new FieldDateTimeOptions { DisplayFormat = DateTimeFieldFormatType.DateOnly });
        await list.Fields.AddChoiceAsync("Stage", new FieldChoiceOptions { Choices = ["Planned", "In progress", "Closed"], FillInChoice = false, Required = true });
        await list.Fields.AddChoiceMultiAsync("Tags", new FieldChoiceMultiOptions { Choices = ["Red", "Green", "Blue"], FillInChoice = false });
        await list.Fields.AddUserAsync("Owner", new FieldUserOptions());
        await list.Fields.AddUserMultiAsync("Reviewers", new FieldUserOptions());
        await list.Fields.AddUrlAsync("Website", new FieldUrlOptions { DisplayFormat = UrlFieldFormatType.Hyperlink });
        var term = new FieldTaxonomyOptions { TermStoreId = terms.TermStoreId, TermSetId = terms.TermSetId };
        await list.Fields.AddTaxonomyAsync("Department", term);
        await list.Fields.AddTaxonomyMultiAsync("Topics", term);
        var engagement = await list.Fields.AddLookupAsync("Engagement", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
        await list.Fields.AddLookupMultiAsync("Engagements", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
        await site.Web.ExecuteRequestAsync(new ApiRequest(HttpMethod.Post, ApiRequestType.SPORest,
            $"_api/web/lists(guid'{list.Id}')/fields/adddependentlookupfield(displayName='Engagement:Client',primaryLookupFieldId='{engagement.Id}',showField='ClientNumber')", ""));
        await list.Fields.AddCalculatedAsync("StageText", new FieldCalculatedOptions { Formula = "=[Stage]", OutputType = FieldType.Text });
        await list.Fields.AddCalculatedAsync("Doubled", new FieldCalculatedOptions { Formula = "=[Amount]*2", OutputType = FieldType.Number });
        await list.Fields.AddCalculatedAsync("Large", new FieldCalculatedOptions { Formula = "=[Amount]>10", OutputType = FieldType.Boolean });
        await list.Fields.AddFieldAsXmlAsync("""<Field Type="Location" Name="Place" DisplayName="Place" />""");
        await list.Fields.AddFieldAsXmlAsync("""<Field Type="Thumbnail" Name="Picture" DisplayName="Picture" />""");

        // PnP.Core adds an item with people by their principals, not their ids.
        var users = new List<ISharePointUser>();
        foreach (var id in people)
        {
            users.Add(await site.Web.GetUserByIdAsync(id));
        }

        await list.Items.AddAsync(new Dictionary<string, object>
        {
            ["Title"] = "Every column",
            ["Body"] = "Line 1\nLine 2",
            ["Amount"] = 12.5,
            ["Price"] = 99.95,
            ["Quantity"] = 3,
            ["Done"] = true,
            ["Due"] = new DateTime(2026, 5, 4, 13, 30, 0, DateTimeKind.Utc),

            // Noon in UTC: the same day in the Site's Pacific Time, though not its midnight.
            ["Day"] = new DateTime(2026, 5, 4, 12, 0, 0, DateTimeKind.Utc),
            ["Stage"] = "In progress",
            ["Tags"] = new List<string> { "Red", "Blue" },
            ["Owner"] = new FieldUserValue(users[0]),
            ["Reviewers"] = new FieldValueCollection(users.Select(user => new FieldUserValue(user))),
            ["Website"] = new FieldUrlValue("https://contoso.com/a", "Contoso"),
            ["Department"] = new FieldTaxonomyValue(terms.Terms["Cloud"], "Cloud"),
            ["Topics"] = new FieldValueCollection(new[] { "AI", "Cloud" }.Select(label => new FieldTaxonomyValue(terms.Terms[label], label))),
            ["Engagement"] = new FieldLookupValue(1),
            ["Engagements"] = new FieldValueCollection(new[] { 1, 2 }.Select(id => new FieldLookupValue(id))),
        });
    }

    /// <summary>
    /// Lists for the scaffolding of lookups. ItPhases points at the Site's ItEngagements with Engagement, with "Ønsket
    /// engagement på projektet", whose navigation has a Danish name, and with the multi-value Engagements, and at itself with
    /// Previous. It also has a Number column "1. kvartal", and holds two items, the second following the first. ItStrays, which is empty, points at a List of another Site
    /// (Client), at a document library (Files) and at ItPhases (Phase).
    /// </summary>
    private static async Task AddLookupListsAsync(PnPContext site, Guid hubClients)
    {
        var engagements = (await site.Web.Lists.GetByTitleAsync("ItEngagements", l => l.Id)).Id;
        var phases = await AddListAsync(site, "ItPhases");
        await phases.Fields.AddLookupAsync("Engagement", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
        var wanted = await phases.Fields.AddLookupAsync("Ønsket engagement på projektet", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
        await phases.Fields.AddLookupMultiAsync("Engagements", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
        await phases.Fields.AddNumberAsync("1. kvartal", new FieldNumberOptions());
        await phases.Fields.AddLookupAsync("Previous", new FieldLookupOptions { LookupListId = phases.Id, LookupFieldName = "Title" });
        var first = await phases.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "Plan", ["Engagement"] = new FieldLookupValue(1) });
        await phases.Items.AddAsync(new Dictionary<string, object>
        {
            ["Title"] = "Build",
            ["Engagement"] = new FieldLookupValue(1),
            [wanted.InternalName] = new FieldLookupValue(2),
            ["Engagements"] = new FieldValueCollection(new[] { 1, 2 }.Select(id => new FieldLookupValue(id))),
            ["Previous"] = new FieldLookupValue(first.Id),
        });

        var strays = await AddListAsync(site, "ItStrays");
        var files = (await site.Web.Lists.GetByTitleAsync("Documents", l => l.Id)).Id;
        foreach (var (name, list) in new[] { ("Client", hubClients), ("Files", files), ("Phase", phases.Id) })
        {
            await strays.Fields.AddLookupAsync(name, new FieldLookupOptions { LookupListId = list, LookupFieldName = "Title" });
        }
    }

    private static async Task<IList> AddListAsync(PnPContext site, string title)
    {
        await site.Web.Lists.AddAsync(title, ListTemplateType.GenericList);
        return await site.Web.Lists.GetByTitleAsync(title, l => l.Id, l => l.Title);
    }

    private static Uri SiteUrl(Uri anchor, string name) => new(anchor, $"/sites/{name}");

    private static bool IsOurs(Uri anchor, Uri site) =>
        site.Host.Equals(anchor.Host, StringComparison.OrdinalIgnoreCase) &&
        site.AbsolutePath.StartsWith($"/sites/{Prefix}", StringComparison.OrdinalIgnoreCase);
}
