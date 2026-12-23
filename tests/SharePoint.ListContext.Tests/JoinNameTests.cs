using System.Xml.Linq;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Every Server Join and projected field of a query has a name of its own, though navigations and columns may be
/// named so that two would get the same. The fake refuses a view with a name twice.
/// </summary>
public sealed class JoinNameTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Building
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Office
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? BuildingId { get; set; }
        public Building? Building { get; set; }
    }

    public sealed class Person
    {
        public int Id { get; set; }
        public string? Title { get; set; }

        /// <summary>A column named like the navigation Office and its column Title.</summary>
        public string? OfficeText { get; set; }
        public int? OfficeId { get; set; }
        public Office? Office { get; set; }
    }

    public sealed class Item
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? OwnerId { get; set; }
        public Person? Owner { get; set; }
        public int? Owner_OfficeId { get; set; }

        /// <summary>A navigation named like the path Owner.Office.</summary>
        public Office? Owner_Office { get; set; }
        public int? OWNERId { get; set; }

        /// <summary>A navigation that differs from Owner only in case.</summary>
        public Person? OWNER { get; set; }
    }

    public sealed class ItemsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Item> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Building>().ToList("Lists/Buildings").InSiteRole("CustomerSite");
            model.Entity<Office>().ToList("Lists/Offices").InSiteRole("CustomerSite").HasOne(o => o.Building).ViaLookup("Building");
            model.Entity<Person>().ToList("Lists/People").InSiteRole("CustomerSite")
                .HasColumnName(p => p.OfficeText, "Office_Title")
                .HasOne(p => p.Office).ViaLookup("Office");
            model.Entity<Item>().ToList("Lists/Items").InSiteRole("CustomerSite")
                .HasOne(i => i.Owner).ViaLookup("Owner")
                .HasOne(i => i.Owner_Office).ViaLookup("Desk")
                .HasOne(i => i.OWNER).ViaLookup("Second");
        }
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Items, ItemsContext Context) Fake(params string[] otherColumns)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Buildings").Column("Title", FieldType.Text);
        gateway.AddList(SiteUrl, "Lists/Offices").Column("Title", FieldType.Text).Column("Building", FieldType.Lookup);
        gateway.AddList(SiteUrl, "Lists/People").Column("Title", FieldType.Text).Column("Office_Title", FieldType.Text).Column("Office", FieldType.Lookup);
        var items = gateway.AddList(SiteUrl, "Lists/Items")
            .Column("Title", FieldType.Text).Column("Owner", FieldType.Lookup).Column("Desk", FieldType.Lookup).Column("Second", FieldType.Lookup);
        foreach (var column in otherColumns)
        {
            items.Column(column, FieldType.Text);
        }

        return (gateway, items, new ItemsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    /// <summary>The projected fields of a step, as the join each comes from, what it shows and its name.</summary>
    private static Dictionary<string, string> FieldsOf(QueryPlanStep step) =>
        XElement.Parse(step.Caml).Element("ProjectedFields")!.Elements("Field")
            .ToDictionary(f => $"{(string)f.Attribute("List")!}.{(string)f.Attribute("ShowField")!}", f => (string)f.Attribute("Name")!);

    [Fact]
    public async Task A_navigation_named_like_a_path_and_a_column_named_like_a_navigation_and_its_column_get_names_of_their_own()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        var query = context.Items
            .Include(i => i.Owner).ThenInclude(p => p!.Office).ThenInclude(o => o!.Building)
            .Include(i => i.Owner_Office).ThenInclude(o => o!.Building)
            .Include(i => i.OWNER);

        var fields = FieldsOf((await query.ToQueryPlanAsync()).Steps[0]);
        await query.ToListAsync();

        Assert.Equal(fields.Count, fields.Values.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        Assert.Equal(
            ("Owner_Office_Title", "Owner_Office_Title_2", "Owner_Office_2_Title", "OWNER_2_Title"),
            (fields["Owner.Office_Title"], fields["Owner_Office.Title"], fields["Owner_Office_2.Title"], fields["OWNER_2.Title"]));
        foreach (var column in new[] { "ID", "owshiddenversion" })
        {
            Assert.Contains($"Owner_Office_Building.{column}", fields.Keys);
            Assert.Contains($"Owner_Office_2_Building.{column}", fields.Keys);
        }
    }

    [Fact]
    public async Task Each_navigation_gets_the_values_of_its_own_fields()
    {
        var (_, items, context) = Fake();
        await using var _1 = context;
        items.Row(1, ("Title", "i"),
            ("Owner", new FieldLookupValue(1)), ("Owner_Title", new Projected(1, "person")), ("Owner_Office_Title", new Projected(1, "persons own")),
            ("Owner_Office_ID", new Projected(1, "1")), ("Owner_Office_Title_2", new Projected(1, "office 1")),
            ("Desk", new FieldLookupValue(2)), ("Owner_Office_2_Title", new Projected(2, "office 2")));

        var item = await context.Items
            .Select(i => new { Person = i.Owner!.Title, i.Owner.OfficeText, Office = i.Owner.Office!.Title, Desk = i.Owner_Office!.Title })
            .SingleAsync();

        Assert.Equal(("person", "persons own", "office 1", "office 2"), (item.Person, item.OfficeText, item.Office, item.Desk));
    }

    [Fact]
    public async Task A_field_is_not_named_like_a_column_of_the_List_though_the_model_does_not_map_it()
    {
        var (gateway, _, context) = Fake("Owner_Title", "owner_title_2");
        await using var _1 = context;

        await context.Items.Include(i => i.Owner).ToListAsync();
        await context.Items.Where(i => i.Owner!.Title == "a").ToListAsync();

        Assert.All(gateway.CamlRequests, request => Assert.Contains("""<Field Name="Owner_Title_3" Type="Lookup" List="Owner" ShowField="Title" />""", request.ViewXml));
        Assert.Contains("""<Eq><FieldRef Name="Owner_Title_3" /><Value Type="Lookup">a</Value></Eq>""", gateway.CamlRequests.Last().ViewXml);
    }
}
