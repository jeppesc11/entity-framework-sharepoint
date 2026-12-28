using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Hyperlinks, terms and what lookups show, in the library's own types: an empty column is <c>null</c>, and several values are a list. <see cref="FieldValueTypeTests"/> and
/// <see cref="HyperlinkAndTaxonomyWriteTests"/> have the same columns in PnP.Core's types, which work as they always did.
/// </summary>
public sealed class OwnValueTypeTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private static readonly Guid Cloud = Guid.Parse("1aeadc34-77b6-49a7-abd3-bd7e6f067b0d");
    private static readonly Guid Ai = Guid.Parse("881d7bab-2f10-4e57-aee6-94fa6393ed9b");

    /// <summary>The empty columns are as PnP.Core reads them: each a value that holds nothing.</summary>
    [Fact]
    public async Task Each_is_read_with_its_parts_and_what_is_empty_is_null_or_a_list_without_any()
    {
        var (gateway, pages) = Fake();
        pages
            .Row(1,
                ("Link", new FieldUrlValue("https://contoso.com/apollo", "Apollo")),
                ("Department", new FieldTaxonomyValue(Cloud, "Cloud")),
                ("Topics", new FieldValueCollection([new FieldTaxonomyValue(Ai, "AI"), new FieldTaxonomyValue(Cloud, "Cloud")])),
                ("Project", new Projected(7, "Apollo")),
                ("Projects", new FieldValueCollection([new Projected(7, "Apollo"), new Projected(9, "Gemini")])))
            .Row(2,
                ("Link", new StubUrlValue(null, null)),
                ("Department", new StubTermValue(Guid.Empty, null)),
                ("Topics", new FieldValueCollection()),
                ("Project", Relations.NoLookup()),
                ("Projects", new FieldValueCollection()));
        await using var context = Context(gateway);

        var found = await context.Pages.ToListAsync();

        Assert.Equal(new HyperlinkValue("https://contoso.com/apollo", "Apollo"), found[0].Link);
        Assert.Equal(new TermValue(Cloud, "Cloud"), found[0].Department);
        Assert.Equal([new TermValue(Ai, "AI"), new TermValue(Cloud, "Cloud")], found[0].Topics);
        Assert.Equal(new LookupItemValue(7, "Apollo"), found[0].Project);
        Assert.Equal([new LookupItemValue(7, "Apollo"), new LookupItemValue(9, "Gemini")], found[0].Projects);
        Assert.Null(found[1].Link);
        Assert.Null(found[1].Department);
        Assert.Empty(found[1].Topics!);
        Assert.Null(found[1].Project);
        Assert.Empty(found[1].Projects!);
    }

    /// <summary>So PnP.Core reads a column for several people, and one for several lookups if SharePoint sends <c>null</c> for it.</summary>
    [Fact]
    public async Task A_column_for_several_that_arrives_as_one_empty_value_is_a_list_without_any()
    {
        var (gateway, pages) = Fake();
        pages.Row(1, ("Topics", new StubTermValue(Guid.Empty, null)), ("Projects", Relations.NoLookup()));
        await using var context = Context(gateway);

        var page = await context.Pages.SingleAsync();

        Assert.Empty(page.Topics!);
        Assert.Empty(page.Projects!);
    }

    [Fact]
    public async Task What_is_none_or_more_than_the_property_can_hold_throws_instead_of_being_left_out()
    {
        var project = new Projected(7, "Apollo");
        await ThrowsAsync("Link", new FieldTaxonomyValue(Cloud, "Cloud"), nameof(HyperlinkValue));
        await ThrowsAsync("Project", new FieldValueCollection([project, project]), nameof(LookupItemValue));
        await ThrowsAsync("Projects", project, "IReadOnlyList");
        await ThrowsAsync("Topics", new FieldValueCollection([project]), "IReadOnlyList");

        static async Task ThrowsAsync(string column, object value, string type)
        {
            var (gateway, pages) = Fake();
            pages.Row(5, (column, value));
            await using var context = Context(gateway);

            var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Pages.ToListAsync());

            Assert.StartsWith($"Column '{column}' of item 5 in List Lists/Pages on Site {SiteUrl} holds a value of type {value.GetType().Name}, which ", error.Message);
            Assert.Contains($"cannot be converted to property 'Page.{column}' of type {type}", error.Message);
        }
    }

    [Fact]
    public async Task A_hyperlink_and_a_term_are_saved_read_again_as_they_were_and_emptied()
    {
        var (gateway, pages) = Fake();
        (pages.Terms[Cloud], pages.Terms[Ai]) = ("Cloud", "AI");
        var added = new Page { Title = "Apollo", Link = new HyperlinkValue("https://contoso.com/a?b=1", "Our \"apollo\""), Department = new TermValue(Cloud, "Cloud") };
        await using var context = Saving(gateway);
        context.Pages.Add(added);
        await context.SaveChangesAsync();

        Assert.Equal(
            """{"Title":"Apollo","Link":{"Url":"https://contoso.com/a?b=1","Description":"Our \u0022apollo\u0022"},"Department":{"Label":"Cloud","TermGuid":"1aeadc34-77b6-49a7-abd3-bd7e6f067b0d","WssId":-1}}""",
            BodyOfLastChange(gateway));
        var read = await ReadAsync(gateway);
        Assert.Equal((added.Link, added.Department), (read.Link, read.Department));

        (added.Link, added.Department) = (added.Link with { Description = "Apollo" }, new TermValue(Ai, "AI"));
        context.Pages.Update(added);
        await context.SaveChangesAsync();
        read = await ReadAsync(gateway);
        Assert.Equal((new HyperlinkValue("https://contoso.com/a?b=1", "Apollo"), new TermValue(Ai, "AI")), (read.Link, read.Department));

        (added.Link, added.Department) = (null, null);
        context.Pages.Update(added, p => new { p.Link, p.Department });
        await context.SaveChangesAsync();
        Assert.Equal("""{"Link":null,"Department":null}""", BodyOfLastChange(gateway));
        read = await ReadAsync(gateway);
        Assert.Equal((null, null), (read.Link, read.Department));
    }

    /// <summary>What a save sends for them was tried on a tenant: a hyperlink with its address for a description, and a term with a label that is not its own.</summary>
    [Fact]
    public async Task A_hyperlink_without_a_description_and_a_term_without_a_label_are_saved_and_read_with_the_address_and_the_term_s_own_label()
    {
        var (gateway, pages) = Fake();
        pages.Terms[Cloud] = "Cloud";
        await using var context = Saving(gateway);
        context.Pages.Add(new Page { Link = new HyperlinkValue("https://contoso.com"), Department = new TermValue(Cloud) });
        await context.SaveChangesAsync();

        var read = await ReadAsync(gateway);

        Assert.Equal((new HyperlinkValue("https://contoso.com", "https://contoso.com"), new TermValue(Cloud, "Cloud")), (read.Link, read.Department));
        Assert.Equal(
            """{"Title":null,"Link":{"Url":"https://contoso.com","Description":"https://contoso.com"},"Department":{"Label":"1aeadc34-77b6-49a7-abd3-bd7e6f067b0d","TermGuid":"1aeadc34-77b6-49a7-abd3-bd7e6f067b0d","WssId":-1}}""",
            BodyOfLastChange(gateway));
    }

    /// <summary>So one can arrive as JSON that says too little. To take it for an empty one would empty the column, and nobody would know.</summary>
    [Fact]
    public async Task A_hyperlink_without_an_address_and_a_term_without_an_id_are_refused_before_anything_is_sent_and_not_taken_for_none()
    {
        const string none = "Set it to null to leave the column empty.";
        await RefusesAsync<InvalidChangeException>(new Page { Link = new HyperlinkValue(null!, "Apollo") }, "Link", "it is a hyperlink without an address", none);
        await RefusesAsync<InvalidChangeException>(new Page { Link = new HyperlinkValue(" ") }, "Link", "it is a hyperlink without an address", none);
        await RefusesAsync<InvalidChangeException>(new Page { Department = new TermValue(Guid.Empty, "Cloud") }, "Department", "it is a term without an id", none);
    }

    [Fact]
    public async Task A_hyperlink_with_half_an_emoji_in_its_address_or_its_description_is_refused_before_anything_is_sent()
    {
        const string half = "it has half of a character such as an emoji (U+D83D)";
        await RefusesAsync<InvalidChangeException>(new Page { Link = new HyperlinkValue("https://contoso.com", "Apollo\uD83D") }, "Link", half);
        await RefusesAsync<InvalidChangeException>(new Page { Link = new HyperlinkValue("https://contoso.com/\uD83D") }, "Link", half);
    }

    [Fact]
    public async Task Several_terms_and_a_lookup_that_is_a_value_are_refused_before_anything_is_sent_whether_there_are_any_or_not()
    {
        var terms = new[] { new TermValue(Cloud, "Cloud") };
        var item = new LookupItemValue(7, "Apollo");
        await RefusesAsync<InvalidOperationException>(new Page { Topics = terms }, "Topics", "maps to multi-value managed metadata column 'Topics'", "HasReadOnlyColumn(e => e.Topics)");
        await RefusesAsync<InvalidOperationException>(new Page { Topics = [] }, "Topics", "maps to multi-value managed metadata column 'Topics'");
        await RefusesAsync<InvalidOperationException>(new Page { Project = item }, "Project", "maps to Lookup column 'Project'", "HasReadOnlyColumn(e => e.Project)");
        await RefusesAsync<InvalidOperationException>(new Page(), "Project", "maps to Lookup column 'Project'");
        await RefusesAsync<InvalidOperationException>(new Page { Projects = [item] }, "Projects", "maps to multi-value Lookup column 'Projects'");
    }

    /// <summary>Tries to save one column of an item that is there, by its name alone, beside another item that could be saved.</summary>
    private static async Task RefusesAsync<TException>(Page page, string column, params string[] said)
        where TException : Exception
    {
        var (gateway, pages) = Fake();
        pages.Row(1);
        page.Id = 1;
        await using var context = Context(gateway);
        context.Pages.Add(new Page { Title = "Fine" }, p => p.Title);
        Expression<Func<Page, object?>> named = column switch
        {
            "Link" => p => p.Link,
            "Department" => p => p.Department,
            "Topics" => p => p.Topics,
            "Project" => p => p.Project,
            _ => p => p.Projects,
        };
        context.Pages.Update(page, named, overwrite: true);

        var error = await Assert.ThrowsAsync<TException>(() => context.SaveChangesAsync());

        Assert.All([$"Page.{column}'", .. said], part => Assert.Contains(part, error.Message));
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>A lookup goes by its id, since SharePoint takes one that shows nothing for empty, and several as their ids alone do. Each was tried on a tenant.</summary>
    public static TheoryData<Expression<Func<Page, bool>>, string> Filters() => new()
    {
        { p => p.Link == null, """<IsNull><FieldRef Name="Link" /></IsNull>""" },
        { p => null != p.Link, """<IsNotNull><FieldRef Name="Link" /></IsNotNull>""" },
        { p => !(p.Department == null), """<IsNotNull><FieldRef Name="Department" /></IsNotNull>""" },
        { p => p.Topics == null, """<IsNull><FieldRef Name="Topics" /></IsNull>""" },
        { p => !p.Topics!.Any(), """<IsNull><FieldRef Name="Topics" /></IsNull>""" },
        { p => p.Topics!.Any(), """<IsNotNull><FieldRef Name="Topics" /></IsNotNull>""" },
        { p => p.Project == null, """<IsNull><FieldRef Name="Project" LookupId="TRUE" /></IsNull>""" },
        { p => p.Project != null, """<Geq><FieldRef Name="Project" LookupId="TRUE" /><Value Type="Integer">1</Value></Geq>""" },
        { p => p.Projects == null, """<IsNull><FieldRef Name="Projects" LookupId="TRUE" /></IsNull>""" },
        { p => !p.Projects!.Any(), """<IsNull><FieldRef Name="Projects" LookupId="TRUE" /></IsNull>""" },
        { p => p.Projects!.Any(), """<IsNotNull><FieldRef Name="Projects" LookupId="TRUE" /></IsNotNull>""" },
    };

    [Theory]
    [MemberData(nameof(Filters))]
    public async Task A_filter_finds_the_items_where_the_column_is_empty_or_is_not(Expression<Func<Page, bool>> filter, string where)
    {
        await using var context = Context(Fake().Gateway);

        var plan = await context.Pages.Where(filter).ToQueryPlanAsync();

        Assert.Contains($"<Where>{where}</Where>", Assert.Single(plan.Steps).Caml);
    }

    /// <summary>SharePoint gives the id of such a lookup in place of what it shows, so that takes a request of its own.</summary>
    [Fact]
    public async Task What_a_lookup_shows_is_read_also_where_the_filter_asks_for_the_empty_ones_among_others()
    {
        var (gateway, pages) = Fake();
        pages.Row(1, ("Title", "a"), ("Project", new Projected(7, "Apollo"))).Row(2, ("Title", "b"), ("Project", Relations.NoLookup()));
        await using var context = Context(gateway);

        var found = await context.Pages.Where(p => p.Project == null || p.Title == "a").ToListAsync();

        Assert.Equal([new LookupItemValue(7, "Apollo"), null], found.Select(p => p.Project));
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    public static TheoryData<Expression<Func<Page, bool>>> Refused()
    {
        var (link, term, item) = (new HyperlinkValue("https://contoso.com"), new TermValue(Cloud), new LookupItemValue(7, "Apollo"));
        var items = new List<LookupItemValue> { item };
        return
        [
            p => p.Link == link,
            p => p.Link!.Url == "https://contoso.com",
            p => new[] { term }.Contains(p.Department),
            p => p.Topics!.Contains(term),
            p => p.Topics!.Any(topic => topic == term),
            p => p.Topics!.Any(topic => topic.Label == "Cloud"),
            p => p.Topics!.Count > 1,
            p => p.Project == item,
            p => p.Project!.LookupId == 7,
            p => p.Projects!.Contains(item),
            p => p.Projects!.Any(project => items.Contains(project)),
            p => items.Any(one => p.Projects!.Contains(one)),
            p => p.Projects == items,
        ];
    }

    [Theory]
    [MemberData(nameof(Refused))]
    public async Task Any_other_condition_on_them_throws(Expression<Func<Page, bool>> filter)
    {
        await using var context = Context(Fake().Gateway);

        await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.Where(filter).ToListAsync());
    }

    [Fact]
    public async Task A_query_is_ordered_by_what_a_lookup_shows_and_not_by_a_list()
    {
        await using var context = Context(Fake().Gateway);

        var plan = await context.Pages.OrderBy(p => p.Project).ToQueryPlanAsync();
        var byTopics = await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.OrderBy(p => p.Topics).ToListAsync());
        var byProjects = await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.OrderBy(p => p.Projects).ToListAsync());

        Assert.Contains("""<OrderBy><FieldRef Name="Project" /></OrderBy>""", Assert.Single(plan.Steps).Caml);
        Assert.StartsWith("Ordering by 'Page.Topics' cannot be translated to a SharePoint query: a list of values has no order.", byTopics.Message);
        Assert.StartsWith("Ordering by 'Page.Projects' cannot be translated to a SharePoint query: a list of values has no order.", byProjects.Message);
    }

    /// <summary>As in Entity Framework, and as a <c>Select</c> of the parts of PnP.Core's types gives, of which an empty column has a value too.</summary>
    [Fact]
    public async Task A_Select_of_a_part_gives_null_where_the_column_is_empty_or_the_item_it_is_read_of_is_not_there()
    {
        var (gateway, pages) = Fake();
        pages
            .Row(1,
                ("Link", new FieldUrlValue("https://contoso.com", "Contoso")), ("Department", new FieldTaxonomyValue(Cloud, "Cloud")),
                ("Topics", new FieldValueCollection([new FieldTaxonomyValue(Ai, "AI")])), ("Project", new Projected(7, "Apollo")))
            .Row(2,
                ("Link", new StubUrlValue(null, null)), ("Department", new StubTermValue(Guid.Empty, null)), ("Topics", new FieldValueCollection()),
                ("Project", Relations.NoLookup()), ("Parent", new FieldLookupValue(1)))
            .Row(3, ("Topics", new FieldValueCollection()), ("Parent", new FieldLookupValue(2)));
        await using var context = Context(gateway);

        var own = await context.Pages
            .Select(p => new { p.Link!.Url, p.Link.Description, Term = (Guid?)p.Department!.TermId, p.Department.Label, Project = p.Project!.LookupValue, Id = (int?)p.Project.LookupId })
            .ToListAsync();
        var ofParent = await context.Pages.Select(p => new { p.Parent!.Link!.Url, Term = (Guid?)p.Parent.Department!.TermId }).ToListAsync();
        var topics = await context.Pages.Select(p => p.Topics!.Select(t => t.Label).FirstOrDefault()).ToListAsync();

        Assert.Equal(new { Url = "https://contoso.com", Description = (string?)"Contoso", Term = (Guid?)Cloud, Label = (string?)"Cloud", Project = (string?)"Apollo", Id = (int?)7 }, own[0]);
        Assert.Equal(new { Url = (string)null!, Description = (string?)null, Term = (Guid?)null, Label = (string?)null, Project = (string?)null, Id = (int?)null }, own[1]);
        Assert.Equal([new { Url = (string)null!, Term = (Guid?)null }, new { Url = "https://contoso.com", Term = (Guid?)Cloud }, new { Url = (string)null!, Term = (Guid?)null }], ofParent);
        Assert.Equal(["AI", null, null], topics);
    }

    [Fact]
    public async Task A_part_that_cannot_be_null_throws_where_the_column_is_empty_and_says_how_to_read_it()
    {
        var (gateway, pages) = Fake();
        pages.Row(1, ("Department", new StubTermValue(Guid.Empty, null)));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Pages.Select(p => p.Department!.TermId).ToListAsync());

        Assert.Equal(
            $"The projection reads 'p.Department.TermId' of type Guid, but there is none for item 1 in List Lists/Pages on Site {SiteUrl}, where 'p.Department' is null. " +
            "Project it as a value that can be null, as in (Guid?)p.Department.TermId, or check 'p.Department' for null.",
            error.Message);
    }

    private static string BodyOfLastChange(FakeSharePointGateway gateway) => gateway.WriteBatches.Last().Requests.Single().Body!;

    private static async Task<Page> ReadAsync(FakeSharePointGateway gateway)
    {
        await using var context = Context(gateway);
        return await context.Pages.SingleAsync();
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Pages) Fake()
    {
        var gateway = new FakeSharePointGateway();
        return (gateway, gateway.AddList(SiteUrl, "Lists/Pages")
            .Column("Title", FieldType.Text).Column("Link", FieldType.URL)
            .Column("Department", FieldType.Invalid, typeAsString: "TaxonomyFieldType")
            .Column("Topics", FieldType.Invalid, allowsMultipleValues: true, typeAsString: "TaxonomyFieldTypeMulti")
            .Column("Project", FieldType.Lookup).Column("Projects", FieldType.Lookup, allowsMultipleValues: true).Column("Parent", FieldType.Lookup));
    }

    private static PagesContext Context(FakeSharePointGateway gateway) => new(Options(gateway));

    private static SavingContext Saving(FakeSharePointGateway gateway) => new(Options(gateway));

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway);

    public sealed class Page
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public HyperlinkValue? Link { get; set; }
        public TermValue? Department { get; set; }
        public IReadOnlyList<TermValue>? Topics { get; set; }

        /// <summary>A lookup to a List that the model does not have.</summary>
        public LookupItemValue? Project { get; set; }

        /// <summary>One to several of its items.</summary>
        public IReadOnlyList<LookupItemValue>? Projects { get; set; }

        public Page? Parent { get; set; }
    }

    private class PagesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Page> Pages { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Page>().ToList("Lists/Pages").InSiteRole("CustomerSite").HasOne(p => p.Parent).ViaLookup("Parent");
    }

    /// <summary>Marks as read-only what no save writes, so that the others can be saved.</summary>
    private sealed class SavingContext(ListContextOptions options) : PagesContext(options)
    {
        protected override void OnModelCreating(ListModelBuilder model)
        {
            base.OnModelCreating(model);
            model.Entity<Page>().HasReadOnlyColumn(p => p.Topics).HasReadOnlyColumn(p => p.Project).HasReadOnlyColumn(p => p.Projects);
        }
    }
}
