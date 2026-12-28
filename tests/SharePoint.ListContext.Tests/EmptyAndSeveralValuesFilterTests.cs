using System.Linq.Expressions;
using System.Xml.Linq;
using Microsoft.Extensions.Primitives;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>Filters on whether a column of any type is empty, and on whether one holding several values holds a certain one, or one of some.</summary>
public sealed class EmptyAndSeveralValuesFilterTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Tag
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Page
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public IFieldUrlValue? Link { get; set; }
        public IFieldTaxonomyValue? Department { get; set; }
        public IFieldValueCollection? Topics { get; set; }
        public IFieldUserValue? Boss { get; set; }
        public IReadOnlyList<int>? Crew { get; set; }
        public IReadOnlyList<string>? Colors { get; set; }
        public List<int>? TagIds { get; set; }
        public IReadOnlyList<Tag>? Tags { get; set; }
        public int? ParentId { get; set; }
        public Page? Parent { get; set; }
    }

    public sealed class PagesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Page> Pages { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Tag>().ToList("Lists/Tags").InSiteRole("CustomerSite");
            model.Entity<Page>().ToList("Lists/Pages").InSiteRole("CustomerSite")
                .HasOne(p => p.Parent).ViaLookup("Parent")
                .HasMany(p => p.Tags).ViaLookup("PageTags");
        }
    }

    private static PagesContext Context()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Tags").Column("Title", FieldType.Text);
        gateway.AddList(SiteUrl, "Lists/Pages")
            .Column("Title", FieldType.Text).Column("Link", FieldType.URL)
            .Column("Department", FieldType.Invalid, typeAsString: "TaxonomyFieldType")
            .Column("Topics", FieldType.Invalid, allowsMultipleValues: true, typeAsString: "TaxonomyFieldTypeMulti")
            .Column("Boss", FieldType.User).Column("Crew", FieldType.User, allowsMultipleValues: true)
            .Column("Colors", FieldType.MultiChoice).Column("Parent", FieldType.Lookup).Column("PageTags", FieldType.Lookup, allowsMultipleValues: true);
        return new PagesContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));
    }

    public static TheoryData<Expression<Func<Page, bool>>, string> Filters()
    {
        var id = 5;
        List<int> others = [1, 2];
        const string holds5 = """<In><FieldRef Name="PageTags" LookupId="TRUE" /><Values><Value Type="Integer">5</Value></Values></In>""";
        return new()
        {
            { p => p.Link == null, """<IsNull><FieldRef Name="Link" /></IsNull>""" },
            { p => p.Link != null, """<IsNotNull><FieldRef Name="Link" /></IsNotNull>""" },
            { p => !(p.Department == null), """<IsNotNull><FieldRef Name="Department" /></IsNotNull>""" },
            { p => p.Topics == null, """<IsNull><FieldRef Name="Topics" /></IsNull>""" },
            { p => p.Boss == null, """<IsNull><FieldRef Name="Boss" /></IsNull>""" },
            { p => p.Crew == null, """<IsNull><FieldRef Name="Crew" LookupId="TRUE" /></IsNull>""" },
            { p => p.Crew!.Any(), """<IsNotNull><FieldRef Name="Crew" LookupId="TRUE" /></IsNotNull>""" },
            { p => !p.TagIds!.Any(), """<IsNull><FieldRef Name="PageTags" LookupId="TRUE" /></IsNull>""" },
            { p => p.Tags!.Any(), """<IsNotNull><FieldRef Name="PageTags" LookupId="TRUE" /></IsNotNull>""" },
            { p => !p.Tags!.Any(), """<IsNull><FieldRef Name="PageTags" LookupId="TRUE" /></IsNull>""" },
            { p => p.Crew!.Contains(id), """<In><FieldRef Name="Crew" LookupId="TRUE" /><Values><Value Type="Integer">5</Value></Values></In>""" },

            // It asks about 5, and not about the others that Any goes through.
            { p => others.Any(other => p.Crew!.Contains(id)), """<In><FieldRef Name="Crew" LookupId="TRUE" /><Values><Value Type="Integer">5</Value></Values></In>""" },
            { p => !p.Crew!.Contains(id), """<Neq><FieldRef Name="Crew" LookupId="TRUE" /><Value Type="Lookup">5</Value></Neq>""" },
            { p => p.TagIds!.Contains(5), holds5 },
            { p => p.Tags!.Any(t => t.Id == id), holds5 },
            { p => p.TagIds!.Any(t => t == 5), holds5 },
            { p => p.TagIds!.Contains(5) && p.Link != null, $"""<And>{holds5}<IsNotNull><FieldRef Name="Link" /></IsNotNull></And>""" },
            { p => p.Colors!.Contains("Red"), """<Eq><FieldRef Name="Colors" /><Value Type="Text">Red</Value></Eq>""" },
            { p => !p.Colors!.Contains("Red") && p.Link != null, """<And><Neq><FieldRef Name="Colors" /><Value Type="Text">Red</Value></Neq><IsNotNull><FieldRef Name="Link" /></IsNotNull></And>""" },
        };
    }

    [Theory]
    [MemberData(nameof(Filters))]
    public async Task Each_becomes_the_condition_that_finds_it_on_a_tenant(Expression<Func<Page, bool>> filter, string where)
    {
        await using var context = Context();

        var plan = await context.Pages.Where(filter).ToQueryPlanAsync();

        Assert.Contains($"<Where>{where}</Where>", Assert.Single(plan.Steps).Caml);
    }

    /// <summary>What an application calls a page by, which it compares with the page itself.</summary>
    public sealed class PageName(string text)
    {
        public static bool operator ==(Page? page, PageName? name) => page?.Title == name?.Text;
        public static bool operator !=(Page? page, PageName? name) => !(page == name);
        public override bool Equals(object? other) => other is PageName name && name.Text == Text;
        public override int GetHashCode() => Text.GetHashCode(StringComparison.Ordinal);

        private string Text { get; } = text;
    }

    /// <summary>Each compares by an operator or a conversion of an application's own type, with what the message names.</summary>
    public static TheoryData<Expression<Func<Page, bool>>, string> ByRulesOfAType()
    {
        var code = new OwnOperatorFilterTests.Code("5");
        var number = new OwnOperatorFilterTests.Number(5);
        StringValues color = default;
        PageName? noName = null;
        const string byCode = "by the rules of type Code itself", aNumber = "variable of type Int32? first";
        return new()
        {
            { p => p.TagIds!.Any(id => id == code), byCode },
            { p => !p.TagIds!.Any(id => 5 == id || code == id), aNumber },
            { p => p.Crew!.Any(id => id == number), "by the rules of type Number itself" },
            { p => p.Colors!.Any(c => c == color), "by the rules of type StringValues itself" },
            { p => p.Tags!.Any(t => t.Id == code), byCode },
            { p => p.Tags!.Any(t => t.Title != code), byCode },
            { p => p.ParentId!.Value == code, aNumber },
            { p => p.Parent!.Id == code, aNumber },
            { p => p.Parent!.Title == code, byCode },
            { p => p.Parent == noName, "a navigation can only be compared with null" },
            { p => p.Parent != noName, "a navigation can only be compared with null" },
        };
    }

    [Theory]
    [MemberData(nameof(ByRulesOfAType))]
    public async Task What_only_a_type_of_the_application_knows_is_not_asked_of_SharePoint(Expression<Func<Page, bool>> filter, string reason)
    {
        await using var context = Context();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.Where(filter).ToQueryPlanAsync());

        Assert.Contains(reason, error.Message);
    }

    /// <summary>However it is written, a column is asked in one condition whether it holds one of some ids.</summary>
    public static TheoryData<Expression<Func<Page, bool>>> OneOfFiveAndEight()
    {
        int[] array = [5, 8];
        List<int> list = [5, 8, 5];
        long[] longs = [5, 8];
        return
        [
            p => p.TagIds!.Any(id => array.Contains(id)),
            p => p.TagIds!.Any(id => list.Contains(id)),
            p => p.TagIds!.Any(id => longs.Contains(id)),
            p => array.Any(id => p.TagIds!.Contains(id)),
            p => p.TagIds!.Any(id => id == 5 || 8 == id),
            p => p.TagIds!.Contains(5) || p.TagIds!.Contains(8),
            p => p.Tags!.Any(t => array.Contains(t.Id)),
            p => p.Tags!.Any(t => t.Id == 5 || t.Id == 8),
            p => p.Tags!.Any(t => t.Id == 5) || p.TagIds!.Any(id => id == 8),
            p => !(!p.TagIds!.Contains(5) && !p.TagIds!.Contains(8)) || p.TagIds!.Contains(5),
        ];
    }

    [Theory]
    [MemberData(nameof(OneOfFiveAndEight))]
    public async Task Whether_a_lookup_holds_one_of_some_ids_is_one_condition(Expression<Func<Page, bool>> filter)
    {
        await using var context = Context();

        var plan = await context.Pages.Where(filter).ToQueryPlanAsync();

        Assert.Contains(
            """<Where><In><FieldRef Name="PageTags" LookupId="TRUE" /><Values><Value Type="Integer">5</Value><Value Type="Integer">8</Value></Values></In></Where>""",
            Assert.Single(plan.Steps).Caml);
    }

    /// <summary>Inside an Or, SharePoint would leave out the items that only the other side finds. Of choices it would find none at all.</summary>
    [Fact]
    public async Task Inside_an_Or_and_of_choices_it_is_a_condition_for_each()
    {
        await using var context = Context();
        string[] colors = ["Red", "Blue"];

        var or = await context.Pages.Where(p => p.Tags!.Any(t => t.Id == 5 || t.Id == 8) || p.Title == "a").ToQueryPlanAsync();
        var choices = await context.Pages.Where(p => p.Colors!.Any(c => colors.Contains(c))).ToQueryPlanAsync();

        Assert.Contains(
            """<Where><Or><Or><Eq><FieldRef Name="PageTags" LookupId="TRUE" /><Value Type="Lookup">5</Value></Eq><Eq><FieldRef Name="PageTags" LookupId="TRUE" /><Value Type="Lookup">8</Value></Eq></Or>""" +
            """<Eq><FieldRef Name="Title" /><Value Type="Text">a</Value></Eq></Or></Where>""",
            Assert.Single(or.Steps).Caml);
        Assert.Contains(
            """<Where><Or><Eq><FieldRef Name="Colors" /><Value Type="Text">Red</Value></Eq><Eq><FieldRef Name="Colors" /><Value Type="Text">Blue</Value></Eq></Or></Where>""",
            Assert.Single(choices.Steps).Caml);
    }

    /// <summary>
    /// Beside another one, SharePoint would give some items twice, or no page after the first. The first is sent as one condition, since that is what it
    /// goes by on a List past the list view threshold, unless another asks for many more.
    /// </summary>
    [Theory]
    [InlineData(2, "Crew")]
    [InlineData(11, "PageTags")]
    public async Task Of_several_only_one_is_one_condition_and_the_others_are_one_for_each(int tags, string asOne)
    {
        await using var context = Context();
        var ids = Enumerable.Range(1, tags).ToList();

        var plan = await context.Pages.Where(p => p.Crew!.Any(who => who == 6 || who == 7)).Where(p => p.TagIds!.Any(id => ids.Contains(id)) && p.Title == "a").ToQueryPlanAsync();

        var where = XElement.Parse(Assert.Single(plan.Steps).Caml).Descendants("Where").Single();
        var @in = Assert.Single(where.Descendants("In"));
        Assert.Equal(asOne, @in.Element("FieldRef")!.Attribute("Name")!.Value);
        Assert.Empty(@in.Ancestors("Or"));
        var others = where.Descendants("Eq").Select(eq => eq.Element("FieldRef")!.Attribute("Name")!.Value).Where(name => name != "Title").ToList();
        Assert.Equal(asOne == "Crew" ? Enumerable.Repeat("PageTags", tags) : ["Crew", "Crew"], others);
    }

    [Fact]
    public async Task Negated_it_holds_none_of_them()
    {
        await using var context = Context();
        int[] ids = [5, 8];

        var plans = new[]
        {
            await context.Pages.Where(p => !p.TagIds!.Any(id => ids.Contains(id))).ToQueryPlanAsync(),
            await context.Pages.Where(p => !p.Tags!.Any(t => ids.Contains(t.Id))).ToQueryPlanAsync(),
        };

        Assert.All(plans, plan => Assert.Contains(
            """<Where><And><Neq><FieldRef Name="PageTags" LookupId="TRUE" /><Value Type="Lookup">5</Value></Neq><Neq><FieldRef Name="PageTags" LookupId="TRUE" /><Value Type="Lookup">8</Value></Neq></And></Where>""",
            Assert.Single(plan.Steps).Caml));
    }

    /// <summary>As a search page asks whose user has chosen nothing.</summary>
    [Fact]
    public async Task No_item_holds_one_of_no_ids_and_every_item_holds_none_of_them()
    {
        await using var context = Context();
        int[] none = [];

        var one = await context.Pages.Where(p => p.TagIds!.Any(id => none.Contains(id)) || p.Tags!.Any(t => none.Contains(t.Id))).ToQueryPlanAsync();
        var any = await context.Pages.Where(p => !p.TagIds!.Any(id => none.Contains(id))).Where(p => p.Title == "a" && !none.Any(id => p.TagIds!.Contains(id))).ToQueryPlanAsync();
        var every = await context.Pages.Where(p => !p.TagIds!.Any(id => none.Contains(id)) || p.Title == "a").ToQueryPlanAsync();

        Assert.Contains("""<Where><IsNull><FieldRef Name="ID" /></IsNull></Where>""", Assert.Single(one.Steps).Caml);
        Assert.Contains("""<Where><Eq><FieldRef Name="Title" /><Value Type="Text">a</Value></Eq></Where>""", Assert.Single(any.Steps).Caml);
        Assert.DoesNotContain("<Where>", Assert.Single(every.Steps).Caml);
    }

    /// <summary>One of some choices is a condition for each, also where a Reverse Walk asks it on the List of a related item.</summary>
    [Fact]
    public async Task More_than_500_of_them_are_refused()
    {
        await using var context = Context();
        var colors = Enumerable.Range(1, 501).Select(number => $"No {number}").ToList();

        var own = await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.Where(p => p.Colors!.Any(c => colors.Contains(c))).ToListAsync());
        var related = await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.Where(p => p.Parent!.Colors!.Any(c => colors.Contains(c))).ToListAsync());

        Assert.All([own, related], error => Assert.Contains("has 501 conditions", error.Message));
    }

    [Fact]
    public async Task On_a_related_item_they_run_on_its_own_List()
    {
        await using var context = Context();
        int[] ids = [5, 8];

        var empty = await context.Pages.Where(p => p.Parent!.Link != null).ToQueryPlanAsync();
        var one = await context.Pages.Where(p => p.Parent!.TagIds!.Contains(5)).ToQueryPlanAsync();
        var some = await context.Pages.Where(p => p.Parent!.TagIds!.Any(id => ids.Contains(id))).ToQueryPlanAsync();

        Assert.Contains("""<Where><IsNotNull><FieldRef Name="Link" /></IsNotNull></Where>""", empty.Steps[0].Caml);
        Assert.Contains("""<Where><In><FieldRef Name="PageTags" LookupId="TRUE" /><Values><Value Type="Integer">5</Value></Values></In></Where>""", one.Steps[0].Caml);
        Assert.Contains("""<Value Type="Integer">5</Value><Value Type="Integer">8</Value></Values></In></Where>""", some.Steps[0].Caml);
        Assert.All([empty, one, some], plan => Assert.Equal(QueryPlanStepKind.ReverseWalk, plan.Steps[0].Kind));
    }

    [Fact]
    public async Task An_item_that_references_nothing_does_not_hold_the_value_either()
    {
        await using var context = Context();

        var without = await context.Pages.Where(p => !p.Parent!.TagIds!.Contains(5)).ToQueryPlanAsync();
        var with = await context.Pages.Where(p => p.Parent!.TagIds!.Contains(5)).ToQueryPlanAsync();

        Assert.Contains("""<IsNull><FieldRef Name="Parent_owshiddenversion" /></IsNull>""", without.Steps[1].Caml);
        Assert.DoesNotContain("<IsNull>", with.Steps[1].Caml);
    }

    public static TheoryData<Expression<Func<Page, bool>>> Refused()
    {
        var link = new FieldUrlValue("https://contoso.com");
        List<int> ids = [1, 2];
        var other = 1;
        return new()
        {
            p => p.Link == link,
            p => p.Link!.Url == "https://contoso.com",
            p => p.Crew == ids,
            p => p.Crew!.Count > 1,
            p => p.Crew!.Any(c => c != 1),
            p => p.Crew!.Any(c => c > 1),
            p => p.Crew!.Any(c => c == 1 && ids.Contains(c)),
            p => p.Crew!.Any(c => c == p.ParentId),

            // These ask about another value than the one that Any gives them, which no item decides.
            p => p.Crew!.Any(c => ids.Contains(other)),
            p => p.Crew!.Any(c => other == 1),
            p => p.Crew!.All(c => c == 1),
            p => p.Colors!.Contains(null!),
            p => p.Colors!.Any(c => c.StartsWith("R")),
        };
    }

    [Theory]
    [MemberData(nameof(Refused))]
    public async Task Any_other_condition_on_them_throws(Expression<Func<Page, bool>> filter)
    {
        await using var context = Context();

        await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.Where(filter).ToListAsync());
    }

    private sealed record Search(string Owner);

    /// <summary>
    /// C# compares an object with a text by what it is, and not by what it prints itself as, which may be personal. A text is one also where the filter knows it as an object.
    /// </summary>
    [Fact]
    public async Task An_object_that_is_no_text_is_refused_and_not_sent_as_the_text_of_it()
    {
        await using var context = Context();
        List<object> objects = [new Search("Kirsten")];
        List<object> texts = ["Kirsten"];

        foreach (var filter in new Expression<Func<Page, bool>>[] { IsTitle(objects[0]), p => objects.Contains(p.Title!), p => p.Colors!.Any(c => objects.Contains(c)) })
        {
            var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.Where(filter).ToListAsync());

            Assert.Contains("holds text, and is compared with an object of type Search; compare it with a string", error.Message);
            Assert.DoesNotContain("Kirsten", error.Message);
        }

        foreach (var filter in new Expression<Func<Page, bool>>[] { IsTitle(texts[0]), p => texts.Contains(p.Title!), p => p.Colors!.Any(c => texts.Contains(c)) })
        {
            Assert.Contains(">Kirsten</Value>", Assert.Single((await context.Pages.Where(filter).ToQueryPlanAsync()).Steps).Caml);
        }

        static Expression<Func<Page, bool>> IsTitle(object value)
        {
            var page = Expression.Parameter(typeof(Page), "p");
            return Expression.Lambda<Func<Page, bool>>(Expression.Equal(Expression.Constant(value, typeof(object)), Expression.Property(page, nameof(Page.Title))), page);
        }
    }

    [Fact]
    public async Task What_can_be_asked_of_several_values_is_said_where_something_else_is()
    {
        await using var context = Context();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Pages.Where(p => p.Crew!.Any(who => who > 5)).ToListAsync());

        Assert.Contains("column 'Crew' holds several values", error.Message);
        Assert.Contains("Any(who => values.Contains(who))", error.Message);
    }
}
