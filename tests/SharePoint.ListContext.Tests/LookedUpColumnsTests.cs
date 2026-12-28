using Microsoft.Extensions.Logging;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What a column beside twelve lookups, as many as SharePoint looks up for one query, takes: nothing more where it is not looked up, which
/// the type of its property alone may not tell, and else a request more. The fake refuses a request that has a thirteenth looked up.
/// </summary>
public sealed class LookedUpColumnsTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/customer-1";

    [Fact]
    public async Task A_field_value_of_any_kind_counts_where_its_column_is_a_lookup_and_not_where_it_is_a_hyperlink()
    {
        var (lookups, onLookup) = Beside<IFieldValue>(FieldType.Lookup, new Projected(21, "Contoso"));
        var (links, onLink) = Beside<IFieldValue>(FieldType.URL, new FieldUrlValue("https://contoso.com"));
        await using var _1 = onLookup;
        await using var _2 = onLink;

        Assert.Equal("Contoso", Assert.IsType<Projected>((await onLookup.Items.SingleAsync()).Value).LookupValue);
        Assert.Equal("https://contoso.com", Assert.IsType<FieldUrlValue>((await onLink.Items.SingleAsync()).Value).Url);
        await onLink.Items.Where(i => i.Value != null).OrderBy(i => i.L01).Select(i => i.L02).ToListAsync();

        Assert.Equal((2, 2), (lookups.CamlRequests.Count(), links.CamlRequests.Count()));
        Assert.DoesNotContain("threshold", (await onLink.Items.ToQueryPlanAsync()).ToString());
    }

    [Fact]
    public async Task A_term_counts()
    {
        var (gateway, context) = Beside<IFieldTaxonomyValue>(FieldType.Invalid, new StubTermValue(Guid.NewGuid(), "Cloud"), typeAsString: "TaxonomyFieldType");
        await using var _1 = context;

        Assert.Equal("Cloud", (await context.Items.SingleAsync()).Value!.Label);
        Assert.Equal(2, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task In_the_library_s_own_types_lookups_and_terms_count_too_and_a_hyperlink_does_not()
    {
        var term = Guid.NewGuid();
        await TakesAsync(2, new LookupItemValue(21, "Contoso"), FieldType.Lookup, new Projected(21, "Contoso"));
        await TakesAsync<IReadOnlyList<LookupItemValue>>(2, [new(21, "Contoso")], FieldType.Lookup, new FieldValueCollection([new Projected(21, "Contoso")]), holdsSeveral: true);
        await TakesAsync(2, new TermValue(term, "Cloud"), FieldType.Invalid, new FieldTaxonomyValue(term, "Cloud"), typeAsString: "TaxonomyFieldType");
        await TakesAsync<IReadOnlyList<TermValue>>(
            2, [new(term, "Cloud")], FieldType.Invalid, new FieldValueCollection([new FieldTaxonomyValue(term, "Cloud")]), holdsSeveral: true, typeAsString: "TaxonomyFieldTypeMulti");
        await TakesAsync(1, new HyperlinkValue("https://contoso.com", "Contoso"), FieldType.URL, new FieldUrlValue("https://contoso.com", "Contoso"));

        static async Task TakesAsync<T>(int requests, T read, FieldType type, object value, bool holdsSeveral = false, string? typeAsString = null)
        {
            var (gateway, context) = Beside<T>(type, value, holdsSeveral, typeAsString);
            await using var _1 = context;

            Assert.Equal(read, (await context.Items.SingleAsync()).Value);
            Assert.Equal((typeof(T), requests), (typeof(T), gateway.CamlRequests.Count()));
        }
    }

    /// <summary>SharePoint gives several of its own columns as text, but calls them lookups. It does not count them (verified on a tenant).</summary>
    [Fact]
    public async Task A_text_does_not_count_though_SharePoint_calls_its_column_a_lookup_such_as_FileRef()
    {
        var (_, context) = Beside<string>(FieldType.Lookup, "/sites/customer-1/Lists/Items/1_.000");
        await using var _1 = context;

        Assert.Equal(1, (await context.Items.ToQueryPlanAsync()).ExpectedRequests);
    }

    [Fact]
    public async Task One_user_id_from_a_column_for_several_people_counts_since_they_are_looked_up_however_they_are_read()
    {
        var (gateway, context) = Beside<int?>(FieldType.User, new FieldValueCollection([new FieldUserValue(21)]), holdsSeveral: true);
        await using var _1 = context;

        var plan = await context.Items.ToQueryPlanAsync();
        var item = await context.Items.SingleAsync();

        Assert.Equal((21, 12), (item.Value, item.L12!.LookupId));
        Assert.Contains("SharePoint would look up as many as 13 columns for the step, more than its limit of 12, so L12 is fetched by ID", plan.ToString());
        Assert.DoesNotContain("LookupId", gateway.CamlRequests.First().ViewXml);
    }

    [Fact]
    public async Task Whether_a_column_holds_any_of_several_values_is_told_without_a_look_up()
    {
        var (gateway, context) = Beside<IReadOnlyList<int>>(FieldType.User, new FieldValueCollection([new FieldUserValue(21)]), holdsSeveral: true);
        await using var _1 = context;

        await context.Items.Where(i => i.Value!.Any())
            .Select(i => new { i.L01, i.L02, i.L03, i.L04, i.L05, i.L06, i.L07, i.L08, i.L09, i.L10, i.L11, i.L12 }).ToListAsync();

        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task The_ids_of_a_lookup_with_several_values_count_and_the_log_names_the_property_that_holds_them()
    {
        var (gateway, context) = Beside<string>(FieldType.Lookup, new FieldValueCollection([new FieldLookupValue(3)]), holdsSeveral: true);
        await using var _1 = context;
        gateway.AddList(Site, "Lists/Tags").Column("Title", FieldType.Text);
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log));
        await using var tagged = new TaggedContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Site)).UseGateway(gateway).UseLoggerFactory(loggerFactory));

        var item = await tagged.Items.SingleAsync();

        Assert.Equal([3], item.TagIds);
        Assert.Equal(
            "Ran a query on List Lists/Items. Requests sent: 2. Items: 1. Fetched separately: TagIds (SharePoint looks up at most 12 columns for one query).",
            Assert.Single(log.Queries));
    }

    public sealed class Tag { public int Id { get; set; } public string? Title { get; set; } }

    public sealed class TaggedItem : Twelve
    {
        public IReadOnlyList<int>? TagIds { get; set; }
        public IReadOnlyList<Tag>? Tags { get; set; }
    }

    public sealed class TaggedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<TaggedItem> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Tag>().ToList("Lists/Tags").InSiteRole("CustomerSite");
            model.Entity<TaggedItem>().ToList("Lists/Items").InSiteRole("CustomerSite").HasMany(i => i.Tags).ViaLookup("Value");
        }
    }

    public abstract class Twelve
    {
        public int Id { get; set; }

        /// <summary>For all its type tells it may be a user id, so the List's schema is asked.</summary>
        public int? Number { get; set; }
        public IFieldLookupValue? L01 { get; set; }
        public IFieldLookupValue? L02 { get; set; }
        public IFieldLookupValue? L03 { get; set; }
        public IFieldLookupValue? L04 { get; set; }
        public IFieldLookupValue? L05 { get; set; }
        public IFieldLookupValue? L06 { get; set; }
        public IFieldLookupValue? L07 { get; set; }
        public IFieldLookupValue? L08 { get; set; }
        public IFieldLookupValue? L09 { get; set; }
        public IFieldLookupValue? L10 { get; set; }
        public IFieldLookupValue? L11 { get; set; }
        public IFieldLookupValue? L12 { get; set; }
    }

    /// <summary>Twelve lookups read for what they show, and the column under test.</summary>
    public sealed class Item<T> : Twelve
    {
        public T? Value { get; set; }
    }

    public sealed class ItemsContext<T>(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Item<T>> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Item<T>>().ToList("Lists/Items").InSiteRole("CustomerSite");
    }

    /// <summary>A List of one item, and a context that reads the column under test as a <typeparamref name="T"/>.</summary>
    private static (FakeSharePointGateway Gateway, ItemsContext<T> Context) Beside<T>(
        FieldType type, object value, bool holdsSeveral = false, string? typeAsString = null)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Site, "Lists/Items").Column("Number", FieldType.Number).Column("Value", type, holdsSeveral, typeAsString);
        list.ServesLikeSharePoint = true;
        var lookups = Enumerable.Range(1, 12).ToDictionary(i => $"L{i:00}", i => (object?)new Projected(i, $"Item {i}"));
        foreach (var name in lookups.Keys)
        {
            list.Column(name, FieldType.Lookup);
        }

        list.Row(1, [("Value", value), .. lookups.Select(lookup => (lookup.Key, lookup.Value))]);
        return (gateway, new ItemsContext<T>(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Site)).UseGateway(gateway)));
    }
}
