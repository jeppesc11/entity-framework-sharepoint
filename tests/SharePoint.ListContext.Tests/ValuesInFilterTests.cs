using System.Linq.Expressions;
using System.Xml.Linq;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters that ask a condition of each value in a list that is known before the query runs, as a search box with several words does:
/// <c>words.Any(w => p.Title!.Contains(w))</c>, and <c>All</c> for each of them.
/// </summary>
public sealed class ValuesInFilterTests
{
    private const string Chairs = """<Contains><FieldRef Name="Title" /><Value Type="Text">chairs</Value></Contains>""";
    private const string Lamps = """<Contains><FieldRef Name="Title" /><Value Type="Text">lamps</Value></Contains>""";

    private static readonly string[] Words = ["chairs", "lamps"];

    private sealed record Pair(string Title, int Supplier);

    private static readonly Pair[] Pairs = [new("chairs", 6), new("lamps", 7)];

    [Fact]
    public async Task Any_joins_the_condition_on_each_value_by_Or_and_All_by_And()
    {
        Assert.Equal($"<Or>{Chairs}{Lamps}</Or>", await WhereOfAsync(c => c.Products.Where(p => Words.Any(w => p.Title!.Contains(w)))));
        Assert.Equal($"<And>{Chairs}{Lamps}</And>", await WhereOfAsync(c => c.Products.Where(p => Words.All(w => p.Title!.Contains(w)))));
    }

    /// <summary>.NET's analyzers advise a <c>char</c> for a text of one character.</summary>
    [Fact]
    public async Task A_char_is_looked_for_as_the_text_of_it()
    {
        var letter = 'a';

        Assert.Equal(await WhereOfAsync(c => c.Products.Where(p => p.Title!.StartsWith("a"))), await WhereOfAsync(c => c.Products.Where(p => p.Title!.StartsWith('a'))));
        Assert.Equal(await WhereOfAsync(c => c.Products.Where(p => p.Title!.Contains("a"))), await WhereOfAsync(c => c.Products.Where(p => p.Title!.Contains(letter))));
        Assert.Contains("write p.Title!.Contains('a')", await RefusalOfAsync(c => c.Products.Where(p => p.Title!.Contains('a', StringComparison.Ordinal))));
    }

    [Fact]
    public async Task For_no_values_Any_finds_nothing_and_All_finds_everything()
    {
        string[] none = [];

        Assert.Equal("""<IsNull><FieldRef Name="ID" /></IsNull>""", await WhereOfAsync(c => c.Products.Where(p => none.Any(w => p.Title!.Contains(w)))));
        Assert.Null(await WhereOfAsync(c => c.Products.Where(p => none.All(w => p.Title!.Contains(w)))));
        Assert.Null(await WhereOfAsync(c => c.Products.Where(p => !none.Any(w => p.Title == w))));
        Assert.Equal("""<IsNull><FieldRef Name="ID" /></IsNull>""", await WhereOfAsync(c => c.Products.Where(p => !none.All(w => p.Title == w))));
    }

    [Fact]
    public async Task Negated_they_ask_the_opposite_of_each_value()
    {
        Assert.Equal(
            await WhereOfAsync(c => c.Products.Where(p => p.Title != "chairs" && p.Title != "lamps")),
            await WhereOfAsync(c => c.Products.Where(p => !Words.Any(w => p.Title == w))));
        Assert.Equal(
            await WhereOfAsync(c => c.Products.Where(p => p.Title != "chairs" || p.SupplierId != 6)),
            await WhereOfAsync(c => c.Products.Where(p => !Pairs.Take(1).All(pair => p.Title == pair.Title && p.SupplierId == pair.Supplier))));
    }

    /// <summary>However it is written that a column equals one of some values, it is one condition for each 500 of them, as it is with <c>Contains</c>.</summary>
    [Fact]
    public async Task Any_that_compares_a_column_with_each_value_is_sent_as_Contains()
    {
        var ids = Enumerable.Range(1, 600).ToList();
        var asContains = await WhereOfAsync(c => c.Products.Where(p => ids.Contains(p.Id)));
        string?[] titles = ["chairs", null];

        Assert.Equal(500, XElement.Parse(asContains!).Descendants("Value").Count());
        Assert.Equal(asContains, await WhereOfAsync(c => c.Products.Where(p => ids.Any(id => id == p.Id))));
        Assert.Equal(asContains, await WhereOfAsync(c => c.Products.Where(p => ids.Select(id => new Pair("", id)).Any(pair => p.Id == pair.Supplier))));
        Assert.Equal(asContains, await WhereOfAsync(c => c.Products.Where(p => !ids.All(id => p.Id != id))));
        Assert.Equal(
            await WhereOfAsync(c => c.Products.Where(p => ids.Contains(p.Supplier!.Id))),
            await WhereOfAsync(c => c.Products.Where(p => ids.Any(id => p.Supplier!.Id == id))));
        Assert.Equal(
            await WhereOfAsync(c => c.Products.Where(p => titles.Contains(p.Title))),
            await WhereOfAsync(c => c.Products.Where(p => titles.Any(title => title == p.Title))));
    }

    /// <summary>The ids may stand in the items that a query before this one has read, and be compared with a lookup that can be empty.</summary>
    [Fact]
    public async Task Any_of_items_in_memory_whose_id_a_lookup_holds_is_sent_as_Contains()
    {
        List<Supplier> suppliers = [new() { Id = 6 }, new() { Id = 7 }];
        int[] ids = [6, 7];

        var expected = await WhereOfAsync(c => c.Products.Where(p => ids.Contains(p.SupplierId!.Value)));
        Assert.Equal(expected, await WhereOfAsync(c => c.Products.Where(p => suppliers.Any(s => s.Id == p.SupplierId))));
        Assert.Equal(expected, await WhereOfAsync(c => c.Products.Where(p => suppliers.Any(s => p.Supplier!.Id == s.Id))));
    }

    [Fact]
    public async Task All_ids_that_a_lookup_is_to_hold_are_asked_for_as_by_a_Where_for_each()
    {
        int[] ids = [5, 8, 9];

        Assert.Equal(
            await WhereOfAsync(c => ids.Aggregate((IListQueryable<Product>)c.Products, (query, id) => query.Where(p => p.CategoryIds!.Contains(id)))),
            await WhereOfAsync(c => c.Products.Where(p => ids.All(id => p.CategoryIds!.Contains(id)))));
    }

    [Fact]
    public async Task The_condition_can_use_several_properties_of_each_value_and_a_related_column() =>
        Assert.Equal(
            await WhereOfAsync(c => c.Products.Where(p => (p.Title == "chairs" && p.Supplier!.Title == "S6") || (p.Title == "lamps" && p.Supplier!.Title == "S7"))),
            await WhereOfAsync(c => c.Products.Where(p => Pairs.Any(pair => p.Title == pair.Title && p.Supplier!.Title == "S" + pair.Supplier))));

    [Fact]
    public async Task One_can_be_inside_another_and_inside_a_condition_on_the_items_of_a_lookup()
    {
        string[][] groups = [["a", "b"], ["c"]];

        Assert.Equal(
            await WhereOfAsync(c => c.Products.Where(p => (p.Title!.Contains("a") || p.Title!.Contains("b")) && p.Title!.Contains("c"))),
            await WhereOfAsync(c => c.Products.Where(p => groups.All(group => group.Any(w => p.Title!.Contains(w))))));

        var expected = await WhereOfAsync(c => c.Products.Where(p => p.Categories!.Any(i => i.Title!.Contains("chairs") || i.Title!.Contains("lamps"))));
        Assert.Equal($"<Or>{Chairs}{Lamps}</Or>", expected);
        Assert.Equal(expected, await WhereOfAsync(c => c.Products.Where(p => p.Categories!.Any(i => Words.Any(w => i.Title!.Contains(w))))));
        Assert.Equal(expected, await WhereOfAsync(c => c.Products.Where(p => Words.Any(w => p.Categories!.Any(i => i.Title!.Contains(w))))));

        int[] ids = [5, 8];
        Assert.Equal(
            await WhereOfAsync(c => c.Products.Where(p => p.CategoryIds!.Any(id => ids.Contains(id)))),
            await WhereOfAsync(c => c.Products.Where(p => p.Categories!.Any(i => ids.Any(id => i.Id == id)))));
    }

    [Fact]
    public async Task What_comes_after_a_guard_is_not_asked_where_the_guard_decides()
    {
        string[]? none = null;
        string?[] some = ["chairs", null];

        Assert.Null(await WhereOfAsync(c => c.Products.Where(p => none == null || none.Any(w => p.Title!.Contains(w)))));
        Assert.Equal($"<Or>{Chairs}{Lamps}</Or>", await WhereOfAsync(c => c.Products.Where(p => Words.Length == 0 || Words.Any(w => p.Title!.Contains(w)))));
        Assert.Equal(Chairs, await WhereOfAsync(c => c.Products.Where(p => some.Any(w => w != null && p.Title!.Contains(w)))));
    }

    [Fact]
    public async Task A_refused_condition_is_shown_as_it_is_written_without_the_values()
    {
        var words = new[] { "Kirsten", "Bodil" };

        var negated = await RefusalOfAsync(c => c.Products.Where(p => !words.Any(w => p.Title!.Contains(w))));
        Assert.Contains("words.Any(w => p.Title.Contains(w))", negated);
        Assert.Contains("'p.Title.Contains(w)' cannot be translated (CAML cannot negate Contains", negated);

        var inside = await RefusalOfAsync(c => c.Products.Where(p => words.Any(w => p.Categories!.Any(i => !i.Title!.StartsWith(w)))));
        Assert.Contains("'i.Title.StartsWith(w)' cannot be translated", inside);

        var worked = await RefusalOfAsync(c => c.Products.Where(p => words.All(w => p.Title!.Equals(w))));
        Assert.Contains("write p.Title == w", worked);

        Assert.All([negated, inside, worked], message => Assert.False(message.Contains("Kirsten", StringComparison.Ordinal) || message.Contains("Bodil", StringComparison.Ordinal), message));
    }

    [Fact]
    public async Task A_list_that_is_null_or_has_no_text_to_look_for_is_refused_with_what_to_do()
    {
        string[]? words = null;
        string?[] some = ["chairs", null];

        Assert.Contains("the list words is null; write words == null || ... where that is to find every item, or give an empty list to find none",
            await RefusalOfAsync(c => c.Products.Where(p => words!.Any(w => p.Title!.Contains(w)))));
        Assert.Contains("the list words is null; give an empty list to find every item",
            await RefusalOfAsync(c => c.Products.Where(p => words!.All(w => p.Title!.Contains(w)))));
        Assert.Contains("one of the texts to look for is null; leave it out of the list",
            await RefusalOfAsync(c => c.Products.Where(p => some.Any(w => p.Title!.Contains(w!)))));
    }

    /// <summary>After a <c>!</c>, an empty list finds every item where it found none, so whoever is told otherwise may get the whole List.</summary>
    [Fact]
    public async Task After_a_not_the_opposite_is_said_of_what_an_empty_list_finds()
    {
        const string FindsAll = "is null; give an empty list to find every item";
        string[]? words = null;
        List<int>? ids = null;

        Assert.Contains(FindsAll, await RefusalOfAsync(c => c.Products.Where(p => !ids!.Contains(p.Id))));
        Assert.Contains(FindsAll, await RefusalOfAsync(c => c.Products.Where(p => !words!.Any(w => p.Title == w))));
        Assert.Contains("or give an empty list to find none", await RefusalOfAsync(c => c.Products.Where(p => !words!.All(w => p.Title == w))));
    }

    /// <summary>C# makes a span of an array by itself. Of a text it does only if it is told to, and .NET cannot evaluate a span on its own.</summary>
    [Fact]
    public async Task A_text_that_is_cast_to_a_span_is_refused_as_any_other_that_is_asked_for_a_part_of_a_column()
    {
        var ids = new[] { 6, 7 };

        Assert.Contains("cannot be translated", await RefusalOfAsync(c => c.Products.Where(p => ((ReadOnlySpan<char>)"abc").Contains(p.Title![0]))));
        Assert.Equal(await WhereOfAsync(c => c.Products.Where(p => ids.Contains(p.Id))), await WhereOfAsync(c => c.Products.Where(p => ((ReadOnlySpan<int>)ids).Contains(p.Id))));
    }

    [Fact]
    public async Task More_values_than_SharePoint_takes_conditions_are_refused()
    {
        var words = Enumerable.Range(1, 5000).Select(number => $"word {number}").ToList();

        Assert.Contains(" 5000 conditions", await RefusalOfAsync(c => c.Products.Where(p => words.Any(w => p.Title!.Contains(w)))));
        Assert.Contains(" 5000 conditions", await RefusalOfAsync(c => c.Products.Where(p => p.Categories!.Any(i => words.All(w => i.Title!.Contains(w))))));
        Assert.Contains(" 5000 conditions", await RefusalOfAsync(c => c.Products.Where(p => words.Any(w => p.Categories!.Any(i => i.Title!.Contains(w))))));
    }

    /// <summary>Its own refusal would have the filter in it, which would be as long, and once that part is mended the filter still has too many.</summary>
    [Fact]
    public async Task So_is_a_filter_of_too_many_parts_one_of_which_cannot_be_translated()
    {
        var product = Expression.Parameter(typeof(Product), "p");
        var title = Expression.Property(product, nameof(Product.Title));
        var endsWith = Expression.Call(title, nameof(string.EndsWith), null, Expression.Constant("z"));

        Assert.Contains(" 5001 conditions", await RefusalOfAsync(c => c.Products.Where(WithTitles(5000))));
        Assert.Contains("CAML has no equivalent", await RefusalOfAsync(c => c.Products.Where(WithTitles(499))));

        Expression<Func<Product, bool>> WithTitles(int count) => Expression.Lambda<Func<Product, bool>>(
            Enumerable.Range(1, count).Select(number => (Expression)Expression.Equal(title, Expression.Constant($"no {number}"))).Append(endsWith).Aggregate(Expression.OrElse), product);
    }

    /// <summary>The message a query is refused with, before anything is sent.</summary>
    private static async Task<string> RefusalOfAsync<T>(Func<CatalogContext, IListQueryable<T>> query)
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => Task.Run(() => query(context).ToListAsync()));
        Assert.Empty(gateway.Requests);
        return error.Message;
    }

    /// <summary>What stands in the <c>Where</c> of the query's first step; <c>null</c> for one without.</summary>
    private static async Task<string?> WhereOfAsync<T>(Func<CatalogContext, IListQueryable<T>> query)
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var plan = await query(context).ToQueryPlanAsync();

        return XElement.Parse(plan.Steps[0].Caml).Descendants("Where").SingleOrDefault()?.Elements().Single().ToString(SaveOptions.DisableFormatting);
    }
}
