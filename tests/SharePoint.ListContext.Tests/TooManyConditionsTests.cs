using System.Linq.Expressions;
using System.Net;
using System.Xml.Linq;
using PnP.Core;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Filters with more conditions than SharePoint takes. Each may be nested one deeper than the last, so what goes down into them one by one uses up the stack, and that ends the
/// process: a test that goes red here may end the whole run.
/// </summary>
public sealed class TooManyConditionsTests
{
    [Fact]
    public async Task A_Where_for_each_of_5000_values_is_refused_and_nothing_is_sent()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        IListQueryable<ProjectRequest> rest = context.ProjectRequests;
        foreach (var title in Enumerable.Range(1, 5000).Select(number => $"No {number}"))
        {
            rest = rest.Where(r => r.Title != title);
        }

        // Each asks for the items without a title too, as C# does.
        await AssertRefusedAsync(rest, conditions: 10_000);

        Assert.Empty(gateway.Requests);
    }

    [Theory]
    [MemberData(nameof(WaysToJoin))]
    public async Task One_condition_of_5000_parts_is_refused_and_nothing_is_sent(string way, Func<Expression, Expression, int, Expression> join)
    {
        _ = way;
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await AssertRefusedAsync(context.ProjectRequests.Where(OfParts(5000, (ProjectRequest r) => r.Id, number => number, join)), conditions: 5000);

        Assert.Empty(gateway.Requests);
    }

    [Theory]
    [MemberData(nameof(WaysToJoin))]
    public async Task One_condition_of_500_parts_is_sent(string way, Func<Expression, Expression, int, Expression> join)
    {
        _ = way;
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);

        await Task.Run(() => context.Products.Where(OfParts(500, (Product p) => p.Id, number => number, join)).ToListAsync());
        await Task.Run(() => context.Products.Where(Any(nameof(Product.Categories), OfParts(500, (ProductCategory c) => c.Rank, number => number, join))).ToListAsync());

        Assert.Equal([500, 500], gateway.CamlRequests.Select(request => XElement.Parse(request.ViewXml).Descendants("Where").Descendants("Eq").Count()));
    }

    [Fact]
    public async Task None_of_20000_ids_of_a_lookup_with_several_values_is_refused_and_nothing_is_sent()
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var ids = Enumerable.Range(1, 20_000).ToList();

        await AssertRefusedAsync(context.Products.Where(p => !p.CategoryIds!.Any(id => ids.Contains(id))), conditions: 20_000);
        await AssertRefusedAsync(context.Products.Where(p => !p.Categories!.Any(c => ids.Contains(c.Id))), conditions: 20_000);

        Assert.Empty(gateway.Requests);
    }

    [Theory]
    [MemberData(nameof(WaysToJoin))]
    public async Task One_condition_of_20000_parts_on_the_items_of_a_lookup_is_refused_and_nothing_is_sent(string way, Func<Expression, Expression, int, Expression> join)
    {
        _ = way;
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var ranks = OfParts(20_000, (ProductCategory c) => c.Rank, number => number, join);

        await AssertRefusedAsync(context.Products.Where(Any(nameof(Product.Categories), ranks)), conditions: 20_000);

        Assert.Empty(gateway.Requests);
    }

    /// <summary>They are one condition for each 500, as those of a <c>Contains</c> are.</summary>
    [Fact]
    public async Task One_of_5000_ids_compared_one_by_one_is_asked_for_in_ten_requests()
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var isOne = OfParts(5000, (int id) => id, number => number, (all, part, _) => Expression.OrElse(all, part));
        var hasOne = OfParts(5000, (ProductCategory c) => c.Id, number => number, (all, part, _) => Expression.OrElse(all, part));

        await Task.Run(() => context.Products.Where(Any(nameof(Product.CategoryIds), isOne)).ToListAsync());
        await Task.Run(() => context.Products.Where(Any(nameof(Product.Categories), hasOne)).ToListAsync());

        Assert.Equal(20, gateway.CamlRequests.Count());
    }

    /// <summary>What a query does with the items that it finds changes nothing, nor how they are asked for.</summary>
    [Fact]
    public async Task Whatever_else_is_asked_of_the_items_the_conditions_are_refused()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        IListQueryable<ProjectRequest> rest = context.ProjectRequests.OrderBy(r => r.Title);
        foreach (var id in Enumerable.Range(1, 5000))
        {
            rest = rest.Where(r => r.Id != id);
        }

        await AssertRefusedAsync(() => rest.Where(r => r.Budget > 1).OrderBy(r => r.Budget).Select(r => new { r.Title }).Take(5).ToListAsync(), conditions: 5001);
        await AssertRefusedAsync(() => rest.FirstOrDefaultAsync(r => r.Budget > 1), conditions: 5001);
        await AssertRefusedAsync(() => rest.ToQueryPlanAsync(), conditions: 5000);
        await AssertRefusedAsync(async () => await rest.AsAsyncEnumerable().GetAsyncEnumerator().MoveNextAsync(), conditions: 5000);

        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task None_of_20000_values_is_refused_and_nothing_is_sent()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var numbers = Enumerable.Range(1, 20_000).ToList();
        var titles = numbers.Select(number => $"No {number}").ToList();

        await AssertRefusedAsync(context.ProjectRequests.Where(r => !numbers.Contains(r.Id)), conditions: 20_000);
        await AssertRefusedAsync(context.ProjectRequests.Where(r => !titles.Contains(r.Title!)), conditions: 40_000);

        Assert.Empty(gateway.Requests);
    }

    /// <summary>A condition that an empty title meets too is sent as two. Inside an Or, one that a lookup with several values holds one of some ids is one for each.</summary>
    [Fact]
    public async Task Conditions_count_as_they_are_sent()
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var ids = Enumerable.Range(1, 600).ToList();
        var titles = ids.Select(number => $"No {number}").ToList();
        var few = titles.Take(249).Aggregate((IListQueryable<Product>)context.Products, (query, title) => query.Where(p => p.Title != title));
        var rest = few.Where(p => p.Title != "No 250");

        await rest.ToListAsync();
        await AssertRefusedAsync(rest.Where(p => p.Id > 1), conditions: 501);
        await AssertRefusedAsync(few.Where(p => titles.Contains(p.Title!) && p.Id > 1), conditions: 501); // One for each 500 titles.
        await AssertRefusedAsync(context.Products.Where(p => p.Title == "a" || p.CategoryIds!.Any(id => ids.Contains(id))), conditions: 601, insteadOf: "ProductCategories");
        await AssertRefusedAsync(
            context.Products.Where(p => p.Supplier!.Title == "a" && p.Id > 1 && (p.Title == "a" || p.CategoryIds!.Any(id => ids.Contains(id)))), conditions: 603, insteadOf: "ProductCategories");

        Assert.Single(gateway.CamlRequests);
    }

    /// <summary>A condition on the related item of a lookup runs on that item's List, before the query itself.</summary>
    [Fact]
    public async Task Those_of_a_Reverse_Walk_count_as_they_are_sent_too()
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var ids = Enumerable.Range(1, 600).ToList();

        await AssertRefusedAsync(context.Products.Where(p => p.Categories!.Any(c => c.Title == "a") && p.CategoryIds!.Any(id => ids.Contains(id))), conditions: 601, insteadOf: "ProductCategories");

        Assert.Empty(gateway.CamlRequests);
    }

    /// <summary>To use Contains on the values, as is advised for others, is what the filter does already.</summary>
    [Fact]
    public async Task For_one_of_many_ids_of_a_related_item_or_of_many_choices_the_error_does_not_advise_what_is_written()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Relations.CustomerSiteUrl, "Lists/Bundles").Column("Parts", FieldType.Lookup, allowsMultipleValues: true)
            .Column("Colors", FieldType.MultiChoice);
        gateway.AddList(Relations.CustomerSiteUrl, "Lists/Lines").Column("Bundle", FieldType.Lookup);
        await using var context = new BundlesContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Relations.CustomerSiteUrl)).UseGateway(gateway));
        var ids = Enumerable.Range(1, 600).ToList();
        var colors = ids.Select(id => $"Color {id}").ToList();

        Assert.Equal(2, (await context.Bundles.Where(b => b.PartsIds!.Any(id => ids.Contains(id))).ToQueryPlanAsync()).ExpectedRequests);
        await AssertRefusedAsync(context.Lines.Where(l => l.Bundle!.PartsIds!.Any(id => ids.Contains(id))), conditions: 600, insteadOf: "Parts");
        await AssertRefusedAsync(context.Bundles.Where(b => b.Colors!.Any(color => colors.Contains(color))), conditions: 600, insteadOf: "Colors");
        Assert.Empty(gateway.CamlRequests);
    }

    private sealed class Part
    {
        public int Id { get; set; }
    }

    private sealed class Bundle
    {
        public int Id { get; set; }
        public List<int>? PartsIds { get; set; }
        public List<Part>? Parts { get; set; }
        public IReadOnlyList<string>? Colors { get; set; }
    }

    private sealed class Line
    {
        public int Id { get; set; }
        public int? BundleId { get; set; }
        public Bundle? Bundle { get; set; }
    }

    private sealed class BundlesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Bundle> Bundles { get; set; } = null!;
        public ListSet<Line> Lines { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Part>().ToList("Lists/Parts").InSiteRole("CustomerSite");
            model.Entity<Bundle>().ToList("Lists/Bundles").InSiteRole("CustomerSite").HasMany(b => b.Parts).ViaLookup("Parts", b => b.PartsIds);
            model.Entity<Line>().ToList("Lists/Lines").InSiteRole("CustomerSite").HasOne(l => l.Bundle).ViaLookup("Bundle", l => l.BundleId);
        }
    }

    [Theory]
    [InlineData(101)]
    [InlineData(500)]
    public async Task A_query_of_many_conditions_that_SharePoint_refuses_tells_how_many_and_what_to_write_instead(int conditions)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.RefusesQueriesWith = "Cannot complete this action.";
        await using var context = sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => WithoutIds(context.Notes, conditions).ToListAsync());

        Assert.Contains("on List Lists/Notes on Site https://contoso.sharepoint.com/sites/a (Entity 'Note')", error.Message);
        Assert.Contains($"has {conditions} conditions", error.Message);
        Assert.Contains("For \"one of these\", use Contains", error.Message);
        Assert.Contains("For \"none of these\", read the columns you need, and leave the items out in memory", error.Message);
        Assert.InRange(error.Message.Length, 0, 700);
        Assert.Contains("Cannot complete this action", Assert.IsType<CsomServiceException>(error.InnerException).ToString());
    }

    /// <summary>What cannot be split goes in one request, and SharePoint then refuses 1,800 texts, or 2,100 ids of a lookup (verified on a tenant).</summary>
    [Theory]
    [InlineData("ordered", 1600)]
    [InlineData("alternative", 1601)]
    [InlineData("two lists", 2000)]
    [InlineData("beside related items", 2000)]
    public async Task A_query_of_many_values_that_SharePoint_refuses_tells_how_many_and_to_ask_for_them_in_parts(string query, int values)
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        accounts.Row(1, ("Title", "a"));
        orders.RefusesQuery = _ => Refusal();
        await using var context = Accounts.Context(gateway);
        List<int> ids = [.. Enumerable.Range(1, 1600)], some = [.. ids.Take(400)], more = [.. Enumerable.Range(1, 1999)];
        var titles = ids.Select(id => $"No {id}").ToList();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => (query switch
        {
            "ordered" => context.Orders.Where(o => ids.Contains(o.AccountId!.Value)).OrderBy(o => o.Title),
            "alternative" => context.Orders.Where(o => titles.Contains(o.Title!) || o.Title!.StartsWith("b")),
            "two lists" => context.Orders.Where(o => titles.Contains(o.Title!) && some.Contains(o.Id)).OrderBy(o => o.Title),
            _ => context.Orders.Where(o => more.Contains(o.Id) && o.Account!.Revenue > 3),
        }).ToListAsync());

        Assert.Contains("on List Lists/Orders on Site https://contoso.sharepoint.com/sites/customer-1 (Entity 'SalesOrder')", error.Message);
        Assert.Contains($"names {values} values", error.Message);
        Assert.Contains("SharePoint takes some 1,500 texts or 2,000 ids in one query. Ask for fewer in each of several queries, and put together, and in order, what they find in memory", error.Message);
        Assert.IsAssignableFrom<PnPException>(error.InnerException);
    }

    /// <summary>SharePoint answers 308 conditions on the ids of a column that holds several, and refuses 312 (verified on a tenant). The limit of the library counts all alike.</summary>
    [Fact]
    public async Task None_of_many_ids_of_a_lookup_with_several_values_that_SharePoint_refuses_tells_how_many_it_takes()
    {
        var (gateway, products, _) = Catalog.Fake();
        products.RefusesQuery = _ => Refusal();
        await using var context = Catalog.Context(gateway);
        var ids = Enumerable.Range(1, 499).ToList();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Products.Where(p => !p.CategoryIds!.Any(id => ids.Contains(id))).ToListAsync());

        Assert.Contains("has 499 conditions", error.Message);
        Assert.Contains("Most are values of which column 'ProductCategories', which holds several, is to hold none", error.Message);
        Assert.Contains("SharePoint takes some 300 conditions on ids of such a column in one query", error.Message);
        Assert.Contains("leave the items out in memory", error.Message);
    }

    [Fact]
    public async Task One_of_many_ids_of_a_lookup_with_several_values_beside_an_alternative_tells_how_many_it_takes_too()
    {
        var (gateway, products, _) = Catalog.Fake();
        products.RefusesQuery = _ => Refusal();
        await using var context = Catalog.Context(gateway);
        var ids = Enumerable.Range(1, 400).ToList();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Products.Where(p => p.Title == "a" || p.CategoryIds!.Any(id => ids.Contains(id))).ToListAsync());

        Assert.Contains("has 401 conditions", error.Message);
        Assert.Contains("which holds several, is asked for one of", error.Message);
        Assert.Contains("SharePoint takes some 300 conditions on ids of such a column in one query", error.Message);
    }

    /// <summary>Of <c>&amp;&amp;</c> and <c>||</c> by turns there are no halves to make, so SharePoint refuses fewer of them than of others: 160 (verified on a tenant).</summary>
    [Theory]
    [InlineData(158, false)]
    [InlineData(160, true)]
    public async Task Conditions_joined_by_turns_that_SharePoint_refuses_are_said_to_be_nested_too_deep(int conditions, bool isTooDeep)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.RefusesQueriesWith = "Value does not fall within the expected range.";
        await using var context = sharePoint.CreateListContext();
        var byTurns = OfParts(conditions, (Note n) => n.Id, number => number, (all, part, number) => number % 2 == 0 ? Expression.OrElse(all, part) : Expression.AndAlso(all, part));

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Notes.Where(byTurns).ToListAsync());

        Assert.Equal(isTooDeep, error.Message.Contains(
            "Its conditions are nested 160 deep, more than the 158 that SharePoint takes: && and || are joined by turns there. A chain of one of them may be longer. " +
            "Join the filter otherwise, as (a && b) || (a && c) in place of a && (b || c), or ask in several queries, and put together what they find in memory.", StringComparison.Ordinal));
        Assert.Equal(!isTooDeep, error.Message.Contains($"has {conditions} conditions, which may be more than SharePoint takes", StringComparison.Ordinal));
    }

    private static SharePointRestServiceException Refusal() => new(ErrorType.SharePointRestServiceError, 500, "", []);

    [Fact]
    public async Task An_error_to_a_query_of_few_conditions_comes_out_as_PnP_Core_gives_it()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.RefusesQueriesWith = "Cannot complete this action.";
        await using var context = sharePoint.CreateListContext();

        await Assert.ThrowsAsync<CsomServiceException>(() => WithoutIds(context.Notes, 100).ToListAsync());
    }

    /// <summary>That the user has no access, for one, does not come of how the query is written.</summary>
    [Fact]
    public async Task An_error_that_is_not_about_the_query_comes_out_as_PnP_Core_gives_it()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.Refuses = url => url.EndsWith("ProcessQuery", StringComparison.Ordinal) ? (HttpStatusCode.Forbidden, null) : null;
        await using var context = sharePoint.CreateListContext();

        await Assert.ThrowsAsync<SharePointRestServiceException>(() => WithoutIds(context.Notes, 200).ToListAsync());
    }

    private static IListQueryable<Note> WithoutIds(IListQueryable<Note> notes, int count) =>
        Enumerable.Range(1, count).Aggregate(notes, (rest, id) => rest.Where(n => n.Id != id));

    /// <summary>How code that builds a condition from many parts nests them, given what it has so far, the next part and its number.</summary>
    public static TheoryData<string, Func<Expression, Expression, int, Expression>> WaysToJoin => new()
    {
        { "behind the others with ||, as C# reads a chain", (all, part, _) => Expression.OrElse(all, part) },
        { "behind the others with &&", (all, part, _) => Expression.AndAlso(all, part) },
        { "in front of the others with ||", (all, part, _) => Expression.OrElse(part, all) },
        { "in front of the others with &&", (all, part, _) => Expression.AndAlso(part, all) },
        { "behind the others with |", (all, part, _) => Expression.Or(all, part) },
        { "in front of the others with &", (all, part, _) => Expression.And(part, all) },
        { "with || and && by turns", (all, part, number) => number % 2 == 0 ? Expression.OrElse(all, part) : Expression.AndAlso(all, part) },
        { "in front with || and && by turns", (all, part, number) => number % 2 == 0 ? Expression.OrElse(part, all) : Expression.AndAlso(part, all) },
    };

    /// <summary>A condition that compares something of an item with each number from 1.</summary>
    private static Expression<Func<T, bool>> OfParts<T, TValue>(
        int count, Expression<Func<T, TValue>> compared, Func<int, TValue> valueOf, Func<Expression, Expression, int, Expression> join)
    {
        var condition = Enumerable.Range(1, count)
            .Select(number => (Expression)Expression.Equal(compared.Body, Expression.Constant(valueOf(number), typeof(TValue))))
            .Select((part, before) => (Part: part, Number: before + 1))
            .Aggregate((all, next) => (join(all.Part, next.Part, next.Number), next.Number));
        return Expression.Lambda<Func<T, bool>>(condition.Part, compared.Parameters);
    }

    /// <summary>That a product's column with several values has one that meets a condition.</summary>
    private static Expression<Func<Product, bool>> Any<T>(string several, Expression<Func<T, bool>> condition)
    {
        var product = Expression.Parameter(typeof(Product), "p");
        return Expression.Lambda<Func<Product, bool>>(
            Expression.Call(typeof(Enumerable), nameof(Enumerable.Any), [typeof(T)], Expression.Property(product, several), condition), product);
    }

    private static Task AssertRefusedAsync<T>(IListQueryable<T> query, int conditions, string? insteadOf = null) =>
        AssertRefusedAsync(() => query.ToListAsync(), conditions, insteadOf);

    /// <summary>
    /// Checks that a query is refused with the number of its conditions and what to write instead, but without the filter, which would be as long. It runs on a thread pool
    /// thread, whose stack is no larger than an application has.
    /// </summary>
    /// <param name="askAsync">Runs the query.</param>
    /// <param name="conditions">How many conditions it has.</param>
    /// <param name="insteadOf">The column with several values that it asks for one of too many; <c>null</c> for any other query.</param>
    private static async Task AssertRefusedAsync(Func<Task> askAsync, int conditions, string? insteadOf = null)
    {
        var error = await Assert.ThrowsAsync<NotSupportedException>(() => Task.Run(askAsync));

        Assert.Contains($" {conditions} conditions", error.Message);
        Assert.Contains("more than 500 is not sent", error.Message);
        if (insteadOf is not null)
        {
            Assert.Contains($"Most are values that column '{insteadOf}', which holds several, is asked for one of", error.Message);
            Assert.DoesNotContain("use Contains on a collection of the values", error.Message);
            return;
        }

        Assert.Contains("For \"one of these\", use Contains", error.Message);
        Assert.Contains("For \"none of these\", read the columns you need, and leave the items out in memory", error.Message);
        Assert.InRange(error.Message.Length, 0, 500);
    }
}
