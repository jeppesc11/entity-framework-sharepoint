namespace SharePoint.Lists.Querying;

/// <summary>
/// What to do instead of the common operators that SharePoint has nothing for: what the compiler says of those that <see cref="UnsupportedQueryableExtensions"/>
/// declares, and what a query says that the compiler did not stop. The examples are those of the guides.
/// </summary>
internal static class UnsupportedOperators
{
    public const string Count =
        "SharePoint does not count the items of a query. Use AnyAsync to know whether there is one. To count them, read only a column, and count in memory: " +
        "(await query.Select(o => o.Id).ToListAsync()).Count.";

    public const string All = "Ask whether there is an item that does not meet the condition: !await query.AnyAsync(o => !(o.Total > 1)).";

    public const string Contains =
        "SharePoint finds an item by its columns: await query.AnyAsync(o => o.Id == id). In a filter on another List, read the ids first, and use ids.Contains(o.CustomerId!.Value).";

    public const string Sum = Calculated + "Sum().";
    public const string Average = Calculated + "Average().";
    public const string Max = Calculated + "Max().";
    public const string Min = Calculated + "Min().";

    public const string Last =
        "SharePoint only gives the first items of a query. Order it the other way, and take the first: OrderByDescending(o => o.Id).FirstOrDefaultAsync().";

    public const string ElementAt =
        "SharePoint only gives the first items of a query. Read those up to the one that you want: " +
        "(await query.OrderBy(o => o.Id).Take(index + 1).ToListAsync()).ElementAtOrDefault(index).";

    public const string Skip =
        "SharePoint does not skip items. Go on from the last item that you have: Where(o => o.Id > lastId).OrderBy(o => o.Id).Take(50).";

    public const string GroupBy =
        "SharePoint does not group items. Read only the columns that you need, and group in memory: " +
        "(await query.Select(o => new { o.Stage, o.Total }).ToListAsync()).GroupBy(o => o.Stage).";

    public const string Join =
        "SharePoint joins along a relationship. Follow it with Include(o => o.Customer), or with a related column in Where or Select, such as o.Customer!.City.";

    public const string SelectMany =
        "SharePoint gives one row for each item. Read the items with what they hold, and spread that out in memory: " +
        "(await query.Select(s => new { s.Title, Orders = s.Orders!.Select(o => o.Title).ToList() }).ToListAsync()).SelectMany(s => s.Orders).";

    public const string Distinct =
        "SharePoint does not leave out what is the same. Read only the columns that you need, and do it in memory: " +
        "(await query.Select(o => o.Stage).ToListAsync()).Distinct().";

    public const string ToHashSet = "Make the set in memory: (await query.ToListAsync()).ToHashSet().";

    public const string ForEach = "Go through the items as they come: await foreach (var order in query.AsAsyncEnumerable()) { ... }.";

    public const string Load =
        "Nothing is tracked, so there is nothing to load the items into. Use ToListAsync, and keep what it returns. Related items come with Include(o => o.Customer).";

    public const string AsNoTracking = "Nothing is tracked, so this has no meaning here. Leave it out.";

    public const string AsTracking = "Nothing is tracked, so a change to an item is not seen by itself. Leave it out, and call Update before SaveChangesAsync.";

    public const string AsSplitQuery = "There is nothing to choose: SharePoint joins what it can, and the rest is fetched separately. Leave it out.";

    public const string TagWith = "A query to SharePoint has no place for a comment, so it would get lost. Leave it out.";

    public const string IgnoreQueryFilters = "A query has no filters but those that it is given with Where. Leave it out.";

    public const string IgnoreAutoIncludes = "Nothing is included but what the query names with Include. Leave it out.";

    public const string ToQueryString = "There is no SQL. See what is sent with (await query.ToQueryPlanAsync()).ToString().";

    public const string ExecuteUpdate =
        "SharePoint does not change items by a condition. Read them with ToListAsync, change them, call Update(order, o => o.Stage) for each, and then SaveChangesAsync.";

    public const string ExecuteDelete =
        "SharePoint does not remove items by a condition. Read them with ToListAsync, and call RemoveRange and SaveChangesAsync.";

    public const string Include = "Name the navigation by a lambda, not by a text: Include(o => o.Customer).";

    private const string Calculated =
        "SharePoint does not calculate over the items of a query. Read only the column that you need, and do it in memory: (await query.Select(o => o.Total).ToListAsync()).";

    /// <summary>What to do instead of a method of <see cref="Queryable"/>; <c>null</c> for one that is not common, or that the library has in an asynchronous form.</summary>
    public static string? InsteadOf(string method) =>
        method switch
        {
            nameof(Queryable.Count) or nameof(Queryable.LongCount) => Count,
            nameof(Queryable.All) => All,
            nameof(Queryable.Contains) => Contains,
            nameof(Queryable.Sum) => Sum,
            nameof(Queryable.Average) => Average,
            nameof(Queryable.Max) => Max,
            nameof(Queryable.Min) => Min,
            nameof(Queryable.Last) or nameof(Queryable.LastOrDefault) => Last,
            nameof(Queryable.ElementAt) or nameof(Queryable.ElementAtOrDefault) => ElementAt,
            nameof(Queryable.Skip) => Skip,
            nameof(Queryable.GroupBy) => GroupBy,

            // .NET 8 has neither the left nor the right one, so their names are texts.
            nameof(Queryable.Join) or nameof(Queryable.GroupJoin) or "LeftJoin" or "RightJoin" => Join,
            nameof(Queryable.SelectMany) => SelectMany,
            nameof(Queryable.Distinct) => Distinct,
            _ => null,
        };
}
