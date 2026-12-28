# If you know Entity Framework Core

Most of it is as you know it. This is what is not:

| Entity Framework Core | SharePoint.ListContext |
|---|---|
| `SaveChangesAsync` finds what you changed | Nothing is tracked, so there is no `AsNoTracking` either: call `Update`, and name the columns to write. No error tells you [if you forget](saving.md#if-you-forget-an-update), at most a warning when you build |
| The number that `SaveChangesAsync` returns | How many changes were saved, one for each item. It is 0 if nothing was registered, and does not count an item that you changed without an `Update` |
| `SaveChangesAsync` is a transaction | What SharePoint refuses fails by itself, and `SaveChangesException` says what happened to each change. [How to save changes that belong together](saving.md#changes-that-belong-together) |
| Overriding `SaveChangesAsync` to fill in who changed what, and when | You can override it, but an override cannot read what is registered. SharePoint fills in `Created`, `Author`, `Modified` and `Editor` [itself](saving.md#which-columns-are-written) |
| `EnableRetryOnFailure`, `RetryLimitExceededException` | The library always waits and tries again [when SharePoint asks it to](production.md#when-sharepoint-is-busy), and a query throws a `ThrottledException` when it gives up. A save has it as the `InnerException` of its `SaveChangesException` |
| `ToQueryString` | `await query.ToQueryPlanAsync()`, which [shows the CAML](querying.md#seeing-what-is-sent) of every request |
| `LogTo`, `EnableSensitiveDataLogging` | [The log](production.md#what-the-log-says) has the categories `SharePoint.Lists.Query` and `SharePoint.Lists.Save`. The values that you filter on are only there at `Debug` |
| `DbUpdateConcurrencyException` | A `SaveChangesException`, with a change whose `IsVersionConflict` is true |
| Saving an order together with its new customer | Save the customer first, then set `CustomerId`: only the id is saved, never `Customer` |
| `customer.Orders` | Relationships go one way: `context.Orders.Where(o => o.CustomerId == customer.Id)` |
| `o.Customer == customer`, `s.Orders.Contains(order)` | `o.CustomerId == customer.Id`, `s.Orders!.Any(o => o.Id == order.Id)`. To compare with an item that you have read before throws, in a `Where` and in a `Select` |
| `OnDelete` | [A setting of the lookup column](saving.md#when-a-customer-is-removed), which the library neither reads nor changes. Without it, the orders stay when their customer is removed, and keep its id |
| `Join`, `LeftJoin`, `RightJoin`, `GroupJoin` | `Include`, `ThenInclude`, or a related column in a `Where` or `Select`: those are joins |
| Many-to-many, as `shipment.Orders` | [A lookup with several values](querying.md#lookups-with-several-values). From the other side: `context.Shipments.Where(s => s.OrdersIds!.Contains(order.Id))` |
| `Include(s => s.Orders!.Where(...))` | `Include` them all, or filter them in a `Select`, as in `new { s.Title, Planned = s.Orders!.Where(o => o.Stage == "Planned").ToList() }` |
| `AsSplitQuery`, `AsSingleQuery` | Nothing to choose: SharePoint joins what it can, the rest is fetched separately, and [the log says](querying.md#seeing-what-is-sent) which it was |
| `string.IsNullOrWhiteSpace(o.Title)` | `string.IsNullOrEmpty(o.Title)`: CAML has nothing for a text of spaces alone |
| `StringComparison`, `ToLower` | Leave them out of a filter: SharePoint [ignores case](querying.md#filters) |
| A query inside a filter, as in `Where(o => active.Contains(o.CustomerId!.Value))` | Filter by the relationship, as in `o.Customer!.Status == "Active"`. Or run the other query first, with `ToListAsync`, and use `ids.Contains(o.CustomerId!.Value)` |
| A query inside a `Select`, as in `new { c.Title, Orders = context.Orders.Count(o => o.CustomerId == c.Id) }` | A column of a related item, as in `o.Customer!.City`. Or read both Lists, and [match them in memory](querying.md#inner-and-right-joins) |
| More than one `Select`, or a `let` before it | One `Select`, which makes everything that you need: it runs in memory, so it can call any method |
| `OrderBy` on a related column | Order in memory, after `ToListAsync` |
| `GroupBy`, `Count`, `Sum`, `Max`, `Distinct` | The compiler stops you, and says what to write instead. Read the columns you need, and [do it in memory](querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip) |
| `Skip` | `Take`, and [a filter that goes on](querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip) from the last item you have |
| `ToList`, `First` | Only the asynchronous ones: `ToListAsync`, `ToArrayAsync`, `ToDictionaryAsync`, `FirstAsync`, `SingleAsync`, `AnyAsync`, `AsAsyncEnumerable` |
| `IQueryable<Order>` as a parameter or return type | `IListQueryable<Order>`, or [Entity Framework's own methods run](#both-in-the-same-file) |
| `Include("Customer")` | `Include(o => o.Customer)` |
| `ExecuteDeleteAsync` | Read the items, and call `RemoveRange` and `SaveChangesAsync` |
| `ExecuteUpdateAsync` | Read the items, change them, and call `UpdateRange(orders, o => o.Stage)` and `SaveChangesAsync`. If you know the ids, you can [overwrite without reading](saving.md#items-that-this-context-did-not-read) |
| `Attach`, `Entry(order).State` | `Update(order, o => o.Stage)`, which takes any object that has the `Id` and [the version](saving.md#an-edit-form) |
| `ForEachAsync` | `await foreach (var order in query.AsAsyncEnumerable())` |
| A property that cannot be `null`, for a required column | [Every property but the id is nullable](scaffolding.md#what-you-get), as in `bool? Done`: a required column can be empty too |
| `null` for an empty value in a `Select`, as in `o.Customer!.City!.ToUpper()` | [The same](querying.md#empty-values-in-a-select), and for a value that cannot be `null` the same exception. Only a static method such as `Math.Round` needs a check for `null` first |
| `[Column]`, `[NotMapped]` | Not read. Use `HasColumnName` and `Ignore` in `OnModelCreating`, as in `model.Entity<Order>().HasColumnName(o => o.DueDate, "Due_x0020_Date").Ignore(o => o.Note)` |
| `OnModelCreating` runs once for each class, unless you replace `IModelCacheKeyFactory` | It always runs once for each class, and nothing replaces that. Where some Sites have [other names for their Lists or columns](sites.md#lists-that-are-called-something-else), derive a class for them |
| Lazy loading | `Include`, or the columns you need in a `Select` |
| `FromSql` | None. Have [CAML of your own](files.md#caml-of-your-own) find the ids, through PnP.Core, and the library read the items |
| The in-memory provider, or SQLite, in tests | None. [Put an interface of your own in between](testing.md), and try the queries on a test Site |
| `AddDbContextFactory`, `IDbContextFactory<T>` | `AddListContext` registers both: the context, for each scope, and an `IListContextFactory<SalesContext>`. Use the factory in a background service and in Blazor Server, as you do there |
| Migrations | None: the library never creates or changes a List |

## Both in the same file

You can use this library and your `DbContext` in one file. Only do not hold a query of this library as an `IQueryable<Order>` there, or the compiler takes Entity Framework's
methods, which do not know it. [What happens then, and what to do](querying.md#with-entity-framework-core-in-the-same-file).
