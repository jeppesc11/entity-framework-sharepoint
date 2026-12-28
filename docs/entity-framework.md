# If you know Entity Framework Core

Most of it is as you know it. This is what is not:

| Entity Framework Core | SharePoint.ListContext |
|---|---|
| `SaveChangesAsync` finds what you changed | Nothing is tracked, so there is no `AsNoTracking` either: call `Update`, and name the columns to write. No error tells you [if you forget](saving.md#if-you-forget-an-update), at most a warning when you build |
| The number that `SaveChangesAsync` returns | How many changes were saved, one for each item. It is 0 if nothing was registered, and does not count an item that you changed without an `Update` |
| `SaveChangesAsync` is a transaction | What SharePoint refuses fails by itself, and `SaveChangesException` says what happened to each change |
| Overriding `SaveChangesAsync` to fill in who changed what, and when | You can override it, but an override cannot read what is registered. SharePoint fills in `Created`, `Author`, `Modified` and `Editor` [itself](saving.md#which-columns-are-written) |
| `EnableRetryOnFailure`, `RetryLimitExceededException` | The library always waits and tries again [when SharePoint asks it to](querying.md#when-sharepoint-is-busy), and throws a `ThrottledException` when it gives up |
| `DbUpdateConcurrencyException` | A `SaveChangesException`, with a change whose `IsVersionConflict` is true |
| Saving an order together with its new customer | Save the customer first, then set `CustomerId`: only the id is saved, never `Customer` |
| `customer.Orders` | Relationships go one way: `context.Orders.Where(o => o.CustomerId == customer.Id)` |
| `OnDelete` | [A setting of the lookup column](saving.md#when-a-customer-is-removed), which the library neither reads nor changes. Without it, the orders stay when their customer is removed, and keep its id |
| `Join` | `Include`, `ThenInclude`, or a related column in a `Where` or `Select`: those are joins |
| Many-to-many, as `shipment.Orders` | [A lookup with several values](querying.md#lookups-with-several-values). From the other side: `context.Shipments.Where(s => s.OrdersIds!.Contains(order.Id))` |
| `AsSplitQuery` | Nothing to choose: SharePoint joins what it can, the rest is fetched separately, and [the log says](querying.md#seeing-what-is-sent) which it was |
| `OrderBy` on a related column | Order in memory, after `ToListAsync` |
| `GroupBy`, `Count`, `Sum`, `Max` | Read the columns you need, and [do it in memory](querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip) |
| `Skip` | `Take`, and [a filter that goes on](querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip) from the last item you have |
| `ToList`, `First` | Only the asynchronous ones: `ToListAsync`, `FirstAsync`, `SingleAsync`, `AnyAsync`, `AsAsyncEnumerable` |
| `IQueryable<Order>` as a parameter or return type | `IListQueryable<Order>` |
| A property that cannot be `null`, for a required column | [Every property but the id is nullable](scaffolding.md#what-you-get), as in `bool? Done`: a required column can be empty too |
| `null` for an empty value in a `Select`, as in `o.Customer!.City!.ToUpper()` | [The same](querying.md#empty-values-in-a-select), and for a value that cannot be `null` the same exception. Only a static method such as `Math.Round` needs a check for `null` first |
| Lazy loading | `Include`, or the columns you need in a `Select` |
| `FromSql` | None. For CAML of your own, use [PnP.Core](files.md) next to the library |
| Migrations | None: the library never creates or changes a List |
