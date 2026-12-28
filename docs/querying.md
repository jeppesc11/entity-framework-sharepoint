# Querying

A query is LINQ on one of the context's sets, such as `context.Orders`. The library translates it to CAML, and SharePoint runs it. The examples use
[the model from Scaffolding](scaffolding.md).

## What a query can do

- Build it with `Where`, `OrderBy`, `OrderByDescending`, `ThenBy`, `ThenByDescending`, `Take`, `Select`, `Include` and `ThenInclude`. `Where` and `OrderBy` go before `Take` and
  `Select`, and a query has one `Select`.
- Run it with `ToListAsync`, `ToArrayAsync` or `ToDictionaryAsync(o => o.Id)`, which throws if two items share a key, with `First`, `FirstOrDefault`, `Single`, `SingleOrDefault` and
  `Any` in their async forms, or with `AsAsyncEnumerable`, which reads a page at a time, however large the List is. Each takes a [`CancellationToken`](#cancelling-a-query),
  `AsAsyncEnumerable` with `.WithCancellation(token)`. Queries are asynchronous only.
- A `Select` can work anything out from the columns it reads, with your own methods too, since it runs in memory once they are there. A method that takes the whole order sees its
  `Customer` only if you `Include` it, or if the `Select` returns both. An empty column does not end the query: see [what it gives](#empty-values-in-a-select).

A query that SharePoint cannot run throws a `NotSupportedException`, which says what to write instead. A filter is never quietly evaluated in memory.

You can put a query together step by step, as for a search where every field may be left empty. It is an `IListQueryable<Order>`:

```csharp
string? stage = "Planned";
string? city = null;

IListQueryable<Order> query = context.Orders;
if (stage is not null)
{
    query = query.Where(o => o.Stage == stage);
}

if (city is not null)
{
    query = query.Where(o => o.Customer!.City == city);
}

var found = await query.OrderBy(o => o.DueDate).Take(50).ToListAsync();
```

Declare your variables, parameters and return types as that. With `var`, a line that changes `query` does not compile, and an `IQueryable<Order>` has no `ToListAsync`
here. For one you get as an `IQueryable`, call `AsListQueryable()` first. That matters most
[in a file that uses Entity Framework Core too](#with-entity-framework-core-in-the-same-file).

What is to be joined by `||` has to be one condition. For values that are only known when the query runs, such as several words,
[write it with `Any`](#filters). A part of it that does not depend on the order, such as `city != null`, is decided before the query is sent:

```csharp
string? city = "Aarhus";
int[] customerIds = [2];

var either = await context.Orders
    .Where(o => (city != null && o.Customer!.City == city) || customerIds.Contains(o.CustomerId!.Value))
    .ToListAsync();
```

Such a condition is read from left to right, as in C#, and what comes after a part that decides is never evaluated. So in
`form != null && o.Stage == form.Stage && o.Customer!.City == form.City`, the first part protects both of the others: without a form, the query finds no orders. Unlike in C#,
such a part may also stand to the right of what it protects, as in `o.Title!.Contains(text) || text == null`.

### Ordering

You can order by the List's own columns that hold a line of text, a number, an amount, a date, yes/no or a choice, and by the id. Items where the column is empty come first, or
last with `OrderByDescending`.

You cannot order by a related column, by the id of a lookup or a person, by multiple lines of text, or by a column with several values. Order those in memory, after
`ToListAsync`. A person or a lookup that your class holds as a value, an `IFieldUserValue?` or a `LookupItemValue?`, is an exception: SharePoint goes by the name, or by what the
lookup shows.

### Instead of the LINQ methods Join, GroupBy, Count and Skip

These methods are not supported, nor are others that are not named above. The compiler says so of the common ones (CS0619), and what to write instead: `Join`, `GroupBy`, `Count`,
`Sum`, `Max`, `Min`, `Average`, `Skip`, `Last` and `Distinct`, and Entity Framework Core's `AsNoTracking`, `AsSplitQuery`, `ExecuteDelete` and `Include("Customer")`. Their async
forms are among them. After another, such as `SkipWhile`, `ToListAsync` does not compile either. The compiler puts that as not being able to infer its type arguments (CS0411), or as
not finding it (CS1061), and on .NET 10 it may name `AsyncEnumerable.ToListAsync`. `ToList()` and `foreach` do compile, but throw when they run.

What these methods are for can mostly be done.

**Join**: follow the relationship, with `Include`, `ThenInclude` or a related column. [Those are left joins](#related-items), and [others are possible](#inner-and-right-joins).

**GroupBy, Count, Sum, Max, Min, Average, Distinct**: read only the columns you need, and do it in memory. `ToListAsync` reads every item, however many there are:

```csharp
var open = await context.Orders.Where(o => o.Stage != "Closed").Select(o => new { o.Stage }).ToListAsync();
foreach (var stage in open.GroupBy(o => o.Stage))
{
    Console.WriteLine($"{stage.Key}: {stage.Count()}");
}
```

On .NET 10, you can also write `await query.AsAsyncEnumerable().CountAsync()`: after `AsAsyncEnumerable`, .NET has methods like these itself, and runs them in memory. If you only need
to know whether there is one, use `AnyAsync`. It asks only that, whatever else the query says: it fetches nothing that you `Include`, runs no `Select`, and asks for no order. So it
answers also where the order would be refused, as [on a large List](#large-lists) or [with more than 500 related items](#in-order-with-more-than-500-related-items).

**Last**: order it the other way, and take the first: `context.Orders.OrderByDescending(o => o.Id).FirstOrDefaultAsync()`.

**Skip**: go on from the last item you have. In the order of the id:

```csharp
var lastId = 0; // Then the id of the last order on the page before.
var page = await context.Orders.Where(o => o.Id > lastId).OrderBy(o => o.Id).Take(50).ToListAsync();
```

In another order, compare that column, and the id where it is the same. Without the id, items that share a date with the last one get lost:

```csharp
var last = new { DueDate = new DateTime(2026, 12, 1, 0, 0, 0, DateTimeKind.Utc), Id = 17 }; // The last order on the page before.
var next = await context.Orders
    .Where(o => o.DueDate > last.DueDate || (o.DueDate == last.DueDate && o.Id > last.Id))
    .OrderBy(o => o.DueDate).ThenBy(o => o.Id)
    .Take(50)
    .ToListAsync();
```

Orders without a due date are not among these: ask for them on their own. In the order of a text, LINQ cannot do it, since C# has no `>` for text: use
[CAML of your own](#caml-of-your-own), or read as many as you need, and skip in memory. On [a large List](#large-lists), only the order of the id works.

### With Entity Framework Core in the same file

`using Microsoft.EntityFrameworkCore` brings methods for any `IQueryable<Order>`. On a set, and on an `IListQueryable<Order>`, the compiler takes this library's, as long as the file
has `using SharePoint.Lists` too. On a query that you hold as an `IQueryable<Order>`, it takes Entity Framework's. They do not know the library:

- `ToListAsync` throws an `InvalidOperationException`: "The source 'IQueryable' doesn't implement 'IAsyncEnumerable<Contoso.Sales.Order>'. Only sources that implement
  'IAsyncEnumerable' can be used for Entity Framework asynchronous operations."
- `FirstAsync`, `AnyAsync`, `CountAsync` and the like throw one too: "The provider for the source 'IQueryable' doesn't implement 'IAsyncQueryProvider'. Only providers that implement
  'IAsyncQueryProvider' can be used for Entity Framework asynchronous operations."
- `Include("Customer")` does nothing, and says nothing: every `Customer` is `null`.

There is nothing wrong with your `DbContext` then. Call `AsListQueryable()` on the query first, or declare it as an `IListQueryable<Order>`.

## Filters

- Use `==`, `!=`, `<`, `<=`, `>`, `>=`, `&&`, `||`, `!` and `null`, `Contains` and `StartsWith` on text, and `Contains` on a list of values. Text `Contains` and
  `StartsWith` cannot be negated.
- What you compare has to be a column as it is. `EndsWith`, `ToLower`, `o.DueDate!.Value.Year == 2026` and one column compared with another are refused. For a year, use
  `o.DueDate >= from && o.DueDate < to`.
- A cast that keeps every value changes nothing: `(long)o.Id == 5` is `o.Id == 5`. One that does not is refused, as `(int)o.Amount == 5` is, which would find 5.5 too.
- A filter, an order and an `Include` can come from a generic method of yours that reads the item by an interface, as with `where T : IHasId`. A property of the interface is
  the property of that name in the class.
- Compare with a value of the column's own type, or one that C# makes into it. A type with an `==` of its own is refused, such as the `StringValues` that `Request.Query["city"]`
  gives: only the type knows what it takes for equal. Put it in a `string?` first, which is `null` where the parameter is missing.
- Text is compared as SharePoint does it, without regard to upper and lower case or to spaces at the end: `o.Title == "chairs"` finds `Chairs` too. Nor does it tell `æ` from
  `ae`, or `ß` from `ss`. In memory they differ, so group by a text with `StringComparer.OrdinalIgnoreCase`. An empty search text finds nothing: leave the `Where` out then.
- A text with a character that no request can carry is refused: a control character other than a tab or a line break, or half an emoji, as a text has that was cut after
  20 characters. The error names the property and the character, such as `U+000B`, and not the text. Take such characters out of what users search for.
- A comparison with `NaN` or infinity, which no column holds, is refused. Leave the condition out where there is no limit.
- Any column can be compared with `null`, to find the items where it is empty, whatever its type. Otherwise an empty one counts as `null` does in C#: `o.Stage != "Closed"` finds
  the orders without a stage too, and `o.Customer!.City != "Aarhus"` those without a customer, while `o.DueDate < limit` leaves out those without a date.
- Of a hyperlink, a term or a lookup that is a value, you can only ask whether it is `null`: `p.Link == null`, but not `p.Link!.Url == url`. Where the column takes
  several, `p.Topics!.Any()` finds the items that have one.
- **In a class that you write yourself, make every property but the id nullable.** [Any column can be empty](scaffolding.md#what-you-get), and a filter goes by the column,
  whatever the property says. So with `bool Done`, `!o.Done` finds the orders where `Done` is empty too, and the query throws at the first of them, since it cannot be
  read. With `bool? Done`, `o.Done != true` finds them, and `o.Done == false` leaves them out.
- A column with several values is asked [whether it holds one, one of some, or any](#lookups-with-several-values).
- For each of several values that are known before the query runs, such as the words in a search box, ask with `Any` or `All`, as in the first sample below. The condition can be
  any that a filter can have, and use several properties of each value: `pairs.Any(p => o.Stage == p.Stage && o.Customer!.City == p.City)`. For no values, `Any` finds nothing
  and `All` everything, as in C#. Each word [is a condition](#many-conditions). Leave empty words out: one finds nothing, and so `All` would not either.
- For "none of these", write `!` before `Contains` on a list, as in the second. It finds the orders without a stage too, unless there is a `null` in the list. That is for a few
  values, as [SharePoint takes only some hundreds of conditions](#many-conditions):

```csharp
var words = "chairs lamps".Split(' ', StringSplitOptions.RemoveEmptyEntries);

var withAnyWord = await context.Orders.Where(o => words.Any(w => o.Title!.Contains(w))).ToListAsync();
var withEveryWord = await context.Orders.Where(o => words.All(w => o.Title!.Contains(w))).ToListAsync();
```

```csharp
string[] leftOut = ["In progress", "Closed"];
var untouched = await context.Orders.Where(o => !leftOut.Contains(o.Stage)).ToListAsync();
```

### Many conditions

SharePoint takes only some hundreds of conditions in one query. It has answered one with 150 times `!=` on a text, and refused one with 300. What counts is what is sent:

- Each comparison is a condition. `!=` is two on most columns, as it asks for the items where the column is empty too. On the id it is one.
- `!leftOut.Contains(o.Stage)` is `!=` for each value, so it is four conditions above.
- `ids.Contains(o.Id)` and `titles.Contains(o.Title)` are one condition for each 500 values. So is `ids.Any(id => id == o.Id)`. With any other condition, `Any` and `All` ask it
  once for each value.
- With a list of `DateOnly`, `Contains` is two conditions for each [run of days](#dates).
- A [column with several values](#lookups-with-several-values) is asked for "none of these" with a condition for each value. So it is for "one of these" inside `||`, and always
  if it is a choice.

A query of more than 500 conditions throws a `NotSupportedException`, and is not sent. If SharePoint refuses one of more than 100, that throws a `NotSupportedException` too,
which says how many there are. SharePoint's own error is its inner exception.

So for "one of these", use `Contains`. For "none of these" with many values, read the columns that you need with a `Select`, and leave the items out in memory.

## Related items

`Include` and `ThenInclude` are joins, and so is a related column in a `Where` or a `Select`. This is one query, in which SharePoint joins the customers:

```csharp
var orders = await context.Orders
    .Include(o => o.Customer)
    .Where(o => o.Customer!.City == "Aarhus")
    .ToListAsync();
```

SharePoint can join across lookup columns, and take columns with a line of text, a number, an amount or a date along from the related List, and calculated ones that give text.
The library fetches the rest in further queries, and matches it itself: other types of columns, a choice among them, lookups with several values, and
[relationships of your own](scaffolding.md#your-own-code), such as those to another Site. You write the same either way, and [the log](#seeing-what-is-sent) says which of the two it came to.

`Include` reads every column of the related item. **A `Select` reads only the columns it names**, by each relationship those that it names by that one, so it may save a
query. This is one, whatever other columns a customer has:

```csharp
var rows = await context.Orders.Select(o => new { o.Title, o.Customer!.City }).ToListAsync();
```

A `Select` that returns the whole customer, as `o => new { o.Title, o.Customer }` does, reads it as `Include` would. An `Include` before a `Select` counts only for what that
returns whole.

**An order that a `Select` returns has its `Customer` only if you `Include` it, or if the `Select` returns the customer as well.** From
`o => new { Order = o, o.Customer!.City }` you get the city, and an order whose `Customer` is `null`. The same goes for a shipment's `Orders` beside `s.Orders!.Count`. So a
customer that you find on an order is always whole.

- `Include` keeps every item, like a left join: the navigation is `null` if the lookup is empty, if the item it points at is deleted or in the recycle bin, or if no item
  has the key. The lookup keeps the id of a deleted item: `o.CustomerId` has it, and so does `o.Customer!.Id` in a `Select`.
- Your class may keep the two in step itself, with a `Customer` whose setter writes `CustomerId`, or a `CustomerId` whose setter empties `Customer`. You get both all the
  same: a query does not set a property that already holds the value, so it does not empty the id where the customer is gone.
- There is no lazy loading: use `Include` and `ThenInclude`, or read the related columns in a `Select`.
- A relationship goes one way. For the orders of a customer, query the orders: `context.Orders.Where(o => o.CustomerId == customer.Id)`.
- A filter can follow several lookups, as a `Select` can. If a customer had a lookup to its country, `o.Customer!.Country!.Title == "Denmark"` would be one request too. Where one
  of the lookups leads to no item, the column counts as empty. It has to be a line of text, or a calculated one that gives text and is compared as a whole. More than one
  relationship away, you cannot filter by any other column, by whether there is an item, across a relationship of your own, or from a lookup with several values. That is the
  library's limit, not SharePoint's. Find the customers' ids first then, and use `ids.Contains(o.CustomerId!.Value)`. The error says how.
- A filter on a related text column is part of the join, and so is `==` on a calculated one that gives text. For any other type, a choice among them, and across a relationship
  of your own, the library finds the related items first, and then asks for the items that point at them. Such a condition can be combined with others by `&&`, but by `||` only
  with one on the same related item, or on the id that the lookup holds. A query can have it across one relationship only. Such a query cannot be ordered
  [once more than 500 related items match](#in-order-with-more-than-500-related-items). The comments in [the scaffolded classes](scaffolding.md#what-you-get) say which properties
  this is true of.
- Across a relationship of your own, `o.Product == null` is refused, and so are `!=` and `== null` on the columns of `Product`: they would find the orders without a product, which
  SharePoint cannot be asked for. `Include` the product, and look for `null` in memory.
- A filter on `o.CustomerId`, or on `o.Customer!.Id`, goes by the id the lookup holds. `o.Customer == null` goes by the customer, as `Include` does: it finds the orders
  without one, and those whose customer is deleted or in the recycle bin. `o.CustomerId != null && o.Customer == null` finds only the latter.

**SharePoint looks up at most 12 columns for one query.** These are the lookup that each `Include` follows (up to two for a `ThenInclude`), each lookup, person and managed
metadata column that is read as a field value, and each that holds several values. The library fetches what is read past that in further requests, but a query with too
many `Include`s is refused. Ids do not count: neither those that lookups hold, such as `o.CustomerId`, nor a person read as an `int?`.

### In order, with more than 500 related items

Where the library finds the related items first, it asks for the items of 500 of them in each request. SharePoint orders each answer by itself, so several have no common order.
**A query with an `OrderBy` therefore throws a `NotSupportedException` from the day that more than 500 related items match**, though it worked until then. If there may come to be so many,
find them yourself. What you name yourself goes in one request, which SharePoint orders. In place of `Where(o => o.Product!.Price > 1000)`, with the
[relationship of your own](scaffolding.md#your-own-code) to the products:

```csharp
var numbers = await context.Products
    .Where(p => p.Price > 1000 && p.ProductNumber != null)
    .Select(p => p.ProductNumber)
    .ToListAsync();

var dearest = await context.Orders
    .Where(o => numbers.Contains(o.ProductNumber))
    .OrderBy(o => o.DueDate)
    .Take(10)
    .ToListAsync();
```

- Leave out the `null`s, as here: they would find the orders without a product number.
- Across a lookup, select the `Id` of the related items, and use `ids.Contains(o.CustomerId!.Value)`. If the condition is also met without a customer, as one with `!=` is, add
  `|| o.Customer == null`.
- That does not help with [a lookup with several values](#lookups-with-several-values). Leave `OrderBy` out, and order the items in memory.
- `ToQueryPlanAsync` says of an ordered query whether it has this limit.

### Empty values in a `Select`

Any column can be empty, and an order may have no customer. In a `Select`, each `.` after something that is not there works as `?.` would, which C# does not allow there. Write `!`
where the compiler warns:

```csharp
var cards = await context.Orders
    .Select(o => new
    {
        o.Title,
        City = o.Customer!.City!.ToUpper(),
        DueYear = (int?)o.DueDate!.Value.Year,
        IsInAarhus = o.Customer!.City!.Contains("Aarhus"),
    })
    .ToListAsync();
```

| What is made of an empty value | What it gives |
|---|---|
| Something that can be `null`: a text, `(int?)o.Stage!.Length`, or `o.Stage!.Length` for a property that is an `int?` | `null` |
| A condition: `o.Stage!.Length > 3`, `o.Stage!.Contains("a")` | `false`, so `true` after `!`. `==` and `!=` go by `null` as in C#: `o.Stage!.Length != 3` is `true` |
| Anything else: `o.Stage!.Length`, `o.DueDate!.Value`, `o.Done!.Value` | An `InvalidOperationException`, which names the item and its List, and says what to write |

- The same goes for the items of a lookup with several values, and for one that `FirstOrDefault`, `DefaultIfEmpty`, `??` or `let` does not find.
- A method of yours is called with the `null`, and what it throws reaches you as it is. A variable of yours that is `null`, and a `null` that your method returns, throw as they do in C#.
- A static method that takes no `null`, such as `Math.Round`, throws for an empty value, also after `(double?)`. Check first: `o.Count == null ? null : (double?)Math.Round(o.Count.Value)`.

### Inner and right joins

The library always asks SharePoint for a left join. An inner one would leave out the orders without a customer, and nothing would say so. SharePoint cannot promise that there are
none, even if the column is required, since only its forms enforce that. Nor is an inner join faster. If you want only the orders whose customer is there, say so:

```csharp
var withCustomer = await context.Orders
    .Include(o => o.Customer)
    .Where(o => o.Customer != null)
    .ToListAsync();
```

A filter that needs the customer does the same by itself, as `o.Customer!.City == "Aarhus"` does.

SharePoint has no right join. For every customer with its orders, also those that have none, read both, and match them in memory:

```csharp
var customers = await context.Customers.ToListAsync();
var ordersOf = (await context.Orders.ToListAsync()).ToLookup(o => o.CustomerId);
foreach (var customer in customers)
{
    Console.WriteLine($"{customer.Title}: {ordersOf[customer.Id].Count()}");
}
```

## Lookups with several values

A shipment holds several orders, in one lookup column that allows several values. In the class, it is their ids, `OrdersIds`, which are always read, and the orders themselves,
`Orders`, which `Include` fills. `ThenInclude`, or a `Select`, goes on from each of them:

```csharp
var shipments = await context.Shipments
    .Include(s => s.Orders).ThenInclude(o => o.Customer)
    .ToListAsync();

var cities = await context.Shipments
    .Select(s => new { s.Title, Cities = s.Orders!.Select(o => o.Customer!.City).ToList() })
    .ToListAsync();
```

SharePoint cannot join through such a lookup, so the library fetches the orders by their ids, 500 in a request, in which SharePoint joins their customers. Of the orders too, a
`Select` fetches only the columns that its lambdas name, unless it gives them to a method, a delegate or a comparer of yours: that may read any. How many there are,
`s.OrdersIds!.Count` tells without a request. For their titles, [a second property](scaffolding.md#two-properties-on-one-column) does too.

A filter can ask what a shipment holds, in these ways:

```csharp
int[] ids = [1, 5, 8];

var withOne = await context.Shipments.Where(s => s.OrdersIds!.Contains(5)).ToListAsync();
var withAnyOfThese = await context.Shipments.Where(s => s.OrdersIds!.Any(id => ids.Contains(id))).ToListAsync();
var withNoneOfThese = await context.Shipments.Where(s => !s.OrdersIds!.Any(id => ids.Contains(id))).ToListAsync();
var withPlanned = await context.Shipments.Where(s => s.Orders!.Any(o => o.Stage == "Planned")).ToListAsync();
var withNothing = await context.Shipments.Where(s => !s.Orders!.Any()).ToListAsync();
```

- For shipments that hold *all* of some orders, use `ids.All(id => s.OrdersIds!.Contains(id))`.
- The planned orders are found first, and then the shipments that hold one of them. A query can have one such `Any`, joined to its other conditions by `&&`, and it cannot be
  negated. For anything else, find the orders' ids yourself, and use `ids.Contains(id)`.
- You cannot filter on how many there are, nor order by them.
- More than 500 ids, or planned orders, take a request for each 500, so such a query cannot be ordered. Order the items in memory.
- SharePoint answers for many ids as fast as for one, but not in "none of these", nor inside `||`: it takes some 50 ms for each there.
- [On a large List](#large-lists), these are fast without an index, except for "none of these".
- **The lookup can hide some.** SharePoint leaves an order out of it while that is in the recycle bin, and while the column that the lookup shows, mostly `Title`, is empty on it.
  Neither `OrdersIds` nor `Orders` has it then, though `Contains` finds it. [Saving](saving.md#which-columns-are-written) says when an `Update` keeps it.

People and choices with several values are lists too, and are asked the same: with `Contains`, `Any()`, and `Any(c => colors.Contains(c))`.

## Dates

- A `DateTime` is read as UTC. To show it, or to group by its day or month, convert it to your user's time zone, as with `ToLocalTime()`: midnight in Copenhagen is still the day
  before in UTC. A filter converts a `Local` one for you, but C# does not when it compares in memory.
- One that you save or filter on has to say whether it is `Utc` or `Local`. One that does not, as from a form or from JSON without a `Z`, is refused. SharePoint keeps whole
  seconds.
- A `DateTimeOffset` works for the same columns. SharePoint keeps the instant but not the offset, so it is always read with offset `+00:00`.
- A `DateOnly` holds the day a date-only column shows in the Site's own time zone. A filter compares whole days. The library goes by
  SharePoint's own rules for the time zone, on every operating system. .NET's differ in some, and on Linux for older dates: if you convert the `DateTime` yourself there, 15 June 1960
  on a Danish Site becomes the 14th.
- Days in a list, as in `days.Contains(day)`, count as [two conditions](#many-conditions) for each run of days that follow each other, in whatever order they come. A whole month is
  two, and all the Mondays of a year are over a hundred. After `!`, each day counts on its own.

## Items by id

```csharp
var one = await context.Orders.FindAsync(5); // null if there is none.

int[] ids = [5, 8, 13];
var many = await context.Orders.Where(o => ids.Contains(o.Id)).ToListAsync();
```

`FindAsync` always asks SharePoint, also for an item you have read before, since nothing is tracked. To read the customer too, use `Include` with
`SingleOrDefaultAsync(o => o.Id == 5)`.

For many items, use `Contains`, not one `FindAsync` for each, nor a batch of requests by id. It is a filter, but on the id, which is always indexed. On a List of 10,000
items:

| Items read by id | One query, with `Contains` | A request for each item, in REST batches of 100 | A `GetItemById` for each item, 100 in a request through CSOM |
|---|---|---|---|
| 10 | 0.1 s | 0.2 s | 0.2 s |
| 100 | 0.1 s | 1 s | 1.4 s |
| 500 | 0.2 s | 5 s | 7 s |
| 1,000 | 0.4 s | 11 s | 15 s |

The gain is that of one query, whoever sends it. The library sends `Contains` as an `In` in CAML, through PnP.Core's `LoadItemsByCamlQueryViaCsomAsync`. With PnP.Core alone, you
can send the same `In`, written by hand with at most 500 ids in each.

With more than 500 ids, the library sends a query per 500, one after another, unless the query is ordered: SharePoint takes no more in one condition, and can order only
within one query, so an ordered one is slower (1.2 s for 1,000). Up to 6,000 ids were tested. The items do not come in the order of the ids, and an id that no item has is
left out: compare the counts if that matters.

`Contains` works on other columns too, such as `titles.Contains(o.Title)`. On [a large List](#large-lists), it is faster if the column is indexed.

## CAML of your own

CAML can ask for things that LINQ cannot say here, such as an order whose title comes after another in the alphabet (`Gt`), or the events of a month (`DateRangesOverlap`). Send such
a query through PnP.Core, which is set up already, and have it find the ids only. Then ask the library for the items with those ids. They are Entities like any other: you can
`Include` what they look up, and save them, and an update of one that somebody else has changed since [is refused](saving.md#when-somebody-else-was-faster).

This finds the next 50 orders in the order of their titles, after the last one that you have:

```csharp
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists;

namespace Contoso.Sales;

public sealed class OrdersByTitle(IPnPContextFactory sites, SalesContext context)
{
    public async Task<IReadOnlyList<Order>> AfterAsync(string title, int id)
    {
        var ids = await IdsAfterAsync(title, id);
        return await context.Orders
            .Include(o => o.Customer)
            .Where(o => ids.Contains(o.Id))
            .OrderBy(o => o.Title).ThenBy(o => o.Id)
            .ToListAsync();
    }

    private async Task<IReadOnlyList<int>> IdsAfterAsync(string title, int id)
    {
        var last = new XElement("Value", new XAttribute("Type", "Text"), title); // Writes a title with & or < as XML has it.
        var view = $"""
            <View Scope="Recursive">
              <Query>
                <Where>
                  <Or>
                    <Gt><FieldRef Name="Title" />{last}</Gt>
                    <And>
                      <Eq><FieldRef Name="Title" />{last}</Eq>
                      <Gt><FieldRef Name="ID" /><Value Type="Counter">{id}</Value></Gt>
                    </And>
                  </Or>
                </Where>
                <OrderBy><FieldRef Name="Title" /><FieldRef Name="ID" /></OrderBy>
              </Query>
              <ViewFields><FieldRef Name="ID" /></ViewFields>
              <RowLimit Paged="TRUE">50</RowLimit>
            </View>
            """;

        var url = (await context.Orders.ToQueryPlanAsync()).Steps[0].Site;
        using var site = await sites.CreateAsync(url);
        var list = await site.Web.Lists.GetByServerRelativeUrlAsync($"{url.AbsolutePath}/Lists/Orders", l => l.Id);

        var ids = new List<int>();
        string? next = null;
        do
        {
            var page = await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions { ViewXml = view, AllowIncrementalResults = true, PagingInfo = next });
            ids.AddRange(page.Items.Select(item => item.Id));
            next = page.PagingInfo;
        }
        while (next is not null && ids.Count < 50);

        return ids.Take(50).ToList();
    }
}
```

Register the class as you do any other, with `builder.Services.AddTransient<OrdersByTitle>()`. The first page needs no CAML: it is
`context.Orders.OrderBy(o => o.Title).ThenBy(o => o.Id).Take(50)`.

- **The Site** is the one that the context uses, which the [Query Plan](#seeing-what-is-sent) says. If your code [binds it](sites.md), you know the address already.
- **The `Query` goes before the `ViewFields`.** Otherwise SharePoint ignores `AllowIncrementalResults`, and refuses to look through more than 5,000 items.
  Even with both, it refuses the order of the title on [a large List](#large-lists), unless a condition on an indexed column leaves at most 5,000 items.
- **The ids can come in several pages**, and a page can have fewer than you asked for, or none, though there are more. So go on until `PagingInfo` is `null`, or until you have
  enough.
- **The order of the ids is lost** on the way, so the second query needs an `OrderBy` of its own.
- **An item can change between the two queries.** You get it as it is by then, also if your CAML would no longer find it, and one that has been deleted is not there.
- **`Membership` and `<UserID />`** ask for what belongs to one of my groups, or to me. That is whoever PnP.Core is signed in as, which can be [the app itself](sign-in.md) and not
  the user in front of the screen. Neither has been tried yet.
- **You cannot get each date of a recurring event.** They all have the id of the series, which is one item, so that is what you get.

## Large Lists

SharePoint looks through at most 5,000 items for one request. If a query takes more, the library asks for the answer in parts, with a request for every 5,000. So a filter
works on a List of any size, but how long it takes depends on whether an index helps:

| On a List of 10,000 items | Requests | Time |
|---|---|---|
| `o.Title == "Order 00077"`, with an index on `Title` | 1 | 0.08 s |
| The same without an index | 2 | 0.24 s |
| All 10,000 | 2 | 2.6 s |

- **Have a condition on an indexed column, one that leaves at most 5,000 items.** Then the query is one request, however large the List is. The others may be on any column, if
  `&&` joins them to it.
- SharePoint goes by the first indexed column in the filter, so put that one before any other that is indexed: `o.CustomerId == 1 && o.Modified > date` took one request, and
  `o.Modified > date && o.CustomerId == 1` two, since 7,996 of the orders were modified after that date.
- A filter on `Modified` finds what is new or changed, but never what is gone. To copy a List to another system, read [only what has changed](files.md#only-what-has-changed).
- `||` takes one request between conditions on the same indexed column, as in `o.CustomerId == 1 || o.CustomerId == 2`, but not between two columns, even if both are indexed.
- A related column has no index here, however many lookups away. A filter on one, such as `o.Customer!.City == "Aarhus"`, takes one request only with an indexed condition beside it.
- A lookup or person column with several values cannot be indexed, and need not be. To [ask for one of its values, for one of some, or for none at all](#lookups-with-several-values)
  takes one request, if at most 5,000 items match. "None of these" takes more, and so does any question to a choice with several values.

You make a column indexed in SharePoint, in the List's settings, under *Indexed columns*. The library does not do it.

**If SharePoint has to look through more than 5,000 items, you can order only by the id, or by one indexed column** that is not a lookup or a person. With any other order the query
throws a `ListViewThresholdException`, however few items it finds. If `Modified` is indexed, `OrderBy(o => o.Modified)` works, but not with `.ThenBy(o => o.Id)` after it. With a
condition as above in the filter, you can order by anything.

To have a query refused rather than slow, end it with `WithoutIncrementalResults()`. It then throws the same exception if SharePoint has to look through more than 5,000 items.
For every query of a context, call `options.AllowIncrementalResultsByDefault(false)` where you register it. *Incremental results* is SharePoint's name for an answer in parts.

**If your application has many users, do that for every query.** SharePoint counts the requests of all of them [together](#what-requests-cost), and when it has the application wait, they all
wait: one search without an index, on a List of a million items, takes 200 requests. [The log](#seeing-what-is-sent) warns of a query that takes more than 20.

## Seeing what is sent

Every query logs one line once it has ended, in the category `SharePoint.Lists.Query`. It says how long the query took, how many requests and items there were, what SharePoint
joined, and what the library fetched or filtered separately, and why. These are the lines of the orders with [their customer](#related-items), and of the shipments with
[their orders](#lookups-with-several-values) and each order's customer:

```text
Ran a query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark in 84 ms. Requests sent: 1. Items: 7. Joined by SharePoint: Customer.
Ran a query on List Lists/Shipments on Site https://contoso.sharepoint.com/sites/sales-denmark in 163 ms. Requests sent: 2. Items: 4. Joined by SharePoint: Orders.Customer. Fetched separately: Orders (SharePoint cannot join through a lookup with several values).
```

A query that finds many items takes more requests: one for each page of 5,000, and for each page one for every 500 items that are fetched separately. So does one on
[a large List](#large-lists) that no index helps.

The level says how the query went:

| The query | Level | What its line has |
|---|---|---|
| Ran | `Information` | All of that |
| Ran, and took more than 20 requests | `Warning` | All of that, and a link to [what helps on a large List](#large-lists), since an index may be missing |
| Failed, also because its Site did not open | `Error` | The type of the exception, and SharePoint's status and the id of the request, by which Microsoft's support can find it, if SharePoint gave any |
| Was cancelled, or left half-way | `Information` | That it was, and how many items you had got by then |

```text
Ran a query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark in 5210 ms. Requests sent: 21. Items: 3. An index may be missing: https://github.com/jeppesc11/entity-framework-sharepoint/blob/main/docs/querying.md#large-lists
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark failed after 412 ms: SharePointRestServiceException. Requests sent: 1. SharePoint answered with status 500, request id 5f3a81a1-40a5-9000-c5f2-2bd0a3a7f1c4.
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark was cancelled after 1310 ms. Requests sent: 1. Items until then: 1.
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark was left half-way after 96 ms. Requests sent: 1. Items until then: 1.
```

- **The time is how long your code waited**, also for the Site to open, and [while SharePoint was busy](#when-sharepoint-is-busy). What your code does between two items of
  `AsAsyncEnumerable` is not in it.
- The List and the Site are those that the query starts from, also if it fails on another.
- A line of its own, also a `Warning`, names each item whose [key](scaffolding.md#your-own-code) has a character that no request can carry. It leaves out the text.
- No line has a value that you filter on. The message of an exception of PnP.Core may quote one, so it is not there.
- A query that [SharePoint cannot run](#what-a-query-can-do) logs nothing, since it never ran.

To see only what failed or was costly, set the category to `Warning`. If your application reads much on purpose, as an export does, let a query take more requests before the log
warns of it:

```csharp
builder.Services.AddListContext<SalesContext>(options => options.WarnOfMoreRequestsThan(100));
```

`ToQueryPlanAsync` shows all that a query sends to SharePoint, without fetching any items. It needs a connection where the CAML goes by the columns
that a List has: if SharePoint joins another List, or for a filter on an enum or a `DateOnly`, for example. For many other queries,
[it needs none](testing.md#what-a-query-sends-without-a-connection).

```csharp
var limit = new DateTime(2026, 12, 31, 0, 0, 0, DateTimeKind.Utc);
var next = context.Orders
    .Where(o => o.Stage != "Closed" && o.DueDate <= limit && o.Customer!.City == "Aarhus")
    .OrderBy(o => o.DueDate)
    .Take(50)
    .Select(o => new { o.Title, o.DueDate, Customer = o.Customer!.Title });

Console.WriteLine(await next.ToQueryPlanAsync());
var rows = await next.ToListAsync();
```

This one is a single request, in which SharePoint filters on the customer's city, orders and takes the first 50:

```text
1. Query List Lists/Orders (Order) on Site https://contoso.sharepoint.com/sites/sales-denmark (Sales) with Server Join over Customer
   Incremental results: allowed
   <View Scope="Recursive"><Query><Where><And><And><Or><Neq><FieldRef Name="Stage" /><Value Type="Text">Closed</Value></Neq><IsNull><FieldRef Name="Stage" /></IsNull></Or><Leq><FieldRef Name="Due_x0020_Date" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-12-31T00:00:00Z</Value></Leq></And><Eq><FieldRef Name="Customer_City" /><Value Type="Lookup">Aarhus</Value></Eq></And></Where><OrderBy><FieldRef Name="Due_x0020_Date" /></OrderBy></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Due_x0020_Date" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="Customer_City" /><FieldRef Name="Customer" LookupId="TRUE" /></ViewFields><Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="Customer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins><ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /><Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields><RowLimit Paged="TRUE">50</RowLimit></View>
Expected requests: 1 (one per step, and one per further page of a step's items, or 5,000 items to look through)
```

What a save logs is in [the guide to saving](saving.md#what-the-log-says). To see the plan of every query while your application runs, and what every save sends, log the categories `SharePoint.Lists.Query` and `SharePoint.Lists.Save` at `Debug`. They
then have the values that a query filters on, but never those that you save. Turn `Debug` on for these two only: PnP.Core's own log has the saved values.

Queries go to SharePoint through CSOM, and saves through its REST API. The first query on a Site also opens it, and reads which columns its Lists have. A context that is disposed
hands that on to the next one on the Site, for up to two minutes. Neither the plan nor the log counts those requests, but the time has them.

### In a trace

.NET traces each HTTP request, but all queries on a Site go to one address, so a trace does not say which List was slow. The library has an activity around the requests of each query and of each
save, which does. OpenTelemetry collects them once you name their source:

```sh
dotnet add package OpenTelemetry.Extensions.Hosting
dotnet add package OpenTelemetry.Instrumentation.Http
```

```csharp
using OpenTelemetry.Trace;

builder.Services.AddOpenTelemetry().WithTracing(tracing => tracing
    .AddSource("SharePoint.ListContext")
    .AddHttpClientInstrumentation());
```

Add the exporter of what you read your traces in. If your application has OpenTelemetry already, it only lacks the `AddSource`.

An activity is called `query` and the List, or `save` and your context, and has these tags:

| Tag | What it has |
|---|---|
| `db.collection.name` and `db.namespace` | The List that a query starts from, and its Site |
| `db.response.returned_rows` | How many items the query gave you |
| `sharepoint.sites` | The Sites of a save |
| `sharepoint.changes.add`, `sharepoint.changes.update`, `sharepoint.changes.recycle` and `sharepoint.changes.delete` | How many changes of each kind a save has |
| `sharepoint.changes.succeeded`, `sharepoint.changes.failed`, `sharepoint.changes.not_sent` and `sharepoint.changes.unknown` | How many of them had [which outcome](saving.md#what-is-refused) |
| `sharepoint.changes.version_conflicts` | How many of those that failed did so because [somebody else was faster](saving.md#when-somebody-else-was-faster) |
| `sharepoint.requests` | How many requests the query took, as the log counts them, or in how many batches the changes were sent |
| `sharepoint.throttled_ms` | For how many milliseconds requests waited, because [SharePoint throttles your application](#when-sharepoint-is-busy) |
| `sharepoint.outcome` | `Ran` for a query, `Ended` for a save, and otherwise `Failed`, `Cancelled`, or `Left` for a query that was left half-way |
| `error.type`, `db.response.status_code` and `sharepoint.request_id` | The type of the exception, and SharePoint's status and the id of the request, if it gave any |
| `db.system.name` and `db.operation.name` | `sharepoint`, and `query` or `save` |

- **All HTTP requests of a query belong to it**, also those that open the Site. If several queries need the Site at the same time, it is opened once, and those requests belong to the first.
- One that failed has the status `Error`. One that you cancelled or left has not, unless a change that a save sent before that failed.
- With `AsAsyncEnumerable`, the activity lasts until your code has had the last item, with what your code does in between. The time in the log leaves that out. What your code sends in
  between does not belong to the query.
- No tag has a value that you filter on or save, and none has the message of an exception.
- A query with an operator or a filter that [SharePoint cannot run](#what-a-query-can-do) has no activity, since it never ran.

## When SharePoint is busy

If SharePoint throttles your application, it answers 429 or 503, and says how long to wait. All requests of the application to that
tenant then wait that long, not only the one that got the answer, and are sent again. So a query that takes long need not hang: each wait is logged as a warning in the category `SharePoint.Lists.Throttling`,
and [a trace](#in-a-trace) says how long each query waited.

**A request gets 100 seconds, for all its tries and the waits between them**, and is tried at most 10 times more. A query can take several requests. When one is given up, the error
says why:

- **SharePoint throttles your application**: a query throws a `ThrottledException`. Its `RetryAfter` is how long SharePoint still asks to wait, or `null` if it did not say. A save
  throws a `SaveChangesException` that has it as its `InnerException`, and the next save sends what was not saved.
- **SharePoint is slow to answer**, or the connection has gone silent, as when a firewall drops it: a query throws a `TimeoutException`, and the next one asks again. A save has
  [an Unknown Outcome](saving.md#when-no-answer-arrives), or has sent nothing if it was still opening the Site.

Neither is an `OperationCanceledException`. That one says that your application has cancelled, so code that ignores it misses neither. PnP.Core's `options.HttpRequests.Timeout`, in
`AddPnPCore`, sets the limit: [a job can wait longer](sign-in.md#more-settings).

**`AddListContext` takes .NET's resilience handlers off the client that PnP.Core sends to SharePoint with.** Many applications have the standard one on all their HTTP clients,
as the service defaults of .NET Aspire put it there. It ends each try after 10 seconds, also that of a save which SharePoint is still working on. PnP.Core does the same work,
and its options set the limits: the timeout above, and `options.HttpRequests.SharePointRest` for how often it tries again. It does not try again after a 500 or 502. Your
other clients keep their handlers.

The client is called `SharePointRestClient`. Do not put any other handler on it that gives up or sends again. The library leaves it there, and a save that it cuts off has
[an Unknown Outcome](saving.md#when-no-answer-arrives).

[Name your application](sign-in.md#more-settings) to be served first. [The Playground](../samples/SharePoint.ListContext.Playground/README.md#when-sharepoint-is-busy-slow-or-fails)
lets you see it happen, with Dev Proxy.

**An answer without the result is an error, not an empty List.** If a proxy or a gateway on the way empties SharePoint's answer, or sends a page of its own with the status 200, a query
throws an `InvalidOperationException` that says that SharePoint's answer is missing, also when that happens to one page of many. So `AnyAsync` returns `false` only when SharePoint has
answered that there is nothing. Nobody has seen SharePoint itself answer like this.

## What requests cost

SharePoint throttles an application that uses too much. It counts that in *resource units*, not in requests. These are
[Microsoft's figures](https://learn.microsoft.com/sharepoint/dev/general-development/how-to-avoid-getting-throttled-or-blocked-in-sharepoint-online#application-throttling) of
December 2026, and they change:

- In a tenant with up to 1,000 licences, an application has 1,250 units a minute and 1,200,000 a day, for all its users together. In a larger tenant it has more.
- Microsoft's estimate is 2 units for a request, which makes some 600 requests a minute. **Expect fewer with this library.** It uses CSOM and REST, which have no fixed cost, and
  usually cost more than Microsoft Graph.

Nobody has measured what the library's requests cost. A save sends up to 100 changes in one request, as a batch. In
[a batch of Microsoft Graph](https://learn.microsoft.com/graph/json-batching), each request counts by itself, but Microsoft does not say whether that goes for REST too.

Microsoft highly recommends Graph over CSOM and REST where it is possible. The library does not use it, since it has SharePoint join Lists, and
[Microsoft's page on reading list items with Graph](https://learn.microsoft.com/graph/api/listitem-list) names no join. For some tasks, [Graph is the better choice](alternatives.md).

To send less:

- Get related items with [`Include`](#related-items), and many items by their ids with [`Contains`](#items-by-id), not with a query for each.
- Filter a large List on [an indexed column](#large-lists).
- Keep a copy of what is read often and seldom changes, such as a List of countries. If your application signs in [as each of its users](sign-in.md#as-each-of-your-users), do not
  share the copy between them: some may not be allowed to see all of it.

[The log](#seeing-what-is-sent) says how many requests each query took.

## Cancelling a query

A query ends as soon as its `CancellationToken` is cancelled, with an `OperationCanceledException`, as in Entity Framework. It does not wait for SharePoint to answer, nor for
the time that SharePoint asks to wait. So pass on the token of a web request, and it ends when its user leaves. To give a query a time limit of its own, pass the token of a
`new CancellationTokenSource(TimeSpan.FromSeconds(5))`.

- **A request that has been sent goes on.** A context sends a Site one request at a time, so its next query there waits until the cancelled one is answered. If it is not to wait,
  give it a context of its own.
- A request that still waits, because SharePoint [throttles your application](#when-sharepoint-is-busy), is not sent any more. Those that other contexts need too still are,
  such as the ones that open a Site and find its Lists.
- `EnsureUsersAsync` and `ValidateModelAsync` end in the same way. A save does not: it [waits for the batch that is under way](saving.md#in-a-web-api).

## With little time

Some hosts give your code little time. [An Azure Function with an HTTP trigger](https://learn.microsoft.com/azure/azure-functions/functions-scale#timeout) has 230 seconds to answer,
whatever its own limit is. One request of the library can take 100, and a query or a save can take several.

- **To limit a query, give it a token** [with a time limit](#cancelling-a-query). It holds for the whole query, however many requests that takes.
- **`options.HttpRequests.Timeout` limits each request**, with [its tries and waits](#when-sharepoint-is-busy), and those of saves too. So a short one has a price: a batch that is
  under way when it ends has [an Unknown Outcome](saving.md#when-no-answer-arrives), and 100 new items [take some 9 seconds](saving.md#many-at-once).
- **Put a large save in a queue, and answer at once**, as
  [Microsoft advises](https://learn.microsoft.com/azure/azure-functions/performance-reliability#avoid-long-running-functions) for long work. If the save fails, do not just run it
  all again: [some of its changes](saving.md#what-is-refused) may have been made.
- **Other instances of your application do not know that SharePoint has asked for a wait.** Only the process that got the answer waits. The others go on, until SharePoint refuses
  them too.

## Folders

- A query returns the items in every folder of a List, but not the folders themselves. To get those too, map the Entity with `Scope(ListScope.ItemsAndFolders)`
  (SharePoint's `RecursiveAll`; the default is its `Recursive`). A folder looks like any item: add a `string? ContentTypeId`, which starts with `0x0120` for folders, to tell
  them apart. Document sets come along either way. Theirs starts with `0x0120D520`. If you remove one of either kind,
  [all that is in it goes with it](saving.md#a-folder-or-a-document-set).
- A lookup can point at a folder. `Include` gives you that folder in either scope, though `FindAsync` with its id gives `null` in the default one.

## Lists that require approval

A List can require that somebody approves its items. **A query may then return items that nobody has approved**, and nothing says so. Microsoft writes that a pending item is, by default,
[visible to its creator and to those who may manage the List](https://support.microsoft.com/en-us/office/how-versioning-works-in-lists-and-libraries-0f6cd105-974f-44a4-aadb-43ac5bdfd247).
An application that signs in as itself, with full control, may be among those.

- To leave them out, filter by the status: `Where(o => o.ModerationStatus == 0)`. 0 is approved, 1 rejected, 2 pending, 3 a draft, and 4 scheduled.
- The tool gives the property to the class of every List that requires approval, and warns about it. In a class that you write yourself, add an `int? ModerationStatus`, and map it with
  `HasColumnName(o => o.ModerationStatus, "_ModerationStatus")` and `HasReadOnlyColumn(o => o.ModerationStatus)`.
- The filter is for the items that the query returns. `Include` does not look at the status of those it fills in, so check the property there.
- **What SharePoint does here has not been tried yet**: which of the items an application gets, and whether SharePoint takes the filter. So try both on your List, with an item that is
  pending. If it refuses the filter, leave that out, and check the property once the items are read.

## Several queries at once

Queries may be started at the same time on one context, e.g. with `Task.WhenAll`, but those on one Site run one after another. To run them in parallel, give each a
context of its own.
