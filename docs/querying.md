# Querying

A query is LINQ on one of the context's sets, such as `context.Orders`. The library translates it to CAML, and SharePoint runs it. The examples use
[the model from Scaffolding](scaffolding.md).

## The limits

*Refused* means a `NotSupportedException` that says what to write instead: no filter is quietly evaluated in memory. SharePoint's limits hold for CAML too, and the library's own may
be lifted one day.

| Limit | Whose | What happens there | Instead |
|---|---|---|---|
| One request looks through at most 5,000 items | SharePoint | More requests. An order other than by the id or one indexed column throws a `ListViewThresholdException` | [A condition on an indexed column](#large-lists) |
| A query has at most 500 conditions | Library | More are refused, since SharePoint refuses them somewhere above 1,000 | [`Contains` on a list](#many-conditions) |
| `Contains` takes 500 values in one condition | SharePoint | A request for each 500 ids. On a lookup with several values, an order is refused | [Order in memory](#items-by-id) |
| A query looks up 12 columns | SharePoint | More requests for what is only read. Too many `Include`s are refused | [Fewer of them](#related-items) |
| No order by a related column, several values, several lines of text, or the id of a lookup or a person | SharePoint | Refused | [Order in memory](#ordering) |
| `Where` and `OrderBy` go before `Take` | SharePoint | Refused | Move them |
| No `Join`, `GroupBy`, `Count`, `Skip` and the like | SharePoint | Does not compile, or is refused | [What does the same](#instead-of-the-linq-methods-join-groupby-count-and-skip) |
| A filter compares a column as it is with a value: no `EndsWith`, `!` before `Contains` on text, other column, or number of values | SharePoint | Refused | [A condition that it takes](#filters) |
| No query carries half an emoji, or a control character other than a tab or a line break | SharePoint | Refused | [Take it out](#filters) |
| Across a relationship of your own, no filter finds the items without a related one | SharePoint | Refused | [Look for `null` in memory](#related-items) |
| An application uses so many resource units a minute, and a day | SharePoint | Its requests wait | [Send less](#what-requests-cost) |
| One `Select`, with `Where` and `OrderBy` before it | Library | Refused | [Make everything in one](#what-a-query-can-do) |
| Queries are asynchronous | Library | `ToList()` and `foreach` throw | [`ToListAsync`](#what-a-query-can-do) |
| Of a hyperlink, a term or a lookup that is a value, a filter asks only whether it is `null` | Library | Refused | [Compare in memory](#filters) |
| More than one relationship away, a filter asks only about text, by lookups of one item | Library | Refused | [Find the ids first](#related-items) |
| A filter has the library [find related items first](#related-items) across one relationship | Library | Refused | [Find the others' ids yourself](#finding-related-items-yourself) |
| Such a condition is joined by `\|\|` only to one on the same related item, or on which id the lookup holds. Whether there is one, ask with `o.Customer == null` | Library | Refused | [`&&`, or the ids](#related-items) |
| One `Any` with a condition on the items of a lookup with several values, without `!` | Library | Refused | [Find the ids first](#lookups-with-several-values) |
| 1,500 related items found first, if the query is ordered, or 500 by a lookup with several values | Library | Refused once there are more | [Order in memory](#in-order-with-many-related-items) |
| A relationship goes one way, and there is no lazy loading | Library | A customer has no `Orders`, and `Customer` is `null` | [Query the orders, or `Include`](#related-items) |
| A context sends a Site one request at a time | Library | Queries wait for each other | [A context for each](#several-queries-at-once) |
| A request gets 100 seconds, and 10 more tries | Library | A `ThrottledException` or a `TimeoutException` | [A longer limit](#when-sharepoint-is-busy) |

## What a query can do

- Build it with `Where`, `OrderBy`, `OrderByDescending`, `ThenBy`, `ThenByDescending`, `Take`, `Select`, `Include` and `ThenInclude`.
- Run it with `ToListAsync`, `ToArrayAsync` or `ToDictionaryAsync(o => o.Id)`, which throws if two items share a key, with `First`, `FirstOrDefault`, `Single`, `SingleOrDefault` and
  `Any` in their async forms, or with `AsAsyncEnumerable`, which [reads a page at a time](#large-lists). Each takes a [`CancellationToken`](#cancelling-a-query),
  `AsAsyncEnumerable` with `.WithCancellation(token)`.
- A `Select` can work anything out from the columns it reads, with your own methods too, since it runs in memory once they are there. A method that takes the whole order sees its
  `Customer` only if you `Include` it, or if the `Select` returns both. An empty column does not end the query: see [what it gives](#empty-values-in-a-select).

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
such a part may also stand to the right of what it protects, as in `o.Title!.Contains(text) || text == null`. A `Where` that finds nothing decides for those after it too.

### Ordering

You can order by the List's own columns that hold a line of text, a number, an amount, a date, yes/no or a choice, and by the id. Items where the column is empty come first, or
last with `OrderByDescending`.

Anything else you order in memory, after `ToListAsync`. A person or a lookup that your class holds as a value, an `IFieldUserValue?` or a `LookupItemValue?`, you can order by:
SharePoint goes by the name, or by what the lookup shows.

### Instead of the LINQ methods Join, GroupBy, Count and Skip

The compiler refuses the common ones (CS0619), and what to write instead: `Join`, `LeftJoin`, `RightJoin`, `GroupJoin`, `GroupBy`, `Count`,
`Sum`, `Max`, `Min`, `Average`, `Skip`, `ElementAt`, `Last`, `All`, `Contains` and `Distinct`, and Entity Framework Core's own, such as `AsNoTracking`, `TagWith`, `ForEachAsync`,
`ExecuteUpdate`, `ExecuteDelete` and `Include("Customer")`. After another, such as `SkipWhile`,
`ToListAsync` does not compile: its type arguments cannot be inferred (CS0411), or it is not found (CS1061). On .NET 10, the error may name `AsyncEnumerable.ToListAsync`.

If you write one of the asynchronous ones yourself, such as a `CountAsync` that counts in memory, have it take an `IListQueryable<T>`: the compiler then uses yours. If it takes an
`IQueryable<T>`, you still get the error.

**Join, LeftJoin, RightJoin, GroupJoin**: follow the relationship, with `Include`, `ThenInclude` or a related column. [Those are left joins](#related-items), and [others are possible](#inner-and-right-joins).

**GroupBy, Count, Sum, Max, Min, Average, Distinct**: read only the columns you need, and do it in memory. `ToListAsync` reads every item, however many there are:

```csharp
var open = await context.Orders.Where(o => o.Stage != "Closed").Select(o => new { o.Stage }).ToListAsync();
foreach (var stage in open.GroupBy(o => o.Stage))
{
    Console.WriteLine($"{stage.Key}: {stage.Count()}");
}
```

On .NET 10, you can also write `await query.AsAsyncEnumerable().CountAsync()`: after `AsAsyncEnumerable`, .NET has methods like these itself, and runs them in memory. If you only need
to know whether there is one, use `AnyAsync`. It fetches nothing that you `Include`, runs no `Select`, and asks for no order, so it answers also where [the order](#the-limits) would
be refused.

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

- `ToListAsync` throws an `InvalidOperationException`: "The source 'IQueryable' doesn't implement 'IAsyncEnumerable<Contoso.Sales.Order>'."
- `FirstAsync`, `AnyAsync`, `CountAsync` and the like throw one too: "The provider for the source 'IQueryable' doesn't implement 'IAsyncQueryProvider'."
- `Include("Customer")` does nothing, and says nothing: every `Customer` is `null`. `Include(o => o.Customer)` is lost in the same way
  if a `Where` or the like comes after it. If none does, `AsListQueryable()` throws.

Call `AsListQueryable()` on the query first, or declare it as an `IListQueryable<Order>`.

## Filters

- Use `==`, `!=`, `<`, `<=`, `>`, `>=`, `&&`, `||`, `!` and `null`, `Contains` and `StartsWith` on text, and `Contains` on a list of values.
  `&` and `|` between two conditions mean the same as `&&` and `||`. `^` is refused.
- In place of `o.DueDate!.Value.Year == 2026`, use `o.DueDate >= from && o.DueDate < to`, and leave `ToLower` out.
- A cast that keeps every value changes nothing: `(long)o.Id == 5` is `o.Id == 5`. One that does not is refused, as `(int)o.Amount == 5` is, which would find 5.5 too.
- A filter, an order and an `Include` can come from a generic method of yours that reads the item by an interface, as with `where T : IHasId`. A property of the interface is
  the property of that name in the class.
- A value whose type has an `==` of its own is refused, such as the `StringValues` that `Request.Query["city"]` gives. Put it in a `string?` first, which is `null` where the
  parameter is missing.
- Text is compared as SharePoint does it, without regard to upper and lower case or to spaces at the end: `o.Title == "chairs"` finds `Chairs` too. Nor does it tell `ß` from
  `ss`, or `œ` from `oe`. The rest depends on the language of the Site: an English one finds `Kærby` by `Kaerby`, and a Danish one does not. In memory they all differ, so group
  by a text with `StringComparer.OrdinalIgnoreCase`.
- Every text contains the empty one, as in C#: `o.Title!.Contains("")` finds the orders that have a title.
- `string.IsNullOrEmpty(o.Title)` works, and `!` before it. `string.IsNullOrWhiteSpace` is refused, since CAML has nothing for a text of spaces alone.
- A text that was cut after 20 characters may end in half an emoji. The error names the property and the character, such as
  `U+D83D`, and not the text. So it is with other characters that no query can carry, such as the line break `U+000B` that Word makes. A save carries that one, but no half emoji.
- `NaN` and infinity, which no column holds, are refused. Leave the condition out where there is no limit.
- Any column can be compared with `null`, to find the items where it is empty, whatever its type. Otherwise an empty one counts as `null` does in C#: `o.Stage != "Closed"` finds
  the orders without a stage too, and `o.Customer!.City != "Aarhus"` those without a customer, while `o.DueDate < limit` leaves out those without a date.
- Of a hyperlink, you can ask `p.Link == null`, but not `p.Link!.Url == url`. Where a column takes several terms, `p.Topics!.Any()` finds the items that have one.
- **In a class that you write yourself, make every property but the id nullable.** [Any column can be empty](scaffolding.md#what-you-get), and a filter goes by the column,
  whatever the property says. So with `bool Done`, `!o.Done` finds the orders where `Done` is empty too, and the query throws at the first of them, since it cannot be
  read. With `bool? Done`, `o.Done != true` finds them, and `o.Done == false` leaves them out.
- A column with several values is asked [whether it holds one, one of some, or any](#lookups-with-several-values).
- For each of several values that are known before the query runs, such as the words in a search box, ask with `Any` or `All`, as in the first sample below. The condition can be
  any that a filter can have, and use several properties of each value: `pairs.Any(p => o.Stage == p.Stage && o.Customer!.City == p.City)`. For no values, `Any` finds nothing
  and `All` everything, as in C#. Each word [is a condition](#many-conditions). An empty word [is in every text](#filters), so leave empty ones out before
  you ask with `Any`.
- For "none of these", write `!` before `Contains` on a list, as in the second. It finds the orders without a stage too, unless there is a `null` in the list. Each value
  [is a condition](#many-conditions) there:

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

A query has at most 500 conditions, however they are joined. SharePoint has answered 1,000, and refused 1,500. What counts is what is sent:

- Each comparison is a condition. `!=` is two on most columns, as it asks for the items where the column is empty too. On the id it is one.
- `!leftOut.Contains(o.Stage)` is `!=` for each value, so it is four conditions above.
- `ids.Contains(o.Id)` and `titles.Contains(o.Title)` are one condition for each 500 values. So is `ids.Any(id => id == o.Id)`. With any other condition, `Any` and `All` ask it
  once for each value.
- With a list of `DateOnly`, `Contains` is two conditions for each [run of days](#dates).
- A [column with several values](#lookups-with-several-values) is asked for "none of these" with a condition for each value. So it is for "one of these" inside `||`, and always
  if it is a choice.

If SharePoint refuses a query of more than 100, the error says how many there are, and has SharePoint's own as its inner exception.

So for "one of these", use `Contains`. For "none of these" with many values, read the columns that you need with a `Select`, and leave the items out in memory.
For many days that do not follow each other, ask for all from the first to the last, and pick them in memory.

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
  same: a query leaves a navigation alone that already holds what it found, so it does not empty the id where the customer is gone. It sets
  every id and column that it reads, also where your class gives a default for one that is empty.
- A `Customer` whose getter throws while it is empty, as Entity Framework's documentation has it for one that is not nullable, can be queried and saved too. In a `Select` it is `null`
  then, as any other.
- For the orders of a customer, query the orders: `context.Orders.Where(o => o.CustomerId == customer.Id)`.
- A filter can follow several lookups, as a `Select` can. If a customer had a lookup to its country, `o.Customer!.Country!.Title == "Denmark"` would be one request too. Where one
  of the lookups leads to no item, the column counts as empty. It has to be a line of text, or a calculated one that gives text and is compared as a whole. For anything else, such as
  whether there is an item, find the customers' ids first, and use `ids.Contains(o.CustomerId!.Value)`. The error says how.
- A filter on a related text column is part of the join, and so is `==` on a calculated one that gives text. For any other type, a choice among them, and across a relationship
  of your own, the library finds the related items first, and then asks for the items that point at them. The comments in [the scaffolded classes](scaffolding.md#what-you-get) say which properties
  this is true of.
- Across a relationship of your own, `o.Product == null` would find the orders without a product, and so would `!=` and `== null` on the columns of `Product`. `Include` the
  product, and look for `null` in memory.
- A filter on `o.CustomerId`, or on `o.Customer!.Id`, goes by the id the lookup holds. `o.Customer == null` goes by the customer, as `Include` does: it finds the orders
  without one, and those whose customer is deleted or in the recycle bin. `o.CustomerId != null && o.Customer == null` finds only the latter.

**The 12 columns that SharePoint looks up** are the lookup that each `Include` follows (up to two for a `ThenInclude`), each lookup, person and managed
metadata column that is read as a field value, and each that holds several values. Ids do not count: neither those that lookups hold, such as `o.CustomerId`, nor a person read as an `int?`.

### In order, with many related items

Where the library finds the related items first, it asks for the items of 500 of them in each request. SharePoint orders each answer by itself, so with an `OrderBy` it asks for
up to 1,500 in one. **Such a query works until the day that more than 1,500 related items match**, or 500 across [a lookup with several values](#lookups-with-several-values).
Then narrow the filter, or leave out the `OrderBy`, and order the items in memory. `ToQueryPlanAsync` says of a query whether it has this limit.

### Finding related items yourself

The library finds related items first across one relationship in a query. For another one, find them yourself, and name them in the filter. In place of
`Where(o => o.Product!.Price > 1000)`, with the [relationship of your own](scaffolding.md#your-own-code) to the products:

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
| A yes/no value that is itself the condition: `s.Orders!.Where(o => o.Done!.Value)`, `o.Done!.Value ? "yes" : "no"` | Not met, and with `!` neither, as in a filter |
| Anything else: `o.Stage!.Length`, `o.DueDate!.Value`, `o.Done!.Value` | An `InvalidOperationException`, which names the item and its List, and says what to write |

- The same goes for the items of a lookup with several values, and for one that `FirstOrDefault`, `DefaultIfEmpty`, `??` or `let` does not find.
- A method of yours is called with the `null`, and what it throws reaches you as it is. A variable of yours that is `null`, and a `null` that your method returns, throw as they do in C#.
- An empty value that .NET's own method takes no `null` for counts as one before the `.`: `o.Title!.Contains(o.Stage!)` is `false` for an order without a stage.
- A static method of .NET's that takes no `null`, such as `Math.Round` or `int.Parse`, throws for an empty value, also after `(double?)`: the same exception, which names the item. Check first: `o.Count == null ? null : (double?)Math.Round(o.Count.Value)`.

### Inner and right joins

The library always asks SharePoint for a left join. An inner one would leave out the orders without a customer, and nothing would say so. SharePoint cannot promise that there are
none, even if the column is required, since only its forms enforce that. Nor is an inner join faster. If you want only the orders whose customer is there, say so:

```csharp
var withCustomer = await context.Orders
    .Include(o => o.Customer)
    .Where(o => o.Customer != null)
    .ToListAsync();
```

A filter that needs the customer does so too, such as `o.Customer!.City == "Aarhus"`.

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
- The planned orders are found first, and then the shipments that hold one of them. For more than one such `Any`, or one after `!` or beside `||`, find the orders' ids yourself,
  and use `ids.Contains(id)`.
- SharePoint answers for many ids as fast as for one, but not in "none of these", nor inside `||`: it takes some 50 ms for each there.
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

The gain is that of one query, whoever sends it. With PnP.Core alone, you can send the same `In`, written by hand, through
`LoadItemsByCamlQueryViaCsomAsync`.

The queries for each 500 ids are sent one after another. SharePoint can order only within one, so an ordered query is a single one, and slower (1.2 s for 1,000).
It has answered one that names 1,500 ids of a lookup, and refused one with 2,100. Without an order, up to 6,000 ids were tested. The items do not come in the order of the ids, and an id that no item has is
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

Register the class with `builder.Services.AddTransient<OrdersByTitle>()`. The first page needs no CAML: it is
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

If SharePoint has to look through more than 5,000 items, the library asks for the answer in parts. So a filter works on a List of any size, but how long it takes depends on
whether an index helps:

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

You index a column in SharePoint, in the List's settings, under *Indexed columns*. The library does not.

**The indexed column to order by past 5,000 items cannot be a lookup or a person.** Any other order throws, however few items the query finds. If `Modified` is indexed, `OrderBy(o => o.Modified)` works, but not with `.ThenBy(o => o.Id)` after it. With a
condition as above in the filter, you can order by anything.

You are told while the List is still small. The [Query Plan](#seeing-what-is-sent) says it of a List of any size. The log warns once the List has more than 2,500 items, one time for each List and order
while your application runs:

```text
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark is ordered by DueDate. SharePoint refuses that once the List has more than 5,000 items, since column 'Due_x0020_Date' (DueDate) has no index. The List has 2501. Index that column, or start the filter with a condition on an indexed column, one that leaves at most 5,000 items. See https://github.com/jeppesc11/entity-framework-sharepoint/blob/main/docs/querying.md#large-lists
```

Neither knows how many items your condition on an indexed column leaves. If that is more than 5,000, the order throws all the same.

**`AsAsyncEnumerable` holds a page of up to 5,000 items in memory at a time.** Related items are kept until the query ends, since each is one object. With an `Include` that leads to
the same List, so are all items. To hold less, [go on by the id](#instead-of-the-linq-methods-join-groupby-count-and-skip), with `Take(1000)`.

To have a query refused rather than slow, end it with `WithoutIncrementalResults()`. It then throws the same exception.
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

A query that finds many items takes more requests: one for each page of 5,000, and for each page one for every 500 items that are fetched separately.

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
- A line of its own, also a `Warning`, names each item whose [key](scaffolding.md#your-own-code) has a character that no query can carry. It leaves out the text.
- No line has a value that you filter on. The message of an exception of PnP.Core may quote one, so it is not there.
- One more `Warning` tells of an order that [SharePoint will refuse](#large-lists) once the List has grown.
- A query that is [refused](#the-limits) logs nothing.

To see only what failed or was costly, set the category to `Warning`. If your application reads much on purpose, as an export does, let a query take more requests before the log
warns of it:

```csharp
builder.Services.AddListContext<SalesContext>(options => options.WarnOfMoreRequestsThan(100));
```

`ToQueryPlanAsync` shows all that a query sends to SharePoint, without fetching any items. It needs a connection where the CAML goes by the columns
that a List has: if SharePoint joins another List, or for a filter on an enum or a `DateOnly`, for example. It also connects to tell whether SharePoint will
[refuse an order](#large-lists) on a large List. For many other queries, [it needs none](testing.md#what-a-query-sends-without-a-connection).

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

This one is a single request, in which SharePoint filters on the customer's city, orders and takes the first 50. That works until there are more than 5,000 orders, since their due date has no index:

```text
1. Query List Lists/Orders (Order) on Site https://contoso.sharepoint.com/sites/sales-denmark (Sales) with Server Join over Customer
   Order: SharePoint refuses it once the List has more than 5,000 items, since column 'Due_x0020_Date' (DueDate) has no index. Index that column, or start the filter with a condition on an indexed column, one that leaves at most 5,000 items.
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
| `sharepoint.changes.succeeded`, `sharepoint.changes.failed`, `sharepoint.changes.not_sent` and `sharepoint.changes.unknown` | How many of them had [which outcome](saving.md#what-sharepoint-refuses) |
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
- A query with an operator or a filter that is [refused](#the-limits) has no activity.

## When SharePoint is busy

If SharePoint throttles your application, it answers 429 or 503, and says how long to wait. All requests of the application to that
tenant then wait that long, and are sent again. So a query that takes long need not hang: each wait is logged as a warning in the category `SharePoint.Lists.Throttling`, and
[a trace](#in-a-trace) says how long each query waited.

**The 100 seconds are for a request with all its tries and waits**, and a query can take several. When one is given up, the error says why:

- **SharePoint throttles your application**: a query throws a `ThrottledException`. Its `RetryAfter` is how long SharePoint still asks to wait, or `null` if it did not say. A save
  throws a `SaveChangesException` that has it as its `InnerException`, and the next save sends what was not saved. Its batches have 100 seconds each, but once these are up for one,
  the save sends no more to that Site.
- **SharePoint is slow to answer**, or the connection has gone silent, as when a firewall drops it: a query throws a `TimeoutException`, and the next one asks again. A save has
  [an Unknown Outcome](saving.md#when-no-answer-arrives), or has sent nothing if it was still opening the Site.
- **An HTTP handler of your own did not pass the request on**: that is a `TimeoutException` too, and its message says so. SharePoint has not been asked anything then.

Neither is an `OperationCanceledException`, so code that ignores a cancelled query misses neither. PnP.Core's `options.HttpRequests.Timeout`, in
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

## Cancelling a query

A query ends as soon as its `CancellationToken` is cancelled, with an `OperationCanceledException`, as in Entity Framework. It does not wait for SharePoint to answer, nor for
the time that SharePoint asks to wait. So pass on the token of a web request, and it ends when its user leaves. To give a query a time limit of its own, pass the token of a
`new CancellationTokenSource(TimeSpan.FromSeconds(5))`.

- **A request that has been sent goes on.** A context sends a Site one request at a time, so its next query there waits until the cancelled one is answered. If it is not to wait,
  give it a context of its own.
- A request that still waits, because SharePoint [throttles your application](#when-sharepoint-is-busy) or your user has not signed in yet, is not sent any more. One that other
  contexts wait for too still is, such as one that opens a Site or finds its Lists.
- **A user who closes the window to sign in is not reported to anybody.** The query waits for them until you cancel it. The next query then asks them to sign in again.
- `EnsureUsersAsync` and `ValidateModelAsync` end in the same way. A save does not: it [waits for the batch that is under way](saving.md#cancelling-a-save).

## With little time

Some hosts give your code little time. [An Azure Function with an HTTP trigger](https://learn.microsoft.com/azure/azure-functions/functions-scale#timeout) has 230 seconds to answer,
whatever its own limit is. A query or a save can take several requests, of up to [100 seconds](#when-sharepoint-is-busy) each.

- **To limit a query, give it a token** [with a time limit](#cancelling-a-query). It holds for all its requests.
- **`options.HttpRequests.Timeout` limits each request**, with [its tries and waits](#when-sharepoint-is-busy), and those of saves too. So a short one has a price: a batch that is
  under way when it ends has [an Unknown Outcome](saving.md#when-no-answer-arrives), and 100 new items [take some 9 seconds](saving.md#many-at-once).
- **Put a large save in a queue, and answer at once**, as
  [Microsoft advises](https://learn.microsoft.com/azure/azure-functions/performance-reliability#avoid-long-running-functions) for long work. If the save fails, do not just run it
  all again: [some of its changes](saving.md#what-sharepoint-refuses) may have been made.
- **Other instances of your application do not know that SharePoint has asked for a wait.** They go on, until SharePoint refuses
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
- `Include` does not look at the status of the items it fills in, so check the property there.
- **What SharePoint does here has not been tried yet**: which of the items an application gets, and whether SharePoint takes the filter. So try both on your List, with a pending item. If it refuses the filter, check the property
  once the items are read.

## Several queries at once

Queries may be started at the same time on one context, e.g. with `Task.WhenAll`. To run those on one Site in parallel, give each a context of its own.
