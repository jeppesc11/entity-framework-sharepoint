# Querying

A query is LINQ on one of the context's sets, such as `context.Orders`. The library translates it to CAML, and SharePoint runs it. The examples use
[the model from Scaffolding](scaffolding.md).

```csharp
var planned = await context.Orders.Where(o => o.Stage == "Planned").OrderBy(o => o.DueDate).ToListAsync();
```

## The limits

*Refused* means a `NotSupportedException` that says what to write instead: no filter is quietly evaluated in memory. SharePoint's limits hold for CAML too, and the library's
own may be lifted one day.

| Limit | Whose | What happens there | Instead |
|---|---|---|---|
| One request looks through at most 5,000 items | SharePoint | More requests. Without a condition on an indexed column, an order other than by the id or one such column throws a `ListViewThresholdException` | [A condition on an indexed column](#large-lists) |
| A query has at most 500 conditions | Library | More are refused, since SharePoint refuses them somewhere above 1,000 | [`Contains` on a list](#many-conditions) |
| A query takes some 300 conditions on the ids of a column with several values, as "none of these" has | SharePoint | SharePoint refuses more, and the error says so | [Leave them out in memory](#many-conditions) |
| `Contains` takes 500 values in one condition | SharePoint | For the items' own ids, a request for each 500, unless there is an order. So too for a lookup with several values, and there an order is refused | [Order in memory](#items-by-id) |
| A query names some 1,500 texts, or 2,000 ids | SharePoint | `Contains` on a longer list, of any other column, takes a request for each 1,500. With an order, a `\|\|`, or [related items found first](#filters-on-a-related-item), it is one request, and SharePoint refuses it | [Ask in parts](#many-conditions) |
| A query looks up 12 columns | SharePoint | More requests for what is only read. Too many `Include`s are refused | [Fewer of them](#the-12-columns-that-sharepoint-looks-up) |
| No order by a related column, several values, several lines of text, or the id of a lookup or a person | SharePoint | Refused | [Order in memory](#ordering) |
| `Where` and `OrderBy` go before `Take` | SharePoint | Refused | Move them |
| No `Join`, `GroupBy`, `Count`, `Skip` and the like | SharePoint | Does not compile, or is refused | [What does the same](#instead-of-the-linq-methods-join-groupby-count-and-skip) |
| A filter compares a column as it is with a value: no `EndsWith`, `!` before `Contains` or `StartsWith` on text, other column, or number of values | SharePoint | Refused | [A condition that it takes](#filters) |
| A date in a filter says whether it is UTC or local | Library | Refused, as `new DateTime(2026, 12, 31)` is | [Say which](#dates) |
| No query carries half an emoji, or a control character other than a tab or a line break, nor a `\r` in a text of white space alone | SharePoint | Refused | [Take it out](#text) |
| Across a relationship of your own, no filter finds the items without a related one | SharePoint | Refused | [Look for `null` in memory](#filters-on-a-related-item) |
| An application uses so many resource units a minute, and a day | SharePoint | Its requests wait | [Send less](production.md#what-requests-cost) |
| One `Select`, with `Where` and `OrderBy` before it, and no `let` | Library | Refused | [Make everything in one](#what-a-query-can-do) |
| Queries are asynchronous | Library | `ToList()` and `foreach` throw | [`ToListAsync`](#what-a-query-can-do) |
| A filter asks of a hyperlink, a term or a `LookupItemValue?` only whether it is `null` | Library | Refused | [Compare in memory](#empty-columns) |
| More than one relationship away, as in `o.Customer!.Country!.Title`, a filter takes only text, through lookups with one value | Library | Refused | [Find the ids first](#filters-on-a-related-item) |
| In one query, the library [finds related items first](#filters-on-a-related-item) across one relationship only | Library | Refused | [Find the others' ids yourself](#finding-related-items-yourself) |
| Where the library [finds related items first](#filters-on-a-related-item), `\|\|` can only join conditions on that same related item: on its columns, on its id (`o.CustomerId == 7`), or on whether it is there (`o.Customer == null`) | Library | Refused | [`&&`, or the ids](#filters-on-a-related-item) |
| One `Any` with a condition on the items of a lookup with several values, without `!` | Library | Refused | [Find the ids first](#lookups-with-several-values) |
| 1,500 related items found first, if the query is ordered, or 500 by a lookup with several values | Library | Refused once there are more | [Order in memory](#in-order-with-many-related-items) |
| A relationship goes one way, and there is no lazy loading | Library | A customer has no `Orders`, and `Customer` is `null` | [Query the orders, or `Include`](#related-items) |
| A context sends a Site one request at a time | Library | Queries wait for each other | [A context for each](#what-a-query-can-do) |
| A request gets 100 seconds, and 10 more tries | Library | A `ThrottledException` or a `TimeoutException` | [A longer limit](production.md#when-sharepoint-is-busy) |

## What a query can do

- Build it with `Where`, `OrderBy`, `OrderByDescending`, `ThenBy`, `ThenByDescending`, `Take`, `Select`, `Include` and `ThenInclude`.
- Run it with `ToListAsync`, `ToArrayAsync` or `ToDictionaryAsync(o => o.Id)`, which throws if two items share a key, with `First`, `FirstOrDefault`, `Single`,
  `SingleOrDefault` and `Any` in their async forms, or with `AsAsyncEnumerable`, which [reads a page at a time](#large-lists). Each takes a
  [`CancellationToken`](production.md#cancelling-a-query), `AsAsyncEnumerable` with `.WithCancellation(token)`.
- A `Select` runs in memory once its columns are there, so it can call any method of yours. If you hand a method the whole order, its `Customer` is `null` unless you `Include`
  it, or the `Select` returns both the order and its customer. An empty column does not end the query: see [what it gives](#empty-values-in-a-select).
- C# makes a `Select` of a `let`, so a query on a List takes none: write what it stands for where it is used. On the items of a lookup with several values, inside the one
  `Select`, it works.
- **Keep a context for one piece of work, such as one web request, and dispose it.** It remembers what it has read, and a change that failed stays registered until
  [you deal with it](saving.md#what-is-refused). In a background service, or in Blazor Server, where a scope lasts for hours, inject `IListContextFactory<SalesContext>`, and
  make one for each piece of work: `await using var context = factory.Create();`. That costs little: a new context [takes over the connection](#seeing-what-is-sent) of the
  one before. Keep the items if you need them, but not the context: as long as something refers to it, it holds on to the versions of all that it has read, also when it is disposed.
- You can start several queries at the same time on one context, as with `Task.WhenAll`. To run those on one Site in parallel, give each a context of its own.
- **Each item comes as it was at one moment**, also if the library takes several requests to read it and somebody changes it in between. The other items may be from a moment before or
  after: SharePoint answers each request by itself. An included item that was changed on the way can be read, but an update of it is refused as
  [a version conflict](saving.md#when-somebody-else-was-faster).
- For what LINQ cannot say here, there is [CAML of your own](files.md#caml-of-your-own).

### Step by step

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
[write it with `Any`](#one-of-several-values). A part of it that does not depend on the order, such as `city != null`, is decided before the query is sent:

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

The compiler refuses the common ones (CS0619), and says what to write instead: `Join`, `LeftJoin`, `RightJoin`, `GroupJoin`, `GroupBy`, `Count`, `Sum`, `Max`, `Min`, `Average`,
`Skip`, `ElementAt`, `Last`, `All`, `Contains`, `Distinct` and `SelectMany`, and Entity Framework Core's own, such as `AsNoTracking`, `TagWith`, `ForEachAsync`,
`ExecuteUpdate`, `ExecuteDelete` and `Include("Customer")`. After another, such as `SkipWhile`, `ToListAsync` does not compile: its type arguments cannot be inferred (CS0411), or it is not
found (CS1061). On .NET 10, the error may name `AsyncEnumerable.ToListAsync`.

If you write one of the asynchronous ones yourself, such as a `CountAsync` that counts in memory, have it take an `IListQueryable<T>`: the compiler then uses yours, also in place of the
library's `ToArrayAsync` and `ToDictionaryAsync`. If it takes an `IQueryable<T>`, you still get the error.

**Join, LeftJoin, RightJoin, GroupJoin**: follow the relationship, with `Include`, `ThenInclude` or a related column. [Those are left joins](#related-items), and [others are
possible](#inner-and-right-joins).

**GroupBy, Count, Sum, Max, Min, Average, Distinct**: read only the columns you need, and do it in memory. `ToListAsync` reads every item, however many there are:

```csharp
var open = await context.Orders.Where(o => o.Stage != "Closed").Select(o => new { o.Stage }).ToListAsync();
foreach (var stage in open.GroupBy(o => o.Stage))
{
    Console.WriteLine($"{stage.Key}: {stage.Count()}");
}
```

On .NET 10, you can also write `await query.AsAsyncEnumerable().CountAsync()`: after `AsAsyncEnumerable`, .NET has methods like these itself, and runs them in memory. If you
only need to know whether there is one, use `AnyAsync`. It fetches nothing that you `Include`, and runs no `Select`. It asks SharePoint for no order either, so it
also answers on [a large List](#an-order-past-5000-items) where the order would throw.

**Last**: order it the other way, and take the first: `context.Orders.OrderByDescending(o => o.Id).FirstOrDefaultAsync()`.

**SelectMany**, which a second `from` is too: read the items with what they hold, as in `Select(s => new { s.Title, Orders = s.Orders!.Select(o => o.Title).ToList() })`, and
spread that out in memory, after `ToListAsync`.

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

Orders without a due date are not among these: ask for them on their own. On [a large List](#an-order-past-5000-items), this order is refused, since it is by two columns, unless the filter
also has a condition on an indexed column that leaves at most 5,000 items. The order of the id always works.

In the order of a text, a filter cannot ask for what comes after: the library does not translate `string.Compare`. Use [CAML of your own](files.md#caml-of-your-own), or read as
many as you need, and skip in memory.

### With Entity Framework Core in the same file

`using Microsoft.EntityFrameworkCore` brings methods for any `IQueryable<Order>`. On a set, and on an `IListQueryable<Order>`, the compiler takes this library's, as long as the
file has `using SharePoint.Lists` too. On a query that you hold as an `IQueryable<Order>`, it takes Entity Framework's. They do not know the library:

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
  the property of that name in the class. If the class has another answer for the interface, as with `string? INamed.Title => $"{Title}, {City}"`, a `Select` of `Title` alone
  gives the column all the same: select the whole item, and read it by the interface afterwards.
- A value whose type has an `==` of its own is refused, such as the `StringValues` that `Request.Query["city"]` gives. Put it in a `string?` first, which is `null` where the
  parameter is missing.
- `NaN` and infinity, which no column holds, are refused. Leave the condition out where there is no limit.

### Text

- Text is compared as SharePoint does it, without regard to upper and lower case or to spaces at the end: `o.Title == "chairs"` finds `Chairs` too. Nor does it tell `ß` from
  `ss`, or `œ` from `oe`. An emoji and the Romanian `ș` and `ț` count as nothing, so `== "Mureș"` finds `Mureț` too, and so does a filter on a related item that has `Mureș` as its
  key. [A navigation by key](scaffolding.md#your-own-code) does tell the two apart. The rest depends on the language of the Site: an English one finds `Kærby` by
  `Kaerby`, and a Danish one does not. In memory they all differ, so group by a text with `StringComparer.OrdinalIgnoreCase`.
- Every text contains the empty one, as in C#: `o.Title!.Contains("")` finds the orders that have a title.
- White space counts too: `o.Title!.Contains(" ")` finds `red chairs`. A text of spaces or tabs alone SharePoint gives back as `null`, so `o.Title == " "` finds nothing.
- A line break is looked for as it is. A text of several lines from a form in a browser has `\r\n`, and does not find one that was saved with `\n`. Look for one line at a time to
  find both.
- `string.IsNullOrEmpty(o.Title)` works, and `!` before it. `string.IsNullOrWhiteSpace` is refused, since CAML has nothing for a text of spaces alone.
- A text that was cut after 20 characters may end in half an emoji. The error names the property and the character, such as
  `U+D83D`, and not the text. The same goes for other characters that no query can carry, such as the line break `U+000B` that Word makes. A save carries that one, but no half emoji.

### Empty columns

- Any column can be compared with `null`, to find the items where it is empty, whatever its type. Otherwise an empty one counts as `null` does in C#: `o.Stage != "Closed"` finds
  the orders without a stage too, and `o.Customer!.City != "Aarhus"` those without a customer, while `o.DueDate < limit` leaves out those without a date.
- **A filter goes by the column, whatever the property says.** So with a `bool Done`, `!o.Done` finds the orders where `Done` is empty too, and the query throws at the first of
  them, since it cannot be read. With a `bool? Done`, `o.Done != true` finds them, and `o.Done == false` leaves them out. So [make every property but the id
  nullable](scaffolding.md#what-you-get).
- Of a hyperlink, you can ask `p.Link == null`, but not `p.Link!.Url == url`. Where a column takes several terms, `p.Topics!.Any()` finds the items that have one.

### One of several values

- A column with several values is asked [whether it holds one, one of some, or any](#lookups-with-several-values).
- For each of several values that are known before the query runs, such as the words in a search box, ask with `Any` or `All`, as in the first sample below. The condition can be
  any that a filter can have, and use several properties of each value: `pairs.Any(p => o.Stage == p.Stage && o.Customer!.City == p.City)`. For no values, `Any` finds nothing
  and `All` everything, as in C#. Each word [is a condition](#many-conditions). An empty word is in every text, so leave empty ones out before you ask
  with `Any`.
- For "none of these", write `!` before `Contains` on a list, as in the second. It finds the orders without a stage too, unless there is a `null` in the list. Each value
  counts as [two conditions](#many-conditions) there:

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

A query has at most 500 conditions, however they are joined. What counts is what is sent:

- `Contains` on a list is one condition for each 500 values, or two for each [run of days](#dates).
- `!=` is two, as it asks for the empty ones too, and so is each value of a `Contains` with `!` before it. On the id it is one.
- Of [a calculated column](scaffolding.md#calculated-columns), a text that a number reads as, such as `"2026"`, is asked for as both: that is two conditions, and four with `!=`.
- `Any` and `All` ask their condition once for each value, but an `Any` with `==` counts as `Contains`. A [column with several values](#lookups-with-several-values) is asked
  once for each value too, for "none of these", inside `||`, and always if it is a choice. Of conditions on ids of such a column, SharePoint takes some 300.
- Where `&&` and `||` stand inside each other by turns, SharePoint takes conditions 158 deep. A chain of either one may be as long as 500.

What the lists name counts as well: SharePoint takes some 1,500 texts or 2,000 ids in one query, and a text that is asked for as a number too counts twice. Without an order, the library asks for more in several requests, and gives you
each item once. Where it cannot, SharePoint refuses the query, and the error says how many values it names. Ask for some of them in each of several queries then, and put together
in memory what they find.

For "none of these" with many values, read the columns that you need with a `Select`, and leave the items out in memory. For many days that do not follow each other, ask for
all from the first to the last, and pick them in memory.

## Related items

`Include` and `ThenInclude` are joins, and so is a related column in a `Where` or a `Select`. This is one query, in which SharePoint joins the customers:

```csharp
var orders = await context.Orders
    .Include(o => o.Customer)
    .Where(o => o.Customer!.City == "Aarhus")
    .ToListAsync();
```

SharePoint can join across lookup columns, and take columns with a line of text, a number, an amount or a date along from the related List. The library fetches the rest in
further queries, and matches it itself: other types of columns, choices and calculated ones among them, lookups with several values, and [relationships of your
own](scaffolding.md#your-own-code), such as those to another Site. You write the same either way, and [the log](#in-the-log) says which of the two it came to.

- `Include` keeps every item, like a left join: the navigation is `null` if the lookup is empty, if the item it points at is deleted or in the recycle bin, or if no item
  has the key. The lookup keeps the id of a deleted item: `o.CustomerId` has it, and so does `o.Customer!.Id` in a `Select`.
- For the orders of a customer, query the orders: `context.Orders.Where(o => o.CustomerId == customer.Id)`.

### Only the columns you need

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

### Filters on a related item

- A filter can follow several lookups, as a `Select` can. If a customer had a lookup to its country, `o.Customer!.Country!.Title == "Denmark"` would be one request too. Where
  one of the lookups leads to no item, the column counts as empty. It has to be a line of text. For anything else, such as whether there is an item, find the customers' ids
  first, and use `ids.Contains(o.CustomerId!.Value)`. The error says how.
- A filter on a related text column is part of the join. For any other type, choices and calculated ones among them, and across a relationship of your own, the library finds the
  related items first, and then asks for the items that point at them. The comments in [the scaffolded classes](scaffolding.md#what-you-get) say which properties this is true of.
- Across a relationship of your own, `o.Product == null` would find the orders without a product, and so would `!=` and `== null` on the columns of `Product`. `Include` the
  product, and look for `null` in memory.
- A filter on `o.CustomerId`, or on `o.Customer!.Id`, goes by the id the lookup holds. `o.Customer == null` goes by the customer, as `Include` does: it finds the orders
  without one, and those whose customer is deleted or in the recycle bin. `o.CustomerId != null && o.Customer == null` finds only the latter.

### The 12 columns that SharePoint looks up

SharePoint looks up at most 12 columns for one query. The library takes more requests for those that it only reads, and refuses a query that joins, orders by or compares more. What
counts is the lookup that each `Include` follows (up to two for a `ThenInclude`), and every other lookup, person or managed metadata
column that a query reads, orders by or compares with `null`. One of which your class holds a single id does not count, such as `o.CustomerId`, or a person as an `int?`. Nor do
choices.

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
- A long list takes a request for each 1,500 values, but in an order, as here, SharePoint [refuses more than that](#many-conditions). For more, leave out the order, and order the
  items in memory.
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
- A method of yours is called with the `null`, and what it throws reaches you as it is. A variable of yours that is `null`, and a `null` that your method returns, throw as they
  do in C#.
- An empty value that .NET's own method takes no `null` for counts as one before the `.`: `o.Title!.Contains(o.Stage!)` is `false` for an order without a stage.
- A static method of .NET's that takes no `null`, such as `Math.Round` or `int.Parse`, throws for an empty value, also after `(double?)`: the same exception, which names the
  item. Check first: `o.Count == null ? null : (double?)Math.Round(o.Count.Value)`.

### Inner and right joins

`Include` keeps every order, also one without a customer. If you want only those whose customer is there, say so:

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

A query inside a `Select`, which Entity Framework has the database run for each customer, is refused.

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

SharePoint cannot join through such a lookup. So the library fetches the orders by their ids, 500 in a request, and SharePoint joins their customers in that. A `Select` fetches
only the columns of the orders that it names, unless it hands them to a method, a delegate or a comparer of yours, which may read any. `s.OrdersIds!.Count` tells how many there
are, and [a second property](scaffolding.md#two-properties-on-one-column) has their titles. Neither takes one more request.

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
- A `DateOnly` holds the day a date-only column shows in the Site's own time zone. A filter compares whole days. The library goes by SharePoint's own rules for the time zone,
  on every operating system. .NET's differ in some, and on Linux for older dates: if you convert the `DateTime` yourself there, 15 June 1960 on a Danish Site becomes the 14th.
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

The queries for each 500 ids are sent one after another. SharePoint can order only within one, so an ordered query is a single one, and slower (1.2 s for 1,000). It has
answered one that names 1,500 ids of a lookup, and refused one with 2,100. Without an order, up to 6,000 ids were tested. The items do not come in the order of the ids, and an
id that no item has is left out: compare the counts if that matters.

`Contains` works on other columns too, such as `titles.Contains(o.Title)`. On [a large List](#large-lists), it is faster if the column is indexed.

## Folders

- A query returns the items in every folder of a List, but not the folders themselves. To get those too, map the Entity with `Scope(ListScope.ItemsAndFolders)`
  (SharePoint's `RecursiveAll`; the default is its `Recursive`). A folder looks like any item: add a `string? ContentTypeId`, which starts with `0x0120` for folders, to tell
  them apart. Document sets come along either way. Theirs starts with `0x0120D520`. If you remove one of either kind,
  [all that is in it goes with it](saving.md#a-folder-or-a-document-set).
- A lookup can point at a folder. `Include` gives you that folder in either scope, though `FindAsync` with its id gives `null` in the default one.

## Lists that require approval

A List can require that somebody approves its items. **An application that signs in as itself, with full control, gets every item, approved or not**, and nothing says so. What
one with fewer permissions gets has not been tried. Microsoft writes that a pending item is, by default, [visible to its creator and to those who may manage the
List](https://support.microsoft.com/en-us/office/how-versioning-works-in-lists-and-libraries-0f6cd105-974f-44a4-aadb-43ac5bdfd247).

- To get only what is approved, filter by the status: `Where(o => o.ModerationStatus == 0)`. 0 is approved, 1 rejected, 2 pending, 3 a draft, and 4 scheduled.
- The tool gives the property to the class of every List that requires approval, and warns about it. In a class that you write yourself, add an `int? ModerationStatus`, and map
  it with `HasColumnName(o => o.ModerationStatus, "_ModerationStatus")` and `HasReadOnlyColumn(o => o.ModerationStatus)`.
- `Include` does not look at the status of the items it fills in, so check the property there.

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
- A related column has no index here, however many lookups away. A filter on one, such as `o.Customer!.City == "Aarhus"`, takes one request only with an indexed condition
  beside it.
- A lookup or person column with several values cannot be indexed, and need not be. To [ask for one of its values, for one of some, or for none at
  all](#lookups-with-several-values) takes one request, if at most 5,000 items match. "None of these" takes more, and so does any question to a choice with several values.

You index a column in SharePoint, in the List's settings, under *Indexed columns*. The library does not. By
[Microsoft's documentation](https://support.microsoft.com/en-us/sharepoint/data-and-lists/add-an-index-to-a-list-or-library-column), that works on a List of any size, for up to 20
columns.

**`AsAsyncEnumerable` holds a page of up to 5,000 items in memory at a time.** Related items are kept until the query ends, since each is one object. With an `Include` that
leads to the same List, so are all items. To hold less, [go on by the id](#instead-of-the-linq-methods-join-groupby-count-and-skip), with `Take(1000)`.

### An order past 5,000 items

**Past 5,000 items, SharePoint orders by the id, or by one indexed column that is no lookup and no person.** Any other order throws, however few items the query finds, unless
the filter has [a condition on an indexed column](#large-lists) that leaves at most 5,000. With that, you can order by anything. SharePoint indexes `Modified` by itself once a List is large, so `OrderBy(o => o.Modified)` works,
but not with `.ThenBy(o => o.Id)` after it.

You are told of such an order while the List is still small. The [Query Plan](#the-query-plan) says it of a List of any size. The log warns once the List has more than
2,500 items, one time for each List and order while your application runs:

```text
A query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark is ordered by DueDate. SharePoint refuses that once the List has more than 5,000 items, since column 'Due_x0020_Date' (DueDate) has no index. The List has 2501. Index that column, or start the filter with a condition on an indexed column, one that leaves at most 5,000 items. See https://github.com/jeppesc11/sharepoint-listcontext/blob/main/docs/querying.md#large-lists
```

Neither knows how many items your condition on an indexed column leaves. If that is more than 5,000, the order throws all the same.

### Refused rather than slow

To have a query refused rather than slow, end it with `WithoutIncrementalResults()`. It then throws a `ListViewThresholdException`.
For every query of a context, call `options.AllowIncrementalResultsByDefault(false)` where you register it. *Incremental results* is SharePoint's name for an answer in parts.

**If your application has many users, do that for every query, once the columns that you filter by have an index.** From the day that a List has more than 5,000 items, a filter
without one then throws, and nothing tells you before: the log warns of [orders](#an-order-past-5000-items) only. It is worth it, since SharePoint counts the requests of all of them
[together](production.md#what-requests-cost), and when it has the application wait, they all wait: one search without an index, on a List of a million items, takes 200
requests. [The log](production.md#of-a-query) warns of a query that takes more than 20. A query that is to read so much on purpose, such as an export, says so itself:
`context.Orders.AllowIncrementalResults().ToListAsync()`.

## Seeing what is sent

Queries go to SharePoint through CSOM, and saves through its REST API. The first query on a Site also opens it, and reads which columns its Lists have. A context that is disposed
hands that on to the next one on the Site, for up to two minutes. Neither the plan nor the log counts those requests, but the time has them.

### In the log

Every query logs one line once it has ended, in the category `SharePoint.Lists.Query`. It says how long the query took, how many requests and items there were, what SharePoint
joined, and what the library fetched or filtered separately, and why. These are the lines of the orders with [their customer](#related-items), and of the shipments with
[their orders](#lookups-with-several-values) and each order's customer:

```text
Ran a query on List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark in 84 ms. Requests sent: 1. Items: 7. Joined by SharePoint: Customer.
Ran a query on List Lists/Shipments on Site https://contoso.sharepoint.com/sites/sales-denmark in 163 ms. Requests sent: 2. Items: 4. Joined by SharePoint: Orders.Customer. Fetched separately: Orders (SharePoint cannot join through a lookup with several values).
```

A query that finds many items takes more requests: one for each page of 5,000, and for each page one for every 500 items that are fetched separately.

The line of a query that failed or took many requests [has more](production.md#of-a-query), and another level.

### The Query Plan

`ToQueryPlanAsync` shows all that a query sends to SharePoint, without fetching any items. It needs a connection where the CAML goes by the columns
that a List has: if SharePoint joins another List, or for a filter on an enum or a `DateOnly`, for example. It also connects to tell whether SharePoint will
[refuse an order](#an-order-past-5000-items) on a large List, whether [a formula](scaffolding.md#calculated-columns) gives the text that you filter by, and whether that is
[a choice that the column has](sites.md#one-model-many-sites). For many other queries, [it needs none](testing.md#what-a-query-sends-without-a-connection).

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

This one is a single request, in which SharePoint filters on the customer's city, orders and takes the first 50. That works until there are more than 5,000 orders, since their
due date has no index:

```text
1. Query List Lists/Orders (Order) on Site https://contoso.sharepoint.com/sites/sales-denmark (Sales) with Server Join over Customer
   Order: SharePoint refuses it once the List has more than 5,000 items, since column 'Due_x0020_Date' (DueDate) has no index. Index that column, or start the filter with a condition on an indexed column, one that leaves at most 5,000 items.
   Incremental results: allowed
   <View Scope="Recursive"><Query><Where><And><And><Or><Neq><FieldRef Name="Stage" /><Value Type="Text">Closed</Value></Neq><IsNull><FieldRef Name="Stage" /></IsNull></Or><Leq><FieldRef Name="Due_x0020_Date" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-12-31T00:00:00Z</Value></Leq></And><Eq><FieldRef Name="Customer_City" /><Value Type="Lookup">Aarhus</Value></Eq></And></Where><OrderBy><FieldRef Name="Due_x0020_Date" /></OrderBy></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Due_x0020_Date" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="Customer_City" /><FieldRef Name="Customer" LookupId="TRUE" /></ViewFields><Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="Customer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins><ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /><Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields><RowLimit Paged="TRUE">50</RowLimit></View>
Expected requests: 1 (one per step, and one per further page of a step's items, or 5,000 items to look through)
```

This is where each part of the query is in the CAML:

| In the query | In the CAML |
|---|---|
| `Where` | `<Where>`. A `!=` also asks for the items where the column is empty, as C# would find them |
| `o.Customer!.City`, or `Include(o => o.Customer)` | `<Joins>` says by which lookup SharePoint joins the customers, and `<ProjectedFields>` which of their columns come along |
| `Select` | `<ViewFields>`, the columns that are read |
| `OrderBy` and `Take` | `<OrderBy>` and `<RowLimit>` |

The plan has words of its own:

- *Server Join*: SharePoint joins the related items, in the same request.
- *In-Memory Join*: the library fetches the related items in a request of its own, once it knows their ids or keys.
- *Follow-up fetch*: the same, for the columns of a joined item that a join cannot bring.
- *Reverse Walk*: the library [finds the related items first](#filters-on-a-related-item), for a filter.

Errors call a relationship by a lookup column a *Lookup Relationship*, and [one of your own](scaffolding.md#your-own-code) a *Logical Relationship*.

While your application runs, [the log](production.md#what-the-log-says) can have the plan of every query, and what every save sends.
