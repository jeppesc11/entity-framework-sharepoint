# Scaffolding

`dotnet listcontext scaffold` reads Lists that exist in SharePoint, and writes the classes and the context to use them with. It never changes anything in
SharePoint. [Signing in](sign-in.md) says how it gets access.

The examples in these guides use the model that this command gives. Contoso has a hub with its products, and a sales Site for each country with that country's
orders and customers:

```sh
dotnet listcontext scaffold \
  --site Hub=https://contoso.sharepoint.com/sites/hub \
  --site Sales=https://contoso.sharepoint.com/sites/sales-denmark \
  --list Hub:Lists/Products=Product \
  --list Sales:Lists/Orders=Order \
  --list Sales:Lists/Customers=Customer \
  --list Sales:Lists/Shipments=Shipment \
  --context SalesContext \
  --namespace Contoso.Sales \
  --output Model
```

(In PowerShell, end the lines with a backtick instead of `\`.)

It writes `Product.cs`, `Order.cs`, `Customer.cs`, `Shipment.cs` and `SalesContext.cs`. If a Site or a List is not found, it says which, and writes nothing. These are the
Lists:

| List | Its columns |
|---|---|
| `Lists/Products` on the hub | Title, Product number (text), Price (currency) |
| `Lists/Orders` on a sales Site | Title, Due Date (date and time), Stage (choice), Product number (text), Customer (lookup to `Lists/Customers`) |
| `Lists/Customers` on a sales Site | Title, City (text) |
| `Lists/Shipments` on a sales Site | Title, Orders (lookup to `Lists/Orders` that allows several values) |

Code that uses the model needs `using Contoso.Sales;` and `using SharePoint.Lists;` at the top of its file. The examples in these guides take those two for granted, and show any
others that they need.

**Read the warnings it prints.** They name every column it left out, other than hidden and system ones, and everything the model cannot do.

Run it in the folder of your project.

## Options

| Option | What it does |
|---|---|
| `--site <Role=url>` | Required. A Site to read, and the [Site Role](sites.md) it fills: what the model calls it. Once for each Site. |
| `--list <[Role:]url[=Name]>` | [A List to scaffold](#which-lists). Once for each List. |
| `--namespace <name>` | Required. The namespace of the classes. |
| `--output <folder>` | Where to write the files. If you leave it out, that is the current folder. |
| `--context <name>` | The name of the context. If you leave it out, it is called after the Site Role, such as `SalesContext`, or `ModelContext` if there are several. With `--force`, it keeps the name that it has in the folder. |
| `--system-columns` | Includes the columns `Created`, `Modified`, `Author` and `Editor`. |
| `--no-onconfiguring` | Leaves [the Sites out of the code](sites.md#without-sites-in-the-code). |
| `--force` | Replaces the files it wrote before, when you [scaffold again](#scaffolding-again). |
| `--client-id`, `--tenant-id`, `--certificate-thumbprint` | How to [sign in](sign-in.md). |
| `--help` | Shows all of this. |
| `--version` | Shows which version of the tool you have. |

### Which Lists

- A List is named by its URL on the Site, not by its title, and after `=` comes the class for its items: `--list Lists/Orders=Order`. The URL is what comes between the
  Site's address and the page, when you open the List: `Lists/Orders` for `…/sales-denmark/Lists/Orders/AllItems.aspx`. One with a space needs quotes:
  `--list "Lists/Support cases=SupportCase"`. Characters that your shell or the tool reads as its own, such as `$` and `=`, can be percent-encoded:
  `--list "Lists/Budget %24year"`. A `%` in the URL itself is `%25`. The options that the tool prints are written that way.
- A class that you do not name is called what the List's URL is called: `Orders`, not `Order`. The file is called after the class, and Windows takes no name of more than 255
  characters: name the class yourself if the URL is that long.
- With several Sites, start with the Site Role: `--list Sales:Lists/Orders=Order`. A Site Role has no colon, and none of `$`, `` ` ``, `!` and double quotes, which a shell reads as
  its own.
- A Site without a `--list` has every visible List scaffolded that is not a document library. That includes the Events calendar that comes with new communication Sites, and
  has several columns that are left out, each with a warning. In a calendar, a recurring event is one item, not one for each date.
- `--list "Sales:*"` asks for the same Lists, and lets you name some beside it: `--list Sales:Lists/Orders=Order` to name a class, or the URL of a hidden List to include
  it.

## What you get

**The context**, `SalesContext`, has a set for each List, called after the List's URL: `Products`, `Orders`, `Customers` and `Shipments`. It uses the Sites it was scaffolded from, as a
`DbContext` that Entity Framework scaffolds uses its database, unless your application [binds others](sites.md):

```csharp
protected override void OnConfiguring(ListContextOptions options)
{
    options.BindSiteRole("Hub", new Uri("https://contoso.sharepoint.com/sites/hub"));
    options.BindSiteRole("Sales", new Uri("https://contoso.sharepoint.com/sites/sales-denmark"));
}
```

In `OnModelCreating`, it maps each class to its List:

```csharp
model.Entity<Order>()
    .ToList("Lists/Orders")
    .InSiteRole("Sales")
    .HasColumnName(e => e.DueDate, "Due_x0020_Date")
    .HasOne(e => e.Customer).ViaLookup("Customer", e => e.CustomerId);
```

You can write the same by hand: the library does not need the tool. A lookup with several values, as that of a shipment, is
`.HasMany(e => e.Orders).ViaLookup("Orders", e => e.OrdersIds)`. If you do not know the address of a List beforehand, `.ToListWithTitle("Support cases")` finds it by its
title, which people can change.

**Make every property but `Id` nullable**, as the tool does: `bool? Done`, not `bool Done`. In SharePoint, any column can be empty. One that is added to a List is empty on the items
from before, and that a column is required holds only in SharePoint's own forms. A query that has to read such an item throws if the property cannot be `null`, and says which property
it is.

**The classes** have a property for each column. They are called Entities, as in Entity Framework. This is `Order.cs`:

```csharp
/// <summary>An item of the List <c>Lists/Orders</c>.</summary>
public partial class Order
{
    /// <summary>The item's id.</summary>
    public int Id { get; set; }

    /// <summary>Title</summary>
    /// <remarks>Required.</remarks>
    public string? Title { get; set; }

    /// <summary>Due Date</summary>
    public DateTime? DueDate { get; set; }

    /// <summary>Stage</summary>
    /// <remarks>Choices: <c>Planned</c>, <c>In progress</c>, <c>Closed</c>.</remarks>
    public string? Stage { get; set; }

    /// <summary>Product number</summary>
    public string? ProductNumber { get; set; }

    /// <summary>Customer: the item's id, which is what is saved.</summary>
    public int? CustomerId { get; set; }

    /// <summary>Customer: the item itself, which <c>Include</c> fills. SharePoint joins it.</summary>
    public Customer? Customer { get; set; }
}
```

- A lookup between two scaffolded Lists of one Site becomes two properties: `CustomerId`, which is saved, and `Customer`, which `Include` fills. The second is called a
  *navigation*. Its comment says whether SharePoint joins the item, or the library [fetches it separately](querying.md#related-items).
- The comments also say what a filter on a related item costs. One on a line of text, such as `o.Customer!.City == "Aarhus"`, is part of the join. One on most other types, a
  choice among them, takes one more request, and [cannot be combined with others as freely](querying.md#filters-on-a-related-item). So does every filter on the items of a lookup with
  several values.
- A property is called what its column's internal name says: `Due_x0020_Date` is `DueDate`. If two would get the same name, one gets a number, and a warning says
  which column has the name without it.
- An internal name that says nothing, such as the `field_7` an Excel import gives, leaves it to the display name: a column shown as "Order no." is `OrderNo`. It is
  still mapped to `field_7`, since everything sent to SharePoint goes by internal names.

### Column types

| SharePoint column | Property |
|---|---|
| A line of text, multiple lines, Choice | `string?` |
| Choice with several values | `IReadOnlyList<string>?` |
| Number, Currency, Integer, Yes/No | `double?`, `decimal?`, `int?`, `bool?` |
| Date and time, date only | `DateTime?`, `DateOnly?` |
| Calculated, that gives text or a number | `string?`, `double?` |
| Person, several people | `int?`, `IReadOnlyList<int>?`: user ids on that Site |
| Hyperlink | `HyperlinkValue?` |
| Managed metadata, with several terms | `TermValue?`, `IReadOnlyList<TermValue>?` |
| Lookup to a scaffolded List | `int? CustomerId` and `Customer? Customer` |
| The same, with several values | `IReadOnlyList<int>? OrdersIds` and `IReadOnlyList<Order>? Orders` |
| Lookup to a List that is not scaffolded, with several values | `LookupItemValue?`, `IReadOnlyList<LookupItemValue>?` |

- **A List that requires approval** also gives its class an `int? ModerationStatus`, which is only read, and a warning, since
  [a query may return items that are not approved](querying.md#lists-that-require-approval).
- **A number** keeps about 15 digits, whichever type its property has. Keep a longer code, such as an 18-digit pallet number, in a text column: a `long`, a `ulong` or a
  `decimal` with a whole number of more than 15 digits, not counting the zeros at its end, [is refused](saving.md#what-is-refused) when you save it. So is `long.MaxValue` for "no
  limit", for which `null` does. A number with a fraction, such as `1m / 3`, is saved with the digits that the column keeps.
- **Multiple lines** hold HTML if the column allows formatting, both when you read them and when you save them. HTML-encode plain text for such a column: SharePoint drops
  what follows a `<` otherwise, without an error.
- **Choices** are text, since a choice such as `In progress` cannot be an enum member. In a class that you write yourself, an enum works for a column with one value, if every choice
  is a valid C# name, but you cannot order by it. If a choice is renamed, keep its old name with the same value, as in `enum Step { New = 1, Planned = 1, Closed = 2 }`: items
  from before still hold it. Both are then read as `Step.Planned`, a filter on that finds both, and a save writes the one that the column has.

### Calculated columns

- **A calculated column** is read, filtered and ordered by like any other, and never written. A formula takes an empty column for 0, as in Excel: `=[Price]*2` gives 0 for a product
  without a price, not `null`, and the day after a date that is empty is 31 December 1899. A text of no characters is `null`, as in every other column of text.
- **A calculated column of text may hold numbers all the same.** `=YEAR([Due])` gives one, and `=[Stage]` gives 0 where the stage is empty. The property has them as text,
  `"2026"` and `"0"`, and a yes or no as `"1"` or `"0"`. A filter by the whole text finds them, as `o.Year == "2026"` does. But `Contains` and `StartsWith` look only in
  what is a text to SharePoint too, and an order has the texts before the numbers.
- **And one of numbers may hold texts**, as `=LEFT([Code],4)` gives. The property has the number, but no filter by a number finds it. Have the formula give one:
  `=VALUE(LEFT([Code],4))`.
- **Where a formula fails** for an item, as `=[Price]/[Quantity]` does where the quantity is 0, the property is `null`, and the log [warns of it](production.md#of-a-query). A
  filter by the column finds that item with `!= null`, and not with `== null` or `!= 5`. If the column gives text, `!= "Closed"` finds it too, but no `!=` with a number does.

### Hyperlinks, terms and other lookups

- **Hyperlinks, terms, and lookups to a List that is not scaffolded** are small records of the library's. A `HyperlinkValue` has a `Url` and a `Description`, a `TermValue` a
  `TermId` and a `Label`, and a `LookupItemValue` a `LookupId`, the item's id, and a `LookupValue`, what the lookup shows of it. Where the column is empty, the property is
  `null`, or a list without any if the column takes several.
- To save a hyperlink or a term, make a new one: `new HyperlinkValue("https://contoso.com", "Contoso")` or `new TermValue(termId, "Furniture")`. SharePoint goes by the `TermId`,
  and puts the term's own label, whatever yours says. `null` empties the column. One without a `Url` or a `TermId` is refused.

### People

- **A person** is the id of a user, which [Saving](saving.md#people) shows how to find. To read the name too, add a `LookupItemValue? SellerShown` in
  [your own code](#your-own-code), or a list of them for several people, and map it to the same column: `model.Entity<Order>().HasColumnName(o => o.SellerShown, "Seller")`.
  Its `LookupValue` is the name. Save the person through `Seller`, and [name the columns](#two-properties-on-one-column).
- **For a person's e-mail (`Email`), add an `IFieldUserValue?`**, and let it take the column over:
  `model.Entity<Order>().Ignore(o => o.Seller).HasColumnName(o => o.SellerUser, "Seller")`. From then on, save the person through `SellerUser` too, as a
  `new FieldUserValue(userId)`: `Seller` is ignored. Without the `Ignore`, both are read, but [saving the whole order is refused](#two-properties-on-one-column). That type is
  PnP.Core's, from `PnP.Core.Model.SharePoint`, and an empty column is not `null` in it, but a value whose `LookupId` is -1. Check that first, since reading the `LookupValue`
  or `Email` of an empty one throws. A filter finds the empty ones with `== null` all the same.

### As JSON

A web API can return what an Entity holds of its columns, and receive it. The example's products have no hyperlinks, terms or lookups. With a hyperlink `Link`, managed
metadata `Category` and `Topics`, and a lookup `Supplier` to a List that is not scaffolded, ASP.NET Core writes them so:

```json
{
  "title": "Chairs",
  "link": { "url": "https://contoso.com/chairs", "description": "Our chairs" },
  "category": { "termId": "d3ae298e-4ef5-489e-a572-26fa66dbc454", "label": "Furniture" },
  "topics": [
    { "termId": "91ef9969-e764-40c9-b77c-1db907b40363", "label": "Office" },
    { "termId": "0c5d6f4b-1f0e-4f5b-9d2e-5b8a4a3f7c11", "label": "Wood" }
  ],
  "supplier": { "lookupId": 3, "lookupValue": "Fabrikam" }
}
```

Where a column is empty, that is `null`, or `[]` for one that takes several terms, lookups or people. One that takes several choices is `null` too, so a page that lists them has to
look for that first.

**PnP.Core's types cannot be returned as JSON, nor received.** That goes for the `IFieldUserValue?` that you add for a person, and for those in
[the files of 0.1.1](#files-that-011-or-an-earlier-version-wrote). Returning one fails, also where the column is empty, with an error such as
`Property Principal was not yet loaded`. The value refers to its column, and through that to the List and the whole of PnP.Core's context, and the JSON serializer goes there too.
To return a person with the name, read it as a [`LookupItemValue?`](#people). For the e-mail, take the parts that you need in a `Select`:
`p => new { p.Title, Seller = p.SellerUser!.LookupId > 0 ? p.SellerUser.Email : null }`. To receive a person, take the user id.

## Your own code

Never edit the generated files. Every class is `partial`, so put your code in files of your own, which the tool never touches. Call them something else than the generated
ones, such as `Order.Own.cs`, or put them in another folder. This one relates an order to its product on the hub. No lookup column can do that, so the two are matched by
product number:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public partial class Order
{
    /// <summary>The product with this order's product number.</summary>
    public Product? Product { get; set; }
}

public partial class SalesContext
{
    partial void OnModelCreatingPartial(ListModelBuilder model) =>
        model.Entity<Order>().HasOne(o => o.Product).ViaKey(o => o.ProductNumber, p => p.ProductNumber);
}
```

`.Include(o => o.Product)` now works like any other. The product numbers must be unique on the hub: a number that two products have fails the query. An order whose number no
product has is still returned, with `Product` as `null`.

The two numbers need not be written alike. Upper and lower case make no difference to SharePoint, nor do spaces at the end. So an order whose number is `c-100` with a space after it
gets the product `C-100`, and two products with those two numbers fail the query.

Which other texts are one number, SharePoint decides by the language of the Site that has the products. It takes `Straße 1` for `Strasse 1` on an English and on a Danish Site, but
`Kærby` for `Kaerby` only on the English one. The order gets the product that SharePoint finds by its number. If there is a product for each way to write it, the order gets the one
that is written as its own number is. A query that reads both ways to write a number may send one more request, to ask which of them a product has.

SharePoint may find a product by a number that looks different to the library. Then the query fails, and says which product it is. So it is safest to write a number alike in
both Lists.

A number may have a character that no query can carry, such as the line break `U+000B` that Word makes. An order or a product with such a number counts as one
without: `Product` is `null`, a filter on the product leaves the order out, and the log has a warning that names the List, the item and the column.

- `OnModelCreatingPartial` runs last, so what it says wins. A class can have only one, so everything you add to the model goes in there, one statement after the other. The
  other guides add [a version](saving.md#an-edit-form) to it, and [a document library](files.md#the-columns-of-files).
- A property with a setter is a column, by its internal name. That is how you read a single system column, such as `public DateTime? Created { get; set; }`, if you
  do not want all that `--system-columns` gives. The setter may be private, and a base class may declare the property, or only its
  setter: `public override string? Title => ...` is a column too, if the property that it overrides has a setter.
- A property without a setter is yours alone, such as one that works something out from the others. Use it on items you have read: a query cannot.

### Two properties on one column

A lookup with several values tells more than the ids in `OrdersIds`: also what it shows of each item, mostly the title. A second property on the same column reads that:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public partial class Shipment
{
    /// <summary>The orders as the lookup shows them. Save them through OrdersIds.</summary>
    public IReadOnlyList<LookupItemValue>? OrdersShown { get; set; }
}

public partial class SalesContext
{
    partial void OnModelCreatingPartial(ListModelBuilder model) =>
        model.Entity<Shipment>().HasColumnName(s => s.OrdersShown, "Orders");
}
```

SharePoint sends the titles along with the ids, so they take no request more. `Include(s => s.Orders)` takes one, and is for when you need more of the orders than that:

```csharp
var packed = await context.Shipments.ToListAsync();
var titles = packed.Select(s => $"{s.Title}: {string.Join(", ", s.OrdersShown!.Select(o => o.LookupValue))}").ToList();
```

- **Both are read, but only one of them can be saved at a time.** `Update(shipment)` and `Add(shipment)` write every column, and would write this one from both, so
  `SaveChangesAsync` refuses them before anything is sent. It does so whether or not the two agree.
- Name the columns to save, with one of the two: `Update(shipment, s => new { s.Title, s.OrdersIds })`. For a lookup, that is the property with the ids. For a person it is either
  `Seller` or `SellerUser`.
- The other property is not changed by that. It holds what was read until you read the item again.
- Do not use `HasReadOnlyColumn` for one of them: it closes the column for both, and `Update(shipment)` then leaves out the `OrdersIds` that you changed, without an error.
- To save whole items, have one property on the column, and `Ignore` the other.

## Scaffolding again

When the Lists have changed, run the same command with `--force`.

**Keep the command with the project**, such as in a script beside it. The files do not tell which options they were made with, and with others you get other classes.
Keep the tool's version there too, in a tool manifest, so that everybody scaffolds with the same one:

```sh
dotnet new tool-manifest
dotnet tool install SharePoint.ListContext.Tool
```

Commit the `dotnet-tools.json` that this makes. Whoever gets the project then runs `dotnet tool restore` once, and `dotnet listcontext` is that version anywhere in the
folder of the manifest.

- Without `--force`, nothing is written if any of the files exists.
- With it, files the tool generated are replaced. If a file of the same name does not start with the tool's header, it may be yours: the tool stops, and writes nothing.
- When two of you scaffold on branches of their own, git may leave a conflict in the generated files. Take one side of all of them whole, and scaffold again. The tool refuses files
  that have a conflict in them.
- **Two contexts in one folder share the classes of the Lists that both have.** Scaffold both again when such a List has changed, each with its own command. A context that does not
  know a new property can fail its queries, and the tool warns about that.
- A generated file whose List is no longer scaffolded is reported, never deleted.
- The same Lists give the same files again, so a diff shows only what changed in SharePoint. They do whoever signs in: columns are named in the Site's own language,
  whatever yours is.

### Names stay

- **A List or a column that is in the files keeps the names it has there**, and so your code goes on using the same one. If a column called `DueDate` is added
  next to `Due_x0020_Date`, the old one is still `DueDate`, and the new one is `DueDate2`, with a warning. The same goes for classes and sets, when somebody adds a List or
  you add a Site to the command. A property that is called after a display name stays when that changes, and so does a class that you named, if you leave its name out.
- The names also stay when you give a Site another Site Role, as long as the context binds its Sites itself. If you give a List's new address, name its class as before, and its
  properties stay on their columns.
- **What your own part of a class has, no new property is called.** With a `Total` of yours in `Order.Own.cs`, the property of a new column `Total` is `Total2`, with a warning. The
  tool only sees the files in the folder that it writes to, so keep yours there.
- **Nor is a new class called what a type of yours is**, in the same namespace. With an `enum Regions` of yours, the class of a new List `Regions` is `Regions2`, with a warning, also
  if the command asks for `Regions`.
- When a List or a column is gone, a new one can get its name. **Read the warning that says so**: code using the name may still compile, but now reads something else.
- To give a class another name, put it in the command: `--list Lists/Orders=Order`. To have all names given anew, delete the generated files first.
- The context keeps its name too, unless you give another with `--context`. If the folder does not tell which one the command is for, the tool asks for `--context` before you sign in:
  when there are several contexts, or the one there has none of the Sites in the command.
- **One kind of class does lose its name**: one that 0.1.1 called `TermValue`, `HyperlinkValue` or `LookupItemValue`, which are types of the library's now. It gets a number, and a
  warning has you delete the old file. Do that: the old class hides the library's type, and the context throws when it is first used.

### When a List no longer fits your classes

- An application goes by the columns that a List had up to ten minutes ago, and reads them again before it refuses anything for them. In `AddListContext`,
  `options.KeepListSchemasFor(...)` sets another time.
- To learn at startup that a List no longer fits your classes, call `await context.ValidateModelAsync()`. It throws, and names every column that is gone or has another
  type. `GetModelDeviationsAsync` returns the same as a list, for [an overview of many Sites](sites.md#an-overview-of-many-sites).
- Neither finds a line of text that somebody made a choice, or multiple lines, since a `string?` holds those too. But a filter on it
  [through a lookup](querying.md#filters-on-a-related-item) then takes one more request, and one that combines it by `||` with a condition on the order itself throws from then on.
  Scaffold again to see it: the comment of the property says so.

### Files that 0.1.1 or an earlier version wrote

**Remove the properties that you wrote for calculated columns, and then scaffold.** Those versions left the columns out, and the tool generates them now. The one for `Total` is then
called `Total`, as yours was, and your code goes on. If you leave yours in, the generated one is `Total2` beside it, with a warning, and both work. The same goes for a
`ModerationStatus` of your own, in a List that requires approval. If your part of the class is in another folder than the generated one, the tool does not see it, and the class does
not build until you remove yours.

These have PnP.Core's types for hyperlinks, terms, and lookups to a List that is not scaffolded: `IFieldUrlValue?`, `IFieldTaxonomyValue?`, `IFieldLookupValue?` and
`IFieldValueCollection?`. They work as before until you scaffold again. Then the properties keep their names, but get [the library's own types](#hyperlinks-terms-and-other-lookups). Update the package
`SharePoint.ListContext` along with the tool, since 0.1.1 does not have those. The parts of a value are called what they were, so most code that reads them still compiles. This is
what to change:

| Your code | What it becomes |
|---|---|
| `product.Link!.Url` | `product.Link?.Url` |
| `product.Supplier!.LookupId > 0` | `product.Supplier != null` |
| `product.Topics!.Values.OfType<IFieldTaxonomyValue>()` | `product.Topics!` |
| `product.Link = new FieldUrlValue("https://contoso.com", "Contoso")` | `product.Link = new HyperlinkValue("https://contoso.com", "Contoso")` |
| `product.Category = new FieldTaxonomyValue(termId, "Furniture")` | `product.Category = new TermValue(termId, "Furniture")` |
| `product.Link!.Description = "Contoso"` | `product.Link = product.Link! with { Description = "Contoso" }` |

- **The first two are not found by the compiler.** They still compile, but throw where the column is empty, since `Link` and `Supplier` are `null` there now. Look for `Link!` and
  the like. In a `Select`, `p.Link!.Url` goes on giving `null`.
- A filter such as `p => p.Link == null` stays as it is.
- To have PnP.Core's type for a column all the same, add a property of your own for it, as for [a person](#people). Do not keep such items in a cache: a value of PnP.Core's keeps
  the whole connection that it was read with in memory. The library's own types do not.

## What is left out

- Document libraries are not scaffolded, but you can [map one yourself](files.md#the-columns-of-files), and work with the columns of its files.
- Location and Image columns, calculated ones that give something else than text or a number, and the other types not in the table are left out, with a warning. So are the extra
  columns a lookup shows from its List: read those through the lookup, if it is a navigation.
- A lookup to a List that is not on the same Site is a value, not a navigation.
- Relationships that are not lookup columns are not found: add those [yourself](#your-own-code).
- A relationship goes one way, from the List that holds the lookup or the number. There is no `customer.Orders`: query the orders whose `CustomerId` is the customer's. Nor is
  there a many-to-many: a List that connects two others has a lookup to each, and `Include` takes both.
- The library does not write a managed metadata column with several terms, nor a lookup that is a value instead of a navigation. An Entity with one cannot be added,
  nor updated without naming the columns. The warning says what to do: scaffold the lookup's List too, or mark the property with `HasReadOnlyColumn` in
  `OnModelCreatingPartial`. If the column is required and has no default value, only the first lets you add items. PnP.Core
  [writes several terms](files.md#what-the-library-does-not-do), so make new items with it where such a column is required.
- A lookup or person column `X` cannot be written if its List also has a column `XId`: SharePoint would write that one instead. The library refuses to, and the tool warns
  about it.
- The tool does not read your application's configuration or sign-in.

## From a program of your own

The tool is built on the package `SharePoint.ListContext.Scaffolding`, whose `Scaffolder` takes Sites and Lists, and gives back files and warnings. If you give it the files
that are there already, their names stay. Most need only the tool.

You make a `Scaffolder` with the `IPnPContextFactory` of a program that has called `AddPnPCore`, and it signs in with the default authentication provider there. That can be one that the
tool does not have, such as one for [another cloud](sign-in.md#in-another-cloud), which has not been tried. It takes only Sites with https.
