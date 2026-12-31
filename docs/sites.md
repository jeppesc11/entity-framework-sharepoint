# Several Sites

The model does not say where its Lists are, but which *Site Role* they are in: a name, such as `Hub` or `Sales`. Each context binds every Site Role to one Site, so the same
model works for every Site with the same Lists.

A Site Role is bound to the first of these that names a Site for it:

1. What you say when you create the context: `factory.Create(sites => sites.BindSiteRole("Sales", sweden))`. The `factory` is an
   `IListContextFactory<SalesContext>`, which `AddListContext` registers, and which you inject.
2. The configuration that your application registers the context with: `AddListContext<SalesContext>(section)`.
3. What it says in code when it registers it: `AddListContext<SalesContext>(sites => sites.BindSiteRole("Sales", sweden))`.
4. What the context says itself, in `OnConfiguring`: the Site you scaffolded from.

You can give `AddListContext` both a section and code, such as the hub in the one and the sales Site in the other. If both name a Site Role, the section wins.

## One model, many Sites

If each country has a sales Site with the same Lists, scaffold one of them, and bind `Sales` to the right one when you create the context:

```csharp
var sweden = new Uri("https://contoso.sharepoint.com/sites/sales-sweden");
await using var swedish = factory.Create(sites => sites.BindSiteRole("Sales", sweden));
```

**The Lists must be alike in three things**, as those made from one template are:

- **The address of each List**, such as `Lists/Orders`. For the library that a Site comes with, that depends on [the language of the Site](files.md#the-columns-of-files).
- **The internal names of its columns**, such as `Due_x0020_Date`.
- **The choices that your code names.** Where `Planned` is called `Planlagt`, a filter on `"Planned"` finds nothing, without an error. The log
  [warns of it](production.md#of-a-query) once such a query has run.

[`ValidateModelAsync`](#sites-that-are-not-quite-alike) finds a difference in the first two, but not in the choices: compare those yourself. Lists that were made by hand often
differ. If yours do, see [Lists that are called something else](#lists-that-are-called-something-else).

**If you forget to bind `Sales`, the Site you scaffolded from is read, and written to.** To get an error instead, leave [the Sites out of the code](#without-sites-in-the-code).

A context is one unit of work, and keeps its Sites. For another Site, create another context.

The Sites can be in different tenants too, such as one for each customer: your application then [signs in to each of them](sign-in.md#several-tenants).

**An order that you read on one Site cannot be saved through a context for another.** There, its id is another order's, so `Update` and `Remove` are refused, and nothing is
sent. To change the other order, read it there, or make a new object with its id. To copy an order, `Add` a new object.

**The library cannot tell where an order comes from that a form or a file has brought back.** That is a new object. Have the Site travel with it, and compare it before you save, or
you change the order that has the same id on the other Site.

### Reading many at once

Give each Site a context of its own, and start them together:

```csharp
Uri[] countries =
[
    new("https://contoso.sharepoint.com/sites/sales-denmark"),
    new("https://contoso.sharepoint.com/sites/sales-sweden"),
];

var open = await Task.WhenAll(countries.Select(async country =>
{
    await using var sales = factory.Create(sites => sites.BindSiteRole("Sales", country));
    var orders = await sales.Orders.Where(o => o.Stage != "Closed").Select(o => new { o.Title, o.DueDate }).ToListAsync();
    return new { country, orders };
}));
```

- An order does not know which Site it is from, so return the Site with it, as here.
- If one Site fails, so does the whole. Catch the error inside, if the others should count.
- The library does not know which Sites you have: keep the list of them yourself, such as in a List on the hub. If others may edit it,
  [look at the addresses](#addresses-that-others-can-change) before you bind them.

## Sites in configuration

Your application can name the Sites in its configuration, so that each environment, such as test and production, has its own:

```json
{
  "SalesContext": {
    "SiteRoles": {
      "Hub": "https://contoso.sharepoint.com/sites/hub",
      "Sales": "https://contoso.sharepoint.com/sites/sales-denmark"
    }
  }
}
```

Register the context with that section: `AddListContext<SalesContext>(builder.Configuration.GetSection("SalesContext"))`. As an environment variable, the last of them is
`SalesContext__SiteRoles__Sales`. Name only Site Roles that your model has: with any other, creating the context fails.

**A section that is missing, or misspelled, is not an error.** The context then uses the Sites you scaffolded from, which may be those of production.
[Leave the Sites out of the code](#without-sites-in-the-code) if you have more than one environment.

## Without Sites in the code

Scaffold with `--no-onconfiguring`, and `SalesContext` names no Site. Your application then binds them all, and creating the context fails if it forgets one.

The tool prints the section to put in your configuration, with every Site Role in it. Keep those that never vary, such as `Hub`. Take out those that you bind for each context,
such as `Sales`, or forgetting one is no error again.

If you bind a Site Role for each context, inject `IListContextFactory<SalesContext>`. `SalesContext` itself can only be injected if every Site Role is bound when it is registered.

## Sites that are not quite alike

A Site may lack a List or a column that the others have, such as one that was added later. Scaffold the Site that has the most, and find out how the others differ:

```csharp
await using var swedish = factory.Create(sites => sites.BindSiteRole("Sales", new Uri("https://contoso.sharepoint.com/sites/sales-sweden")));
await swedish.ValidateModelAsync(); // Throws, and names every List and column that is not there, or has another type.
```

Do this for each Site when you set it up, or in the tests of your deployment. Otherwise your users find out how it differs, since each Site goes by the columns of its own
Lists, whichever Site your application read before:

- **Where a List is not there, a query or a save on it fails**, and the other Lists can be used. The error names the List and the Site, and says that whoever is signed in may have no
  access to it, since SharePoint may give the same answer for that. Nobody has tried it as a user who may not see a List.
- **Where a List lacks a column, a query on it fails**, before anything is sent, and so does a save that would write the column. The error names the column and the Site.
- **Where a List lacks a choice or a content type, or requires a column that the others do not, a save that goes against it is refused.** `ValidateModelAsync` does not tell you
  of these. If a List requires a column that your class does not have, [the overview](#an-overview-of-many-sites) does.
- Where SharePoint calculates a column, or fills it in itself, `Add(order)` and `Update(order)` leave it out. On the other Sites they write it.

Mark a column that only some Sites have in [`OnModelCreatingPartial`](scaffolding.md#your-own-code). If only some have a `Segment` on their customers, that is
`model.Entity<Customer>().HasOptionalColumn(c => c.Segment)`. On a Site without it, a query then gives `null` for it, and a customer can still be added. Filtering on it, or saving a
value in it, fails before anything is sent: where it matters, ask `context.Customers.HasColumnAsync(c => c.Segment)` first. Every column that is not marked must be on every
Site.

### An overview of many Sites

`GetModelDeviationsAsync` finds what `ValidateModelAsync` throws for, and returns it as a list, which is empty if the Site fits. So you can show how all your Sites differ, or correct
them:

```csharp
Uri[] salesSites =
[
    new("https://contoso.sharepoint.com/sites/sales-denmark"),
    new("https://contoso.sharepoint.com/sites/sales-sweden"),
];

var overview = new List<ModelDeviation>();
foreach (var site in salesSites)
{
    await using var sales = factory.Create(sites => sites.BindSiteRole("Sales", site));
    overview.AddRange((await sales.GetModelDeviationsAsync()).Where(deviation => deviation.Site == site)); // Not those of the hub, once for each Site.
}

foreach (var deviation in overview)
{
    Console.WriteLine($"{(deviation.StopsOnlyAdds ? "Nothing can be added" : "Does not fit")}: {deviation}");
}
```

- Each has its `Site`, its `List` and the internal name of its `Column`, which is `null` if the List itself is missing. Its `Message`, which is also
  its text, is the sentence that `ValidateModelAsync` has for it. All of it is there as JSON too, for a web page.
- **`StopsOnlyAdds` is set for a required column that your class does not have, or only reads.** If it has no default value, every `Add` to that List is refused, but queries and updates
  work. `ValidateModelAsync` does not throw for it, so an application that only reads still starts.

When the Lists are to change on all the Sites, work in this order:

1. **Change the Lists**, by applying the changed template to every Site. A column that is added does no harm to the application that runs already, unless it is required and
   has no default value.
2. **[Scaffold again](scaffolding.md#scaffolding-again)**, from a Site that has been changed.
3. **Look at each Site** with the new classes, before you put them into use. Where a Site differs, the template did not get through: apply it there again, and look once more.

The other way around, the new classes meet Sites without the new column, and every query on that List fails there.

## Lists that are called something else

If the Lists of some Sites have other addresses, or their columns other internal names, write a class for those Sites that derives from the scaffolded one, and says only what
differs:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public sealed class ImportedSalesContext(ListContextOptions options) : SalesContext(options)
{
    protected override void OnModelCreating(ListModelBuilder model)
    {
        base.OnModelCreating(model);
        model.Entity<Customer>().ToList("Lists/Kunder");
        model.Entity<Order>()
            .ToList("Lists/Ordrer")
            .HasColumnName(o => o.DueDate, "field_7")
            .HasOne(o => o.Customer).ViaLookup("Kunde", o => o.CustomerId);
    }
}
```

Register it beside the other one. If you give that one a section or code, give this one the same:

```csharp
builder.Services.AddListContext<SalesContext>();
builder.Services.AddListContext<ImportedSalesContext>();
```

Its factory is an `IListContextFactory<SalesContext>` too, so only the code that chooses between them has to know of it:

```csharp
using SharePoint.Lists;

namespace Contoso.Sales;

public sealed class SalesSites(IListContextFactory<SalesContext> scaffolded, IListContextFactory<ImportedSalesContext> imported)
{
    public SalesContext Create(Uri site, bool isImported)
    {
        IListContextFactory<SalesContext> factory = isImported ? imported : scaffolded;
        return factory.Create(sites => sites.BindSiteRole("Sales", site));
    }
}
```

- **Do not map by something that the constructor is given, such as the customer.** `OnModelCreating` runs once for each class, and not for each context. All customers would get
  the model of the first, without an error. Each way that the Lists can differ needs a class of its own.
- A class cannot make up for other choices. Give the Lists the same ones, or have your code compare with what that Site calls them. A filter may ask for both
  names, as in `o.Stage == "Planned" || o.Stage == "Planlagt"`.

## Relating Lists on different Sites

No lookup column can do it, but the model can match a column of one List with a column of the other. [Your own code](scaffolding.md#your-own-code) relates an order to its product
on the hub that way. `Include`, `Select` and `Where` then follow it like any other relationship, though the library reads the two Lists in a query each. You
can join [a filter across it](querying.md#filters-on-a-related-item) to others with `&&`, but not with `||`.

## Addresses that others can change

**The library sends the access token to whatever host a Site Role is bound to.** It does not know which hosts are your tenant's, so whoever may change an address decides
where your application sends its token. Before you bind an address from a user, or from a List that others may edit, compare its `Host` with your tenant's, such as
`contoso.sharepoint.com`. An application for [several tenants](sign-in.md#several-tenants) has a sign-in for each host, and refuses any other.

How the text begins is not enough: `https://contoso.sharepoint.com@example.com/sites/sales` is an address on `example.com`.

## If the address is wrong

An address without `https` is refused when you create the context, since the access token would go out unencrypted.

An address that is not a Site's, or one that the app has no access to, fails the first query with PnP.Core's `SharePointRestServiceException`. That says only "SharePoint Rest service
exception", but the line in [the log](production.md#of-a-query) has the Site and the status, such as 404. A save throws a `SaveChangesException` in which every change is
`NotSent`, with that as its `InnerException`.
