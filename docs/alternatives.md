# When something else is the better choice

This library is one of several ways to work with SharePoint's Lists from code, and not always the right one.

| Take | When |
|---|---|
| [Microsoft Graph](https://learn.microsoft.com/en-us/graph/api/resources/sharepoint) | You work with one List by itself, or with files and users, or need only [what has changed](https://learn.microsoft.com/en-us/graph/api/listitem-delta) since last time. For [reading items](https://learn.microsoft.com/en-us/graph/api/listitem-list), its documentation has a filter, and no join between Lists. [An update](https://learn.microsoft.com/en-us/graph/api/listitem-update) can be refused if the item has changed. |
| [PnP.Core](https://pnp.github.io/pnpcore/using-the-sdk/listitems-intro.html) alone | You have a few queries on small Lists, or need something other than items: files, pages, permissions, or the Lists themselves. This library is built on it, so you can also [use both](files.md). |
| [Camlex](https://github.com/sadomovalex/camlex#readme) | Your code uses CSOM and sends its own CAML, or does not know the columns until it runs. Camlex writes the CAML from C# expressions, joins too, and the name of a column can be a variable. |
| [PnPjs](https://pnp.github.io/pnpjs/) | The user looks at the List in the browser, with their own access. It is for JavaScript, such as in [a web part of the SharePoint Framework](https://pnp.github.io/pnpjs/concepts/auth-spfx/). |
| [CData's provider for Entity Framework Core](https://cdn.cdata.com/help/RSN/ado/pg_usingEFCoreIntro.htm) | You want [a real `DbContext`](https://cdn.cdata.com/help/RSN/ado/pg_efCoreCodeFirst.htm), and with it Entity Framework Core's change tracking, from a company that sells and supports it. It has [`GROUP BY`](https://cdn.cdata.com/help/RSN/ado/pg_select.htm), writes classes from your Lists too, and [does in memory](https://cdn.cdata.com/help/RSN/ado/pg_advancedqueryproc.htm) what SharePoint cannot do. |
| A database, for example with [Entity Framework Core](https://learn.microsoft.com/en-us/ef/core/) | Several changes have to be saved together or not at all, you make reports over many rows, or only your application uses the data. SharePoint makes each change by itself, and this library [has to read all the items](querying.md#instead-of-the-linq-methods-join-groupby-count-and-skip) to count them. |

## When this library is

You have several related Lists, you filter across them, and your changes must not overwrite what somebody else has saved. Then you write the query in LINQ, and the library sees
to the joins. An update is refused if the item has changed since you read it.

## The same task in PnP.Core and here

Both of these find the planned orders of customers in Aarhus, take the first ten by due date, and save a new stage for them. This is PnP.Core alone, from version 1.18. Its
`IPnPContextFactory` is there to inject:

```csharp
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace Contoso.Sales;

public sealed class PlannedOrders(IPnPContextFactory sites)
{
    private const string InAarhus = """
        <View Scope="Recursive">
          <Query>
            <Where>
              <And>
                <Eq><FieldRef Name="Stage" /><Value Type="Text">Planned</Value></Eq>
                <Eq><FieldRef Name="Customer_City" /><Value Type="Lookup">Aarhus</Value></Eq>
              </And>
            </Where>
            <OrderBy><FieldRef Name="Due_x0020_Date" /></OrderBy>
          </Query>
          <ViewFields><FieldRef Name="ID" /><FieldRef Name="Customer_City" /></ViewFields>
          <Joins>
            <Join Type="LEFT" ListAlias="Customer">
              <Eq><FieldRef Name="Customer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq>
            </Join>
          </Joins>
          <ProjectedFields><Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields>
          <RowLimit Paged="TRUE">10</RowLimit>
        </View>
        """;

    public async Task StartAsync(Uri site)
    {
        using var context = await sites.CreateAsync(site);
        var list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{site.AbsolutePath}/Lists/Orders", l => l.Id);

        var orders = new List<IListItem>();
        string? next = null;
        do
        {
            var page = await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
            {
                ViewXml = InAarhus,
                AllowIncrementalResults = true,
                PagingInfo = next,
            });
            orders.AddRange(page.Items);
            next = page.PagingInfo;
        }
        while (next is not null && orders.Count < 10);

        foreach (var order in orders.Take(10))
        {
            order["Stage"] = "In progress";
            await order.UpdateBatchAsync();
        }

        await context.ExecuteAsync();
    }
}
```

This is the first example of [the README](../README.md), with [the classes that this library's tool writes](scaffolding.md):

```csharp
var orders = await context.Orders
    .Include(o => o.Customer)
    .Where(o => o.Stage == "Planned" && o.Customer!.City == "Aarhus")
    .OrderBy(o => o.DueDate)
    .Take(10)
    .ToListAsync();

foreach (var order in orders)
{
    order.Stage = "In progress";
    context.Orders.Update(order, o => o.Stage);
}

await context.SaveChangesAsync();
```

What differs:

- **Columns.** With PnP.Core, you write their internal names as text, such as `Due_x0020_Date`. A wrong one is found when the program runs. Here they are properties, so the
  compiler finds it.
- **Pages.** SharePoint may answer with fewer orders than you asked for, though there are more. With PnP.Core, your code asks for each further page. It also sets
  `AllowIncrementalResults`, without which SharePoint refuses a query that has to look through [more than 5,000 items](querying.md#large-lists). Here the library does both.
- **What somebody else saves meanwhile.** Say that somebody closes one of the orders right after you read it. `UpdateBatchAsync` puts it in progress all the same, without an
  error, and so does `UpdateAsync`. Here that update [is refused](saving.md#when-somebody-else-was-faster), and the order stays closed.
- **What it takes.** PnP.Core alone needs no classes and no tool, and sends any CAML that you write.

Speed is no reason to choose: the query can be the same CAML, and goes through PnP.Core either way.

## If you have code already

Leave what works, whether it uses PnP.Core, Microsoft's CSOM or Camlex, and begin with one List. A new one is best. Put the context behind a class or an interface of your own, as
[`OrderEditor`](saving.md#an-edit-form) is one. The rest of your code need not know of it.

They run in one project. That has been tried with `Microsoft.SharePointOnline.CSOM` 16.1.27911.12000 and Camlex, `Camlex.Client.dll`, 5.4.3.

Code that you move to this library does some things otherwise:

- A `DateTime` that does not say whether it is UTC or local [is refused](querying.md#dates).
- `Add(order)` sends an empty property as empty, so the List's default value is not used. [Name the columns](saving.md#which-columns-are-written) to get it for the others.
- `Update(order)` empties the columns that you did not read or fill in. [Name the columns](saving.md#which-columns-are-written) to write.
- An `Update` of an object that this context neither read nor added [is refused](saving.md#items-that-this-context-did-not-read), unless it has the item's version, or you
  overwrite on purpose.

## If you want to leave again

- **You keep the classes.** They are plain, without attributes.
- **You can take the queries along.** [`ToQueryPlanAsync`](querying.md#seeing-what-is-sent) prints the CAML, joins included, and PnP.Core sends it.
- **You write the rest again**: reading the values into the classes, asking for the pages after the first, joining what SharePoint cannot, which the plan has as further steps, and
  checking the version when you save.

So keep the context behind classes of your own from the first day. Then there is one place to rewrite, and [tests need it too](testing.md#put-an-interface-in-between).

This is the query above without the library, read into the same classes. Its CAML is what `ToQueryPlanAsync` prints if you call it in place of `ToListAsync`, with the
values that the query filters on:

```csharp
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace Contoso.Sales;

public sealed class OrdersByCaml(IPnPContextFactory sites)
{
    private const string PlannedInAarhus = """
        <View Scope="Recursive"><Query><Where><And><Eq><FieldRef Name="Stage" /><Value Type="Text">Planned</Value></Eq><Eq><FieldRef Name="Customer_City" /><Value Type="Lookup">Aarhus</Value></Eq></And></Where><OrderBy><FieldRef Name="Due_x0020_Date" /></OrderBy></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Due_x0020_Date" /><FieldRef Name="Stage" /><FieldRef Name="ProductNumber" /><FieldRef Name="Customer_owshiddenversion" /><FieldRef Name="Customer_Title" /><FieldRef Name="Customer_City" /><FieldRef Name="Customer" LookupId="TRUE" /></ViewFields><Joins><Join Type="LEFT" ListAlias="Customer"><Eq><FieldRef Name="Customer" RefType="Id" /><FieldRef List="Customer" Name="ID" /></Eq></Join></Joins><ProjectedFields><Field Name="Customer_owshiddenversion" Type="Lookup" List="Customer" ShowField="owshiddenversion" /><Field Name="Customer_Title" Type="Lookup" List="Customer" ShowField="Title" /><Field Name="Customer_City" Type="Lookup" List="Customer" ShowField="City" /></ProjectedFields><RowLimit Paged="TRUE">10</RowLimit></View>
        """;

    public async Task<List<Order>> PlannedInAarhusAsync(Uri site)
    {
        using var context = await sites.CreateAsync(site);
        var list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{site.AbsolutePath}/Lists/Orders", l => l.Id);

        var orders = new List<Order>();
        string? next = null;
        do
        {
            var page = await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
            {
                ViewXml = PlannedInAarhus,
                AllowIncrementalResults = true, // The plan says so too.
                DatesInUtc = true,
                PagingInfo = next,
            });
            orders.AddRange(page.Items.Select(OrderOf));
            next = page.PagingInfo;
        }
        while (next is not null && orders.Count < 10);

        return orders.Take(10).ToList();
    }

    private static Order OrderOf(IListItem item)
    {
        var customer = item["Customer"] is IFieldLookupValue { LookupId: > 0 } found ? found : null; // An empty lookup can have the id -1.
        return new Order
        {
            Id = item.Id,
            Title = (string?)item["Title"],
            DueDate = (DateTime?)item["Due_x0020_Date"],
            Stage = (string?)item["Stage"],
            ProductNumber = (string?)item["ProductNumber"],
            CustomerId = customer?.LookupId,
            Customer = customer is null ? null : new Customer
            {
                Id = customer.LookupId,
                Title = Joined(item, "Customer_Title"),
                City = Joined(item, "Customer_City"),
            },
        };
    }

    private static string? Joined(IListItem item, string column) => (item[column] as IFieldLookupValue)?.LookupValue;
}
```
