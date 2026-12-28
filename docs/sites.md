# Several Sites

The model does not say where its Lists are, but which *Site Role* they are in: a name, such as `Hub` or `Sales`. Each context binds every Site Role to one Site, so the same
model works for every Site with the same Lists.

A Site Role is bound to the first of these that names a Site for it:

1. What you say when you create the context: `factory.Create(sites => sites.BindSiteRole("Sales", sweden))`.
2. The configuration that your application registers the context with: `AddListContext<SalesContext>(section)`.
3. What it says in code when it registers it: `AddListContext<SalesContext>(sites => sites.BindSiteRole("Sales", sweden))`.
4. What the context says itself, in `OnConfiguring`: the Site you scaffolded from.

`AddListContext` also takes both a section and code, in that order, such as the hub in one and the sales Site in the other.

## One model, many Sites

If each country has a sales Site with the same Lists, scaffold one of them, and bind `Sales` to the right one when you create the context:

```csharp
var sweden = new Uri("https://contoso.sharepoint.com/sites/sales-sweden");
await using var swedish = factory.Create(sites => sites.BindSiteRole("Sales", sweden));
```

**If you forget to bind it, the Site you scaffolded from is read, and written to.** To get an error instead, leave [the Sites out of the code](#without-sites-in-the-code).

A context is one unit of work, and keeps its Sites. For another Site, create another context.

The Sites can be in different tenants too, such as one for each customer: your application then [signs in to each of them](sign-in.md#several-tenants).

**Do not save an order that you read on one Site through a context for another.** There, its id is another order's, and `Remove` would take that one. An update is refused,
since the context did not read the order, but not if the class has [a property for the version](saving.md#an-edit-form): if both orders have the same version, as new ones
do, the other one is overwritten.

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

**A section that is missing, or misspelled, is not an error.** The context then uses the Sites you scaffolded from, which may be those of production. If you have more than one
environment, leave the Sites out of the code.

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
- **Where a List lacks a column, a query on it is refused**, and so is a save that would write the column. The error names the column and the Site.
- **Where a List lacks a choice or a content type, or requires a column that the others do not, a save that goes against it is refused.** `ValidateModelAsync` does not tell you
  of these.
- Where SharePoint calculates a column, or fills it in itself, `Add(order)` and `Update(order)` leave it out. On the other Sites they write it.

Mark a column that only some Sites have in [`OnModelCreatingPartial`](scaffolding.md#your-own-code). If only some have a `Segment` on their customers, that is
`model.Entity<Customer>().HasOptionalColumn(c => c.Segment)`. On a Site without it, a query then gives `null` for it, and a customer can still be added. Filtering on it, or saving a
value in it, is refused before anything is sent: where it matters, ask `context.Customers.HasColumnAsync(c => c.Segment)` first. Every column that is not marked must be on every
Site.

## Relating Lists on different Sites

No lookup column can do it, but the model can match a column of one List with a column of the other. [Your own code](scaffolding.md#your-own-code) relates an order to its product
on the hub that way. `Include`, `Select` and `Where` then follow it like any other relationship, though the library reads the two Lists in a query each, and
[a filter across it](querying.md#related-items) has to stand by itself.

## Addresses that others can change

**The library sends the access token to whatever host a Site Role is bound to.** It does not know which hosts are your tenant's, so whoever may change an address decides
where your application sends its token. Before you bind an address from a user, or from a List that others may edit, compare its `Host` with your tenant's, such as
`contoso.sharepoint.com`. An application for [several tenants](sign-in.md#several-tenants) has a sign-in for each host, and refuses any other.

How the text begins is not enough: `https://contoso.sharepoint.com@example.com/sites/sales` is an address on `example.com`.

## If the address is wrong

An address without `https` is refused when you create the context, since the access token would go out unencrypted.

An address that is not a Site's, or one that the app has no access to, gives PnP.Core's `SharePointRestServiceException` with the first query. Its `Error` has the status, such as
404, but it does not name the Site: look at what you bound.
