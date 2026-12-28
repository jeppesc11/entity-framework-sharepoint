# SharePoint.ListContext integration tests

Runs the library against a real SharePoint Online tenant. The repository names none: [you give the tests one](#the-tenant).

```sh
LISTCONTEXT_TENANT_TESTS=1 dotnet test tests/SharePoint.ListContext.IntegrationTests
```

Without `LISTCONTEXT_TENANT_TESTS=1` every test is skipped.

## The tenant

Put it in `appsettings.local.json` in this folder, which git ignores. The benchmarks use the same file:

```json
{
  "SignIn": {
    "TenantId": "contoso.onmicrosoft.com",
    "ClientId": "00000000-0000-0000-0000-000000000000",
    "CertificateThumbprint": "0000000000000000000000000000000000000000"
  },
  "ProjectCharlie": { "SiteRoles": { "Project": "https://contoso.sharepoint.com/sites/ProjectCharlie" } },
  "ProjectAlpha": { "SiteRoles": { "Project": "https://contoso.sharepoint.com/sites/ProjectAlpha" } }
}
```

- **`SignIn`** is an app registration [with a certificate](../../docs/sign-in.md#with-a-certificate), which is in CurrentUser\My. The app needs an application
  permission that lets it create and delete Sites, such as SharePoint's `Sites.FullControl.All`. So use a tenant for development.
- **Project Charlie and Project Alpha** are what the tests call two Sites that exist already. They are only read, but some tests need
  [Lists on them](#lists-that-have-to-be-there) that nothing here makes.

On a tenant without those Lists, leave their tests out. `ProjectCharlie` can then be any communication Site that at least two people use: its
administrator comes to own the Sites that the tests make, and its people are the ones in Person columns.

```sh
LISTCONTEXT_TENANT_TESTS=1 dotnet test tests/SharePoint.ListContext.IntegrationTests --filter "Category!=ExistingLists"
```

## Lists that have to be there

The tests in the category `ExistingLists` need these. `CharlieModel.cs` and `SpikeModel.cs` have their columns. Project Charlie has two chains of four
Lists, each related to the next by a lookup:

| Set | Lists | Items per list |
|---|---|---|
| `Small` (`Bm*`) | BmMain → BmOrderTasks → BmOrders → BmCustomers | 1,000 (51 customers) |
| `Large` (`Bg*`) | BgMain → BgOrderTasks → BgOrders → BgCustomers | 10,000 (492 customers), past the list view threshold |

In the large set the lookups are indexed, and so is the title of BgOrders, but not that of BgOrderTasks. The customer C-BROAD has 5,000 of the orders.

The spike Lists `SpikeTargets` and `SpikeSources` on the same Site hold the Number, Currency and DateTime columns
projected through a Server Join and the fifteen lookups past the lookup column threshold.

`ProjectTasks` is on that Site and on Project Alpha, for `SwitchSiteTests`: one model, bound to one of the two Sites, then to
the other, and to the first again. The columns are the same on both: Title, Stage (Choice: Planned, In progress, Done),
Estimate (Number) and DependsOn (a lookup to `ProjectTasks` itself). The items are not, or reading the wrong Site would go
unnoticed. They may be changed by hand, since the tests compare with what each Site's own REST API returns, as long as each
List has an item that depends on one with an Estimate over 5.

Project Alpha is a Danish Site. `ScaffoldLanguageTests` scaffolds it as itself, and as a user whose language is English.

## Sites provisioned per run

`CrossSiteTests` needs Sites of its own: `CrossSites` (in `CrossSiteModel.cs`) creates a hub Site and two customer
Sites, `/sites/listcontext-it-<run>-hub`, `-c1` and `-c2`, fills them with a few items, and deletes them when the tests
finish, recycle bin included. A run that stops before deleting them leaves them behind; the next run deletes every Site whose
URL starts with `/sites/listcontext-it-` before creating its own. Creating and deleting the three Sites takes about half a
minute.

Every test that writes, writes only to Lists on these three Sites, which the run itself makes. Project Charlie, and any other
Site that exists already, is only read. Every test class using the Sites joins the `CrossSitesCollection`, so they share one
`CrossSites`: a second instance would delete the first one's Sites when it starts.

The managed metadata tests need a term set: the run creates one (Cloud, AI, R&D) in customer Site 1's
own site collection term group, through CSOM's taxonomy API (Microsoft Graph's term store answers 403 for the app),
and deletes the group before deleting the Sites. Such a group outlives its Site, so the next run also deletes every
term group named `Site Collection - <host>-sites-listcontext-it-…` that an earlier run left behind. Nothing is
created in the tenant's global term groups.

Creating Sites with application permissions needs an owner: the run uses the site collection administrator of Project Charlie.

The scaffolding tests (`ScaffoldTests`) run `dotnet listcontext scaffold` against the provisioned Sites. The tool signs
in by itself, with the certificate by its thumbprint, not through `Tenant`; the code it writes is compiled, validated and queried
through `Tenant`. `ItColumns` has a column of every type, the ones the scaffolding leaves out included.

`PackedToolTests` take the path of a developer who has only the packages, on .NET 8 and .NET 10. They pack the three
packages from the source into a temporary folder, install the tool from there, scaffold two of the provisioned Sites, and build and
run an application with the result. Everything NuGet and the .NET CLI write goes to that folder too, which is deleted afterwards:
nothing is installed for the user, and the user's package cache is not used. They need nuget.org, for the packages' dependencies and for the last release,
which packing compares the libraries with.

`GuideTests` make the Lists of the Playground's templates on the three Sites, scaffold them with the command of the guides, and run every sample of the guides
on them, in the order they come in. Each that finds or saves something has to give what the test says. The sample for JSON takes columns that those Lists do not have, so
it has a List of its own. The task that the guide to alternatives does twice changes the orders that the other samples look for, so it has Lists of its own too, on the hub. The guide's example of leaving the library is tried on them as well.
The sample that reads only what has changed has two Lists of its own there, and adds over 1,000 items to one, since SharePoint gives at most that many changes in one answer.
The guide's class for Sites whose Lists are called something else has two Lists on customer Site 1, with other addresses and column names than the templates'.

`TwoUsersTests` need two people, so they are skipped unless you name them. Each signs in in the browser, to a web application that then reads and saves on their behalf:

```sh
LISTCONTEXT_TENANT_TESTS=1 LISTCONTEXT_TWO_USERS=ann@contoso.onmicrosoft.com,bo@contoso.onmicrosoft.com \
  dotnet test tests/SharePoint.ListContext.IntegrationTests --filter TwoUsersTests
```

Beside its certificate, the app registration in `SignIn` needs the platform **Mobile and desktop applications** with the redirect URI `http://localhost`, a scope of its own under
**Expose an API**, and SharePoint's delegated permission `AllSites.Write`, to which an administrator has consented. The run makes the two members of the hub that it has made, and the first of them of a customer Site too, to check out a file there.

`OneSiteAppTests` try [the commands of the guide](../../docs/sign-in.md#with-a-certificate) that give an app one Site. They cannot run the commands, which an administrator does in
the browser: `Register-PnPEntraIDApp` with `Sites.Selected`, and `Grant-PnPEntraIDAppSitePermission` for a Site that has a List and is not Project Charlie. Then name the app's client id,
the thumbprint of its certificate, and that Site. The test only reads, and expects to be let in there and refused on Project Charlie:

```sh
LISTCONTEXT_TENANT_TESTS=1 \
LISTCONTEXT_ONE_SITE_APP=00000000-0000-0000-0000-000000000000,0000000000000000000000000000000000000000,https://contoso.sharepoint.com/sites/sales-denmark \
  dotnet test tests/SharePoint.ListContext.IntegrationTests --filter OneSiteAppTests
```

`TimeZoneTests` hold the rules that the library has for SharePoint's time zones against what SharePoint answers, and only read. When they fail,
SharePoint has changed a time zone or got another, and `TimeZones.txt` has to follow ([ADR 0012](../../docs/adr/0012-the-library-has-sharepoints-time-zones.md)).

`RandomQueryTests` make a List for each Entity of a model, fill them with random items, and ask them random queries, each of which has to
return what the same query does in memory. The unit tests ask the same queries of a SharePoint they simulate: these hold the simulation
to what SharePoint does. `LISTCONTEXT_RANDOM_QUERIES=400` makes 400 of each kind instead of 50, in about five minutes.
