# What it works with

| | It works with | What has been tried |
|---|---|---|
| SharePoint | SharePoint Online, in Microsoft 365. Not SharePoint Server: [PnP.Core](https://pnp.github.io/pnpcore/), which the library is built on, is made for SharePoint Online | A tenant in Microsoft's worldwide cloud. Nobody has tried [those of the US government and of China](sign-in.md#in-another-cloud) |
| .NET | .NET 8, .NET 10 and [newer ones](maintenance.md#versions-of-net). Not .NET Framework | The tests that need no tenant run on both, and on a newer one. Those on a tenant run on .NET 10 |
| The .NET SDK, to build your application | 8.0 and newer | A new application with the package and the tool's classes is built with 8.0 |
| PnP.Core | 1.18.0 and newer | The library is built and tested with 1.18.0, and tried on a tenant with 1.19.0. Every night, the tests also run with the newest, and with what is to be the next |
| Operating system | Windows, Linux and macOS | The tests that need no tenant run on each. Those on a tenant run on Windows |

**Before you take a newer PnP.Core**, try a save with it. If it no longer sends along which version of an item you read, the library [holds back updates](saving.md#what-sharepoint-refuses),
rather than overwrite what somebody else has saved.

How long each version of .NET is supported, and what a new version of the library may change, is in [what you can count on](maintenance.md).

## In the same application

- **PnP.Core itself**, for [files and everything else](files.md) that the library does not do. It goes by the `AddPnPCore` that you have.
- **Entity Framework Core**, also [in the same file](entity-framework.md#both-in-the-same-file).
- **Microsoft's CSOM and Camlex**, in [the versions that have been tried](alternatives.md#if-you-have-code-already).
- **.NET Aspire**, and whatever else gives every HTTP client a resilience handler: the library [takes that off](production.md#when-sharepoint-is-busy) the client for SharePoint.
- **OpenTelemetry**, for [traces](production.md#in-a-trace).

## Known limits

- **A query** cannot do all that LINQ can. Some of the limits are SharePoint's, and some the library's: [each of them](querying.md#the-limits), and what to do instead.
- **A save** has no transactions: [how to save changes that belong together](saving.md#changes-that-belong-together).
- **Some columns** are left out by the tool, such as those with a location or an image: [which](scaffolding.md#what-is-left-out).
- **Trimming and Native AOT** are not supported. With [two settings](production.md#in-a-trimmed-application), a trimmed application works all the same.
