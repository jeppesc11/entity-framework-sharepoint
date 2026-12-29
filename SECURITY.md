# Security

## Report a vulnerability

**Report it in private**, [on GitHub](https://github.com/jeppesc11/sharepoint-listcontext/security/advisories/new). Do not open an issue, since everybody can read those. Say:

- which version of the library, of PnP.Core and of .NET you use
- what somebody could do with it, such as read or save as another user
- how to make it happen, with no real names, ids or tokens of your tenant

There is one maintainer, and [no promise of how soon you get an answer](docs/maintenance.md#who-maintains-it). Once a fix is out, the report is published, and names you if you like.

What the library does on purpose is no vulnerability, such as that an `Update` with `overwrite: true` checks no version. If it surprises you, [open an issue](https://github.com/jeppesc11/sharepoint-listcontext/issues).

## Which versions get a fix

The newest one. A fix comes as a new version, and no older one gets it too.

## Who can publish

Packages come from [a workflow](.github/workflows/release.yml) in this repository, which signs in to NuGet by itself: there is no key that could be stolen. The maintainer approves each release before its packages
are on NuGet.
