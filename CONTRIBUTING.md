# Contributing

Is something wrong, or missing? [Open an issue](https://github.com/jeppesc11/entity-framework-sharepoint/issues). If it is about a query, include what
[`ToQueryPlanAsync`](docs/querying.md#seeing-what-is-sent) prints, but look it through first: it holds the address of your Site and the values you filter on.

## Building and testing

You need the .NET 10 SDK and the runtimes of .NET 8 and ASP.NET Core 8, but no SharePoint. `dotnet test` skips the tests that need one:
[the integration tests](tests/SharePoint.ListContext.IntegrationTests/README.md) run on a tenant that you give them, and so do
[the benchmarks](tests/SharePoint.ListContext.Benchmarks/README.md).

[The coding standards](docs/agents/coding-standards.md) say what a change has to pass. [Decisions](docs/adr) tell why the library is built this way, and
[the glossary](GLOSSARY.md) what its words mean.

## Branches and releases

Work goes on in `dev`: branch from it, and open your pull request against it. `main` is what has been released.

To release, merge `dev` into `main`, and make a release on GitHub with a new tag on `main`, called after the version: `v0.2.0`, or `v0.2.0-beta.1` for a prerelease.
[A workflow](.github/workflows/release.yml) then builds and tests what the tag is on, and puts its packages on NuGet. A tag that is on `dev` already is released when it
is merged, unless the merge squashes its commit.

## Using your own build

This packs what you have changed, and installs it in a project next to the clone:

```sh
dotnet pack --output packages -p:Version=0.1.1-mine
cd ../Contoso.Sales
dotnet new nugetconfig
dotnet nuget add source ../entity-framework-sharepoint/packages --name listcontext --configfile nuget.config
dotnet add package SharePoint.ListContext --version 0.1.1-mine
dotnet new tool-manifest
dotnet tool install SharePoint.ListContext.Tool --version 0.1.1-mine
```

- Leave out the lines that make what the project has already: a `nuget.config`, a tool manifest.
- On Windows, an absolute path to the packages needs backslashes.
- Give each build a version of its own: NuGet keeps a copy of each that it has installed, and would go on using the old one.
