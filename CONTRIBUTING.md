# Contributing

Is something wrong, or missing? [Open an issue](https://github.com/jeppesc11/sharepoint-listcontext/issues). If it is about a query, include what
[`ToQueryPlanAsync`](docs/querying.md#the-query-plan) prints, but look it through first: it holds the address of your Site and the values you filter on.

**A vulnerability does not go in an issue**, which everybody can read: [report it in private](SECURITY.md).

## Building and testing

You need the .NET 10 SDK and the runtimes of .NET 8 and ASP.NET Core 8, but no SharePoint. `dotnet test` skips the tests that need one:
[the integration tests](tests/SharePoint.ListContext.IntegrationTests/README.md) run on a tenant that you give them, and so do
[the benchmarks](tests/SharePoint.ListContext.Benchmarks/README.md).

`LISTCONTEXT_TEST_CULTURE=sv-SE dotnet test` runs the tests as on a machine that is set to Swedish. The build of a pull request also runs them so, and under `ar-SA` and `th-TH`.

[The coding standards](docs/agents/coding-standards.md) say what a change has to pass. [Decisions](docs/adr) tell why the library is built this way, and
[the glossary](GLOSSARY.md) what its words mean.

## The way of a query

1. [`ListQueryProvider`](src/SharePoint.ListContext/Querying/ListQueryProvider.cs) gets the expression when a method such as `ToListAsync` ends the query.
2. [`QueryTranslator`](src/SharePoint.ListContext/Querying/QueryTranslator.cs) turns it into a `LogicalQuery`, with
   [`PredicateTranslator`](src/SharePoint.ListContext/Querying/PredicateTranslator.cs) for a `Where` and
   [`ProjectionTranslator`](src/SharePoint.ListContext/Querying/ProjectionTranslator.cs) for a `Select`. Most of what SharePoint cannot do is refused here, before anything is sent.
3. [`QueryPlanner`](src/SharePoint.ListContext/Planning/QueryPlanner.cs) decides what SharePoint joins and what is fetched separately, and writes the CAML. The result is the
   [`QueryPlan`](src/SharePoint.ListContext/QueryPlan.cs) that `ToQueryPlanAsync` gives.
4. [`QueryExecutor`](src/SharePoint.ListContext/Execution/QueryExecutor.cs) has the plan made, and runs its steps through
   [`ISharePointGateway`](src/SharePoint.ListContext/Gateway/ISharePointGateway.cs), the only place that talks to SharePoint.
5. [`Materializer`](src/SharePoint.ListContext/Execution/Materializer.cs) makes Entities of the rows, and a
   [`NavigationFiller`](src/SharePoint.ListContext/Execution/NavigationFiller.cs) fills in what was fetched separately.

For a save, [`ChangePlanner`](src/SharePoint.ListContext/Writing/ChangePlanner.cs) makes the requests, and [`ChangeSaver`](src/SharePoint.ListContext/Writing/ChangeSaver.cs)
sends them through the same gateway.

Most tests ask the public API over [a fake gateway](tests/SharePoint.ListContext.Tests/FakeSharePointGateway.cs), and see what is sent and what comes back.
[Random queries](tests/SharePoint.ListContext.Tests/RandomQueries/RandomQueryTests.cs) against a simulated SharePoint have to return what the same query does in memory, and
[the tests on a tenant](tests/SharePoint.ListContext.IntegrationTests/README.md) hold both to what SharePoint does.

## Who runs what

You run all that takes no tenant. [The coding standards](docs/agents/coding-standards.md#done) say what that is, and which changes have to pass the tests on a tenant too.
Those make and delete Sites, so your pull request may come without them: say that they have not run. The maintainer reads the change, runs them, and writes in the pull
request what came of it.

## Other versions of PnP.Core

The library is built and tested with the lowest version of PnP.Core that it takes, `PnPCoreVersion` in [`Directory.Build.props`](Directory.Build.props). What runs on a tenant has a
newer one, `PnPCoreVersionOnTenant`. An application may bring any version from the lowest on, so [a workflow](.github/workflows/nightly.yml) tries `dev` every night, without a tenant:

- with the newest nightly version of PnP.Core, and with the newest stable one. Obsolete members and vulnerable packages, which are PnP.Core's own then, are only warnings.
- as `dev` stands. This fails when a vulnerability becomes known in a package that the library brings along.

This builds everything with another version, and runs the unit tests:

```sh
dotnet test "-p:PnPCoreVersion=1.19.0"
```

`*` instead of the number is the newest stable version, and `*-*` the newest of all, nightly ones included.

- **`NU1605`, a package downgrade,** stops the build when that version asks for newer `Microsoft.Extensions` packages than a project names. The message names the package and
  both versions. Raise it in [the library's project file](src/SharePoint.ListContext/SharePoint.ListContext.csproj), for that version of .NET, or in the project that the
  message is about.
- GitHub runs the workflow on its schedule only as `main` has it, and stops that after 60 days without activity in the repository. The Actions page turns it on again.

## Changing the public API

What is public in the last release stays as it is, since an assembly that was built against that release may run with the next one. `dotnet pack` compares
`SharePoint.ListContext` and `SharePoint.ListContext.Scaffolding` with it, and fails if something is gone or was changed. So does the build of a pull request.

One more parameter is a break, even with a default value: code that is built again compiles, but an assembly that was built before gets a `MissingMethodException`.
Leave the method as it was, and put an overload beside it in which the new parameter has no default value, or calls become ambiguous.

If a break is meant, write it down:

```sh
dotnet pack -p:ApiCompatGenerateSuppressionFile=true
```

- This writes it into `CompatibilitySuppressions.xml`, next to the project file, and the build passes. The file gets every break there is, so look through it. Commit it with your
  change, so that whoever reviews that sees the break.
- A break takes [a new minor version](#branches-and-releases).
- Some breaks are not noticed: a default value that changes or goes away, and a value that may be `null` from now on. Say so in your pull request.
- An application may have a method of its own by the name of a new extension method, such as `CountAsync`. Have the new one take an `IListQueryableBase<T>`, or its calls become
  ambiguous.

## What the packages hold

The symbols are in the DLLs, so an exception has its line numbers in an application, and a debugger can step into the library. The build workflow opens the packages, and fails if
a DLL has none, or has a path of the machine that built it, or if a package does not name the repository. To do the same with yours, commit first, in a clone from GitHub:

```sh
dotnet build --configuration Release -p:ContinuousIntegrationBuild=true
dotnet pack --configuration Release --no-build --output artifacts
LISTCONTEXT_PACKAGES="$PWD/artifacts" dotnet test tests/SharePoint.ListContext.Analyzers.Tests --configuration Release --no-build --framework net10.0 --filter PackageTests
```

## Branches and releases

Work goes on in `dev`: branch from it, and open your pull request against it. `main` is what has been released.

To release, merge `dev` into `main`, and make a release on GitHub with a new tag on `main`, called after the version: `v0.2.0`, or `v0.2.0-beta.1` for a prerelease.
[A workflow](.github/workflows/release.yml) then builds and tests what the tag is on, waits until the maintainer approves it on its page, and puts the packages on NuGet. A tag that is on `dev` already is released when it
is merged, unless the merge squashes its commit. On NuGet, the release notes of a package are a link to the release on GitHub, which it finds by that tag.

What the release says, in this order:

- **What changed**, and first of all what a developer has to do about it.
- **What is known to be wrong**: a link to [the open issues with the label `bug`](https://github.com/jeppesc11/sharepoint-listcontext/issues?q=is%3Aissue+is%3Aopen+label%3Abug).
- **How [the tests on a tenant](tests/SharePoint.ListContext.IntegrationTests/README.md) went**: how many passed, when, on which commit, and with which version of PnP.Core. The
  workflows skip them, so nobody can see it anywhere else. If they did not run, it says so.

For that link to be right, an issue stays open until its fix is released. Write `Closes #12` in the message of the commit, and GitHub closes it once the commit is on `main`.

Until 1.0, a release is a new minor version, such as 0.2.0 after 0.1.1, if it has any of these. Its notes name each. Without them, it can be 0.1.2.
[What you can count on](docs/maintenance.md) promises that to those who use the library.

- [A break in the public API](#changing-the-public-api), also one that `dotnet pack` does not notice.
- A version of .NET that is left out. That can be one that Microsoft no longer supports, and no other. Change it in the README, in that guide and in [what it works with](docs/compatibility.md) too.

Once NuGet has the new version, and unless it is a prerelease, bring `dev` up to it:

- In [`src/Directory.Build.props`](src/Directory.Build.props), `PackageValidationBaselineVersion` becomes the version that you released. It is the one to compare with.
  `VersionPrefix`, next to it, becomes a higher one.
- In [`src/SharePoint.ListContext.Analyzers`](src/SharePoint.ListContext.Analyzers), move the rules in `AnalyzerReleases.Unshipped.md`, if there are any, to
  `AnalyzerReleases.Shipped.md`, below a line with the version, such as `## Release 0.2.0`.
- Delete each `CompatibilitySuppressions.xml`. What it names is no break any more, and the build fails as long as it is there.

## Using your own build

This packs what you have changed, and installs it in a project next to the clone:

```sh
dotnet pack --output packages -p:Version=99.0.0-mine
cd ../Contoso.Sales
dotnet new nugetconfig
dotnet nuget add source ../sharepoint-listcontext/packages --name listcontext --configfile nuget.config
dotnet add package SharePoint.ListContext --version 99.0.0-mine
dotnet new tool-manifest
dotnet tool install SharePoint.ListContext.Tool --version 99.0.0-mine
```

- Leave out the lines that make what the project has already: a `nuget.config`, a tool manifest.
- On Windows, an absolute path to the packages needs backslashes.
- Give each build a version of its own, such as `99.0.0-mine.2`: NuGet keeps a copy of each that it has installed, and would go on using the old one. `dotnet pack` fails if
  it is lower than the last release.
- If you changed [something public](#changing-the-public-api), `dotnet pack` fails, but the packages are there.
