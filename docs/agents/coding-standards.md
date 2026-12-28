# Coding Standards

For all C# in this repo. The compiler, `.editorconfig` and `CodingStandardTests` hold the code to what a tool can check, and say what to do when it falls short. This is the rest.

## Say why

Names say what the code does. A comment gives a reason the code cannot show: a choice, or a fact about SharePoint or PnP.Core with its source, as in `(verified on a tenant)`. The `<summary>` of a type says what it is for; a member has one when its signature leaves a question open, such as when it returns `null`.

Two kinds of reason need more than a comment:

- A **rule** the code must keep, such as an order or a guarantee to callers, has a test that goes red when the rule is broken.
- A choice between alternatives is an ADR, in `docs/adr/`. A comment names it by its number, but not on something public: the developer who reads that has only the package. It gives the reason itself.

## Make impossible states impossible

- States that exclude each other are a **closed type**: an abstract record with a private constructor and nested sealed records, each holding what it always has. See `WriteRequest` and `QueryRequests`. A property that is `null`, or a flag that is set, only for some kinds is the sign that one is missing.
- A value whose mix-up does harm has a type of its own, as `ItemVersion`, which is a number sent next to item ids. Other values keep their plain types, and the public API keeps Entity Framework's shape.
- Signatures take and return read-only types: `IReadOnlyList<T>`, `init` properties, positional records.
- `object` is an Entity instance or a column's value, whose types are the application's. Everything else has a type.
- `!` stands where the same line, or the name of what it follows, shows that the value is there. Elsewhere a pattern finds out: `is { } found`.

## Reasons inside, exceptions at the edge

What cannot be done exactly as asked is refused before anything is sent. Exceptions are the library's contract with the application (ADR 0002, ADR 0005), so a message names the Entity, the property, the List and the Site, and says what to do instead.
Applications log them, so a message quotes no value: not what an item holds or is to hold, a key included, nor what a filter compares with, nor SharePoint's own words, which may quote it. An id
of an item, a person or a content type may stand there, and so may the choices of a column. An inner exception of .NET's may quote the value too, and so does an
expression that .NET prints, where a record stands in it: `ExpressionText` shows that by its type. `MessagesWithoutValuesTests` hold it.

Inside, a check returns its reason, or `null` for none, and the edge throws it: see `WrittenValues`.

Catch an exception where you can say something better of it than it says itself, and only the types that is true of. All of `Exception` is for where any failure means the same, such as that a write never left (`PnPCoreWriteBatch`).

## One thing at a time

- **Guard clauses** come first, each leaving at once. The work follows, at one level.
- A method answers one question, which its name asks. A class has one reason to change; state that several methods pass around is a class of its own, as `QueryRun` and `QueryItems` are.
- A rule has **one home**. Two places that must change together are one rule, as in `PropertyTypes`, `Instants` and `CamlView`. Two that only look alike stay two.

## A pattern where something varies

A pattern earns its indirection once there are two of what varies.

- **Strategy**: one entry or subclass per kind, so that a new kind changes no caller. A table where a function is enough (`ColumnWriters`, by column type), an abstract class where there is state (`NavigationFiller`, by what a step fills).
- **Chain of Responsibility**: each in turn answers, or passes on. Methods that return `null` for "not mine", joined by `??` (`PredicateTranslator.Method`), or HTTP handlers, whose order is a rule (`SharePointHandlers`).
- **Decorator**: the same interface around someone else's object, adding one thing. `BrowserAuthentication` around PnP.Core's sign-in, and each `DelegatingHandler`.
- **Factory method**: where creating takes a decision (`IListContextFactory.Create`, `QueryRun.FillerAsync`).

An interface of our own is a seam with two implementations, a test's fake being one: `ISharePointGateway`, `ISchemaReader`.

## Done

A change is done when all of these hold:

1. `dotnet build --warnaserror`, `dotnet test` and `dotnet pack` are green for the whole solution, and `dotnet test` once more with each of `LISTCONTEXT_TEST_CULTURE=sv-SE`, `ar-SA` and `th-TH`, as the build does it: xUnit too compares texts by the culture. Packing compares the public API with that of the last release:
   [CONTRIBUTING.md](../../CONTRIBUTING.md#changing-the-public-api) says what to do about a break.
2. If it changes how queries are planned or run, `dotnet test tests/SharePoint.ListContext.Tests --filter RandomQueryTests` is green too with `LISTCONTEXT_RANDOM_QUERIES=20000`, which takes a couple of minutes. The queries only meet what their model, `RandomQueries/AgencyModel.cs`, holds. So a new kind of column or Relationship goes in there too, and if the change is about a limit, enough of them that some queries pass it. A failure names the query, and is the same every time: turn it into a test of its own.
3. If it changes a request, or how an answer is read, the tenant suite is green too. `dotnet test` skips it; `tests/SharePoint.ListContext.IntegrationTests/README.md` says how to run it. It writes to a real tenant, so ask first, and run one at a time: a run deletes the Sites of any other. Say so if it has not run.
   Raising the version of PnP.Core, `PnPCoreVersion` or `PnPCoreVersionOnTenant` in `Directory.Build.props`, is such a change: the unit tests stand in for SharePoint, so they do
   not see what PnP.Core and SharePoint make of each other.
4. What the guides say has been tried. `GuideTests` runs every sample on a tenant, so a new one says there what it should find, also where there is nothing to find. What they say of SharePoint in words has a test too, such as those in `StatementTests`. What cannot be tried is not in the guides, or they say so.
5. The files it touches hold no dead code, and no rule with two homes.
6. Every check is as strict as before. Loosening one changes this document in the same commit, with the reason.
