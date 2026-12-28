# Queries are a real IQueryable LINQ provider

Each List is exposed as an `IQueryable<T>` with its own LINQ provider, so querying feels like Entity Framework: the project's main goal. The cost is that operators SharePoint cannot execute (`GroupBy`, `Join`, `Skip`, …) still compile and fail only at runtime, with a translation exception, the same trade-off EF Core makes. A query is never silently evaluated in memory by fetching whole Lists; an In-Memory Join happens only where the Query Plan says so.

A query has a type of its own, `IListQueryable<T>`, which is an `IQueryable<T>`, and the library's operators (`Where`, `OrderBy`, `Take`, `Select`, `Include`, `ToListAsync` and the like) are extensions of that type, not of `IQueryable<T>`. PnP.Core has operators of the same names on `IQueryable<T>`, so with both imported no call would compile, and with only this library's a PnP.Core collection got the wrong one and failed when it ran. Two things follow. After an operator SharePoint cannot execute, a query is a plain `IQueryable<T>`, which cannot be run without `AsListQueryable()`, so most such queries no longer compile. And a variable or parameter declared as `IQueryable<T>` has to be declared as `IListQueryable<T>`, or converted with `AsListQueryable()`.

In one thing a filter trusts the model less than Entity Framework does. A property that cannot be `null`, such as `bool Done`, tells Entity Framework that the column is never empty, and the database sees to that. SharePoint does not, not even for a required column. So a filter goes by the column: `!o.Done` also asks for the items where it is empty, as `!=` does of a nullable property. To read one then throws, and says to make the property nullable. Left out, they would be missed only by somebody who knows that they are there.

## Considered Options

- **Extensions of `IQueryable<T>`**, as Entity Framework Core has: queries can be held as `IQueryable<T>`, but clash with PnP.Core's in the applications that use both, which this library, built on PnP.Core, must expect.
- **Own fluent API with lambda arguments** (CAMLEX-style): only supported operations exist, so errors surface at compile time, but it is not "like EF" and users must learn a new query vocabulary.
