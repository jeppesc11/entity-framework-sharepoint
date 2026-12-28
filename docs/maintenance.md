# What you can count on

An application that uses this library goes through it for all that it reads and saves in its Lists. This is who is behind it, and what is promised until version 1.0.

## Who maintains it

- **There is one maintainer**, who is also the only one who can release a new version. Later, that can be somebody else too, who has had a real change merged.
- **The code was written by the maintainer together with Claude Code**, an AI tool, as the commits say.
- **Nobody else has reviewed it.** If you know PnP.Core, please review how it saves, and how it translates LINQ to CAML, and say in public what you find:
  [open an issue](https://github.com/jeppesc11/entity-framework-sharepoint/issues).
- **There is no promise of how soon an issue is answered**, or that it is.
- **If the maintainer stops, the README will say so**, and the repository will be archived. You keep what you have: NuGet does not delete packages, and
  the [MIT license](../LICENSE) lets anybody go on with the code. You can also [leave](alternatives.md#if-you-want-to-leave-again).

## Versions of .NET

The library is built for .NET 8 and .NET 10, and tested on both. It keeps a version for as long as Microsoft supports it:

- .NET 10 until November 2028.
- .NET 8 until any new minor version, such as 0.2, since Microsoft's support for it ended on 10 November 2026.

On a newer .NET, your application gets the build for the newest of these, as with any package. The tests run on a newer one too, and one thing is known to differ: a `decimal` property reads
1234.56 as 1234.5599999999999454303178936, since .NET no longer rounds a `double` that becomes a `decimal`.

## What may break before 1.0

What is public in the library changes, or goes away, only in a new minor version: in 0.2 after 0.1.1, and never in 0.1.2. The notes of that version name it.

This is new: 0.1.1 did change a public method, `AllowIncrementalResultsByDefault`, so an application that calls it has to be built again after 0.1.0.
[Contributing](../CONTRIBUTING.md#changing-the-public-api) tells how the build finds a break.
