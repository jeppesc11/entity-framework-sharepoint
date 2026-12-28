# Scaffolding as a separate tool with its own sign-in

Scaffolding lives in two packages of its own: `SharePoint.ListContext.Scaffolding`, a library that reads the Lists' schemas and generates the code, and `SharePoint.ListContext.Tool`, a `dotnet tool` (command `dotnet-listcontext`) that parses the arguments, signs in and writes the files. The main package gains no dependency and no public API for it. The scaffolding library reads through PnP.Core itself, behind one seam (`ISchemaReader`) that returns plain records, so generating code is a pure function of the schemas, the options and the names in the files that it replaces (ADR 0013). It neither references the main package nor uses its internals: the packages are versioned separately, and only the generated code depends on the main package's public API.

The library's public surface is one class, `Scaffolder`, with what it takes (`RequestedSite`, `RequestedList`, `ScaffoldOptions`), what it gives (`ScaffoldedCode`, `ScaffoldedFile`) and `ScaffoldingException`: Sites, Lists, options and the files to replace in, files and warnings out, read through the caller's `IPnPContextFactory`. The seam, the schema records and the generator are internal, so they can change without breaking anyone; a test pins the public types. The tool may use the internals, since its package holds its own copy of the library: the two are always of the same build.

The tool signs in by itself with PnP.Core.Auth, as the developer's own app registration (tenant id and client id): with a certificate from the certificate store, named by its thumbprint, or in the browser. It takes no secret as an argument, since arguments end up in shell histories and process lists, and it writes no token to disk, to its output or into an error message. The browser is the default: the developer then reads only what they may read themselves, with the delegated SharePoint permission `AllSites.Read` (taken from Microsoft's documentation, not yet verified on a tenant).

In the browser, neither id has to be given. The client id is read from the environment variables PnP PowerShell reads, `ENTRAID_APP_ID` and then `ENTRAID_CLIENT_ID`, so that an app registration made for that serves the tool too, with nothing more to set up. The tenant is told by the Sites' addresses, `contoso.onmicrosoft.com` for `contoso.sharepoint.com`, and asked for if they do not all tell the same one. The tool says which tenant and app registration it uses before the browser opens, so a default is never a silent guess. With a certificate both ids are given, since it belongs to one app registration.

It signs in to Microsoft's worldwide cloud only. A Site on an address of the US government's clouds or of China's is refused before anybody is asked to sign in, and the error leads to `Scaffolder`, called from a program that signs in itself. There is no option for another cloud, since nobody here has a tenant in one to try it on.

## Considered Options

- **Running the application's startup code to get its sign-in**, as `dotnet ef` does: no arguments for signing in, but the application has to exist, build and start before its model can be generated, and the tool would have to load it into its own process with whatever versions it references.
- **Scaffolding in the main package**: one package less, but every application would carry the generator and its public API to production.
- **Reading through the main package's gateway**: no second reader of schemas, but it is internal, so sharing it means either public API made for one caller or two packages that must always be released together.
- **A client secret as an argument or an environment variable**: easier to set up than a certificate, but SharePoint's REST API refuses app-only tokens obtained with a client secret, so it would not work.
- **A shared app registration as the default**, so that developers need none of their own. PnP's, the PnP Management Shell, was that until PnP deleted it on 9 September 2024 to improve security; Microsoft Entra ID no longer finds it (checked on 2026-12-23). One of our own would ask every tenant for the same trust, and need somebody to look after it.
- **`AZURE_CLIENT_ID` too**, on which PnP PowerShell falls back: the Azure SDK reads it for the identity an application runs as, so the tool would sign in with the wrong app registration where a developer has set it for that.

## Consequences

- The type mapping exists twice: the generator chooses a property type per column type, and `ValidateModelAsync` checks it. Tests validate every generated type against the main package, so the two cannot drift apart unnoticed.
- The developer needs an app registration that may read the Sites, also where the application has one of its own.
- The tests compile generated code with Roslyn and run it through a real `ListContext`; the packages themselves need no Roslyn.
