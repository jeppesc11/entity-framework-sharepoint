# A scaffolded List Context binds the Sites it was scaffolded from

`dotnet listcontext scaffold` writes an `OnConfiguring` into the List Context, which binds each Site Role to the Site its Lists were read from. Registering the List Context with `AddListContext<T>()` is then all it takes to use it. Entity Framework's scaffolding does the same with the connection string, "so that the generated code does not crash when first used". `ListContext.OnConfiguring` was added for this, and a List Context written by hand can override it too.

What the application binds always wins, whether in configuration, in code or when it creates the List Context. Entity Framework instead runs `OnConfiguring` on top of the application's options, and leaves it to the code in there to ask `IsConfigured` and hold back. Here, which Site is used is often decided for each List Context, one customer's or another's, and generated code that put another Site back would have the application read and write the wrong customer's Lists without a word.

`--no-onconfiguring`, called what Entity Framework calls it, leaves the method out. The generated code then names no Site, the application has to bind every Site Role, and the tool prints the configuration section that does.

The model itself is as before (ADR 0004): it places Lists in Site Roles, and names no Site.

## Considered Options

- **Printing the configuration section for the developer to add**, which is what the tool did first, so that the code held no Site's URL and ran against development, test and production alike. It still can. But a List Context did not work until the developer had put two things in by hand, and was told to also where they bind their Sites in code.
- **Writing the section into the application's `appsettings.json`**: the tool would have to know which of its configuration files the application reads, and to change a file it did not make, comments and all.

## Consequences

- An application that forgets to bind a Site Role that varies uses the Site that was scaffolded, where it failed before. The guide to Sites (`docs/sites.md`) says so where it shows how to bind one, and `--no-onconfiguring` brings the error back.
- The Sites' URLs are in the source code. They are no secrets, as the password in a connection string is, so the generated code has no `#warning`.
- What a scaffolded List Context needs of the library now includes `OnConfiguring`, so the packages have to be of versions that both have it.
