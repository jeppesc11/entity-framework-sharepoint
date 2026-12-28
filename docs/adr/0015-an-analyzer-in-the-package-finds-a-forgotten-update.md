# An analyzer in the package finds a forgotten Update

Changes are not tracked. So an item that was read and changed, and that no `Update` takes, is not saved, and nothing says so: `SaveChangesAsync` counts only what was registered, and the line in the log comes only if that is nothing. Entity Framework keeps a copy of what it read, compares, and saves what differs. This library remembers the Item Version of what it read, but not the values.

So the package has an analyzer. While the application is compiled, it follows the items that a function reads, and warns with `SPLC001` of one that is changed, and is still not registered when the same List Context saves. Those who forget `Update` mostly do not know that changes are not tracked, so whatever has to be switched on or installed would not reach them. Nor does the code have to run.

- **It is silent when in doubt**, since a wrong warning stops a build that takes warnings for errors. Whatever gets the item may register it: a method of the application's, a field, a list that it is put in, a lambda. Then nothing is said of that item in the whole function, before or after. Only methods of .NET's that are known to give back what they get, or to show it, do no harm.
- **What was set may be saved through another object**, as when it goes onto the item that is read again after a conflict, or into a copy. So nothing is said of a change whose value was put on another object of the Entity, or on one of another Entity that something is registered of. The same goes for a value that something else gets, as a method or a field of the application's: it may save it. It is found if the value is only logged or compared, goes onto an object that is only shown, or was read before the change.
- **It says where, and never a value**: the Entity and the properties that were set. A log of a build is read by many.
- **It is a warning, and no error.** An item may be changed only to be shown, and then something else is saved.
- **It leaves out what no `Update` would save**: a related item, a property that is not public or that the Entity does not have, what SharePoint fills in itself, and what the model marks with `Ignore`, `HasReadOnlyColumn` or `HasVersion`. It knows the marked ones by their names in the code of the project that is compiled. Of a model in another project the compiler has no code, so what is marked there is reported.
- **It follows items by the call that read them**, not one by one. If one order of a list is registered, nothing is said of the others.

It is built against Roslyn 4.8, which came with the first SDK for .NET 8, since a compiler does not load an analyzer that is built against a newer one. The tests run it with that compiler and with a new one.

## Considered Options

- **A check in `SaveChangesAsync`**, which the application switches on, and which keeps a copy as Entity Framework does. It would find an item wherever it was changed, also by a mapper or in another method. But it takes a copy of every value, and keeps every item until the List Context is disposed. It finds nothing in code that does not run, and nobody switches it on who does not know what it is for. It can still come if changes turn out to be lost between methods.
- **To save such a change by itself**: then `Update(order, o => o.Stage)` would no longer say what is written, and `Update` would mean something else than it says.
- **An analyzer in a package of its own**: it would have to be found and installed first.
- **To say nothing of an Entity from another project**, since its model may mark the property that is set. But most larger applications have their model in a project of its own, and would get no warning at all. A marked property is seldom set in a method that saves something else, and there the warning can be turned off.
- **To warn also when in doubt**: a warning that is mostly wrong is switched off, and then finds nothing.

## Consequences

- The analyzer misses an item that is changed in one method and saved in another, or changed by a mapper. The guide to saving says so.
- An application that takes warnings for errors may stop building when it gets this version, at a change that was lost all along.
- The analyzer has to follow C#: a new kind of expression that it does not know takes the item, so it is silent until it learns it.
- A number of a rule is never used again. `AnalyzerReleases.Shipped.md` and `AnalyzerReleases.Unshipped.md` say which release brought each, and the compiler holds the code to them.
