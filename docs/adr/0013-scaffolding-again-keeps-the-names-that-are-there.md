# Scaffolding again keeps the names that are there

Two columns can make the same name: `Due_x0020_Date` and `DueDate` both make the property `DueDate`, so one of them gets a number. Which one depended on the columns alone, so that the same Lists always gave the same files. But Lists change. When somebody added `DueDate` next to `Due_x0020_Date`, the next `scaffold --force` gave the property to the new column, and the old one became `DueDate2`. The developer's code still compiled, and from then on it read and saved another column. A new List, or another Site in the command, did the same to a class and its `ListSet`.

So the names in the files that are replaced come first. A List or a column that is in them keeps its names, numbers included, and a new one gets a name that is free. The old names are a third input to generating the code, next to the Lists and the options (ADR 0006). Nothing is stored for them. The files that the tool writes, and always wrote, tell what each name stands for: the List Context maps every class to its List, and every property to its column, unless the property is called like its column, and then it is in the file of the class.

- A class that the command names gets that name, whatever the files say.
- When a List or a column is gone, a new one can get its name. A warning then says what the name stood for before.
- A class has one file in the folder, whichever List Contexts use it. So a class that another List Context uses is not free either, and what its properties stand for is read from
  every List Context that has it, the one that is replaced first.
- A Site Role that is gone from the command, while its Site is there under another one, was renamed. The List Context says which Site it was, in `OnConfiguring`. A class whose List is
  gone from the command, and whose name goes to another List, keeps its properties on their columns, since that may be the same List at another address.
- The List Context that is in the folder keeps its name, if the command gives it none, also where an empty folder would give it another. When the command has none of its Sites, or the folder
  has several, the tool asks: it could replace the wrong one, or leave the one that the application uses behind.
- What the developer's own part of a class has is not free. The tool reads that much of files that it did not write, without a compiler: where it finds a name too many, a property gets a
  number that it did not need.

For the columns of a SQL Server table, Entity Framework comes to the same: it names them in the order in which they were added.

## Considered Options

- **To go by the order in which columns were added, too**: the tool does not count on getting them from SharePoint in that order, and Lists on different Sites have none.
- **To stop instead of warning, and show the line that keeps the old name**: the developer would have to add it by hand for every such name, to code that works without it now.
- **A file next to the code that holds the names**: the code says it already, also in every project that was scaffolded before.

## Consequences

- The names depend on the folder too. An empty one gets the names that it always got. To have all names given anew, delete the generated files first.
- A number stays when there is no longer a reason for it: `DueDate2` does not become `DueDate` when that is gone.
- The form of the generated files is now something to keep. A version that changes it must go on reading the old one, or names change without a word.
