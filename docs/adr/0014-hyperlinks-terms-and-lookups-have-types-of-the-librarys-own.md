# Hyperlinks, terms and lookups have types of the library's own

Text, numbers, dates, choices and people were plain types in an Entity from the start. A hyperlink, a term and a lookup that is no navigation were PnP.Core's, such as `IFieldUrlValue?`, as PnP.Core reads them. That had a price:

- Such a value refers to its column, and through that to the List and the whole of PnP.Core's context. So an Entity with one could not be written as JSON, nor read from it, and one in a cache kept that context in memory.
- An empty column was not `null` but a value that holds nothing, and to read the `LookupValue` of an empty lookup threw.
- Classes that are to know nothing of SharePoint needed PnP.Core, and would break if it changed these types.

So there are three small records: `HyperlinkValue`, `TermValue` and `LookupItemValue`. An empty column is `null`, and a column with several values is a list, without any if it is empty. The scaffold tool writes these. Their members are called what PnP.Core's are, so most code that reads them still compiles. PnP.Core's types work as before in the classes that have them, so nothing changes for anybody until they scaffold again, or change their own classes.

It was decided while the library was at 0.1.1, with few users, since other types change the classes of everybody who scaffolds again.

## Considered Options

- **PnP.Core's types, with a converter for the application to add to its JSON options**: less work, but it solves the first of the three only, and only for those who know of it.
- **PnP.Core's types, with what the guides say of them**: nothing would change for anybody, and every web API would need a `Select` or classes of its own.

## Consequences

- The compiler does not find all that changes when somebody scaffolds again: `product.Link!.Url` still compiles, and throws where the column is empty. The guide to scaffolding says so, and what to change. In a `Select` it gives `null`, as what is read through a navigation does.
- The records cannot be changed, and are equal if their parts are. To save another hyperlink, make a new one.
- What is saved is as before: a hyperlink, and one term. Several terms, and a lookup that is a value, are still refused.
- A hyperlink without an address, or a term without an id, is refused in a save. JSON that says too little makes one, and to take it for an empty one would empty the column without a word.
- A person is still an id where a class is scaffolded. A `LookupItemValue?`, written by hand, has the name too, since SharePoint keeps a person as a lookup to the Site's users. Only for the e-mail, one has to write an `IFieldUserValue?`. A type for that can follow, as one more entry in `OwnValueType`.
