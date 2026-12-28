# A query past the list view threshold is answered in parts

SharePoint looks through at most 5,000 items for one request, its list view threshold. It refuses a query that takes more, unless the request allows incremental results. Then it answers in parts: each request gives what it finds among the next 5,000 items, which may be nothing. The library allows that for every query, and asks until the last part. So a filter works on a List of any size, as it does in a database without an index: it gives the right items, and takes longer the more there is to look through. The filters of an application do not break on the day that a List passes 5,000 items, which may be years after it was written.

SharePoint heeds the flag only in a view that has its query first, before the fields. Nothing says so when it does not: the query is refused as if the flag were not there. In version 0.1.0 the query came after the fields, and the flag seemed to make no difference.

## Considered Options

- **To opt in**, as in version 0.1.0: a developer would learn of it from an exception, in production. Entity Framework asks for nothing either before it runs a query without an index.
- **To order in memory what SharePoint refuses to order**: it looks through more than 5,000 items only in the order of their id or of one indexed column. For any other, all that the query finds would have to be read before its first item could be returned, whatever it takes. A query is never quietly evaluated in memory (ADR 0002).

## Consequences

- A query that no index helps is slow on a very large List, where it was refused before: a million items take 200 requests. The log has how many a query took. `WithoutIncrementalResults()` has SharePoint refuse such a query, and `AllowIncrementalResultsByDefault(false)` every one of a List Context.
- It costs nothing elsewhere: a query that ran without the flag took the same requests with it, and gave the same items in the same order.
- Many wrong answers from SharePoint come without an error, so this was tried before it was chosen, on Lists of 5,300 to 10,000 items on a tenant: 240 random queries, held against the same ones in memory, and filters on most types of columns, those with several values and related ones among them. No answer was wrong, and SharePoint refused nothing but orders.
- `ListViewThresholdException` is left for the orders that SharePoint refuses, and for a query that does not allow incremental results, with a filter or without. Only of the orders is a developer told while the List is still small.
- A page without items is not the last one. Only a page without a place to go on from is.
