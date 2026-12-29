# An item that a query returns is of one version

One request does not always bring an item. SharePoint's joins bring only lines of text, numbers, amounts and dates, and it looks up at most 12 columns for one query, so the library fetches the rest by the ids of the items. In version 0.2.0 it put the parts together whatever had happened in between. If somebody saved the item in that moment, the query returned what it never was, such as the old title with the new notes. An update of it was refused, but nothing told whoever only read it.

Now each part is read with the Item Version. If two differ, the item is read again:

- **One of the query itself** is asked for by its id and the filter of the query, up to five times. If it does not meet that any more, or is deleted, it is left out, as if the query had run a moment later.
- **One that a join found** is read again whole, in one request. Its version stays the one that the join brought, since the filter has seen no other. So an update of it is refused as a version conflict.
- **If the query went on from the item** to another, and it leads elsewhere by now, the query starts over, up to five times. One that has given its caller items already cannot, and throws.

## Considered Options

- **To throw**, as before for an item that was deleted in between: a large List that people work in, or that a job writes to, would hardly ever be read to the end.
- **To start the whole query over each time**: the same, for a long query.
- **To say so in the guide only**: Entity Framework makes an Entity of one row, and nobody who knows it would look for that.

## Consequences

- It costs one more column in those requests, and no further request unless an item was changed.
- Two items may still be from different moments, as SharePoint has no snapshot. So the filter may have found an order by its customer's old city, and the customer comes with the new one.
- The version that a join projects has to be the one that a request for the item gives. `ItemOfOneVersionTests` tries that on a tenant.
