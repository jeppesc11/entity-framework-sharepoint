# One Site per Site Role in a List Context; no fan-out

The model places Lists in Site Roles rather than at site URLs, and a List Context binds each Site Role to exactly one Site. This lets one model serve thousands of identically provisioned sites (one List Context per customer site, plus the shared hub) and keeps it obvious which site every query hits. Running one query across all Sites that fill a Site Role ("open tasks on all 10,000 customer sites") is deliberately out of scope: it is a different problem of thousands of requests, throttling and partial failure, better served by search or a central aggregation list.

The library does not count on the sites being identical, since anyone may change a List on one of them later. Queries and saves go by the columns that the List has on their own site, never by those of another site in the Site Role. That takes one request every ten minutes for each List on each site in use.
