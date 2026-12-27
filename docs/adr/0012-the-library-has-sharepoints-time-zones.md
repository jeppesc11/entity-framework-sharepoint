# The library has SharePoint's time zones

A date-only column holds an instant, and which day that is depends on the rules of the Site's time zone. The library took them from .NET, and refused the 14 of SharePoint's 114 time zones in which the two were known to differ. Held against SharePoint day by day (on a tenant), more came to light, and in none of it was there an error, only another day:

- On Windows, .NET's rules differ in 42 more of them, mostly for some years gone by, such as 2014 in Moscow, but in Beirut also for a week of 2026.
- Elsewhere, .NET has those of the tz database, which knows the history of every place. SharePoint has mostly one rule for all years, as Windows does: in Denmark, summer time from the last Sunday in March, in 1960 too. So on Linux, a day in the summer of 1960 on a Danish Site was read as the day before.

So the library has the rules itself, in `TimeZones.txt`: a line for each of SharePoint's time zones, made from what SharePoint answered for instants from 1930 to 2050. They are the same on every operating system, and no time zone is refused any more.

## Considered Options

- **To refuse the years that differ**: on Linux, that is every summer before 1976 on a Danish Site. With one birthday among them, the whole List could not be read.
- **To bring along Windows' rules**, which .NET can write out: right for most of Europe and North America, but not where Windows and SharePoint differ.
- **To have SharePoint convert each value**: more requests for every page of items.

## Consequences

- When SharePoint changes the rules of a time zone, its line in `TimeZones.txt` needs one more year. `TimeZoneTests`, which runs on a tenant and only reads, says which it is, and from when on.
- A time zone that SharePoint gets after a version of the library is refused, with the advice to map the column to a `DateTime`.
