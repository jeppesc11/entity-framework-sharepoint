namespace SharePoint.Lists.Benchmarks;

/// <summary>The CAML of the queries by hand.</summary>
internal static class Caml
{
    public static string Fields(params string[] names) =>
        "<ViewFields>" + string.Concat(names.Select(n => $"<FieldRef Name=\"{n}\" />")) + "</ViewFields>";

    public static string Joins(params (string Alias, string? From, string Lookup)[] joins) =>
        "<Joins>" + string.Concat(joins.Select(j =>
            $"<Join Type=\"LEFT\" ListAlias=\"{j.Alias}\"><Eq><FieldRef {(j.From is null ? "" : $"List=\"{j.From}\" ")}Name=\"{j.Lookup}\" RefType=\"Id\" />" +
            $"<FieldRef List=\"{j.Alias}\" Name=\"ID\" /></Eq></Join>")) + "</Joins>";

    public static string Projected(params (string Name, string List, string Show)[] fields) =>
        "<ProjectedFields>" + string.Concat(fields.Select(f => $"<Field Name=\"{f.Name}\" Type=\"Lookup\" List=\"{f.List}\" ShowField=\"{f.Show}\" />")) +
        "</ProjectedFields>";

    public static string IdIn(IEnumerable<int> ids) =>
        "<In><FieldRef Name=\"ID\" /><Values>" + string.Concat(ids.Select(id => $"<Value Type=\"Counter\">{id}</Value>")) + "</Values></In>";

    /// <summary>
    /// A view: <paramref name="rowLimit"/> asks for at most that many items in one response; <paramref name="paged"/>
    /// asks for pages of that size, which the caller follows to the end.
    /// </summary>
    public static string View(string body, string? where = null, int? rowLimit = null, int? paged = null) =>
        "<View>" +
        (where is null ? "" : $"<Query><Where>{where}</Where></Query>") + // Only here SharePoint heeds AllowIncrementalResults.
        body +
        (paged is { } size ? $"<RowLimit Paged=\"TRUE\">{size}</RowLimit>" : rowLimit is { } n ? $"<RowLimit>{n}</RowLimit>" : "") +
        "</View>";
}
