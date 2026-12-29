using System.Text;
using System.Xml;
using System.Xml.Linq;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>A field that a view reads.</summary>
/// <param name="Name">Its internal name.</param>
/// <param name="ById">
/// Whether only the id is wanted of a lookup or Person column. SharePoint then does not look up what it shows, so it does not count towards
/// the lookup column threshold (<see cref="LookupColumnThreshold"/>), and is faster: 1.2 s against 1.7 s for 12 lookups of 3,000 items,
/// measured on a tenant.
/// </param>
internal readonly record struct ViewField(string Name, bool ById = false);

/// <summary>The CAML of one request's view, whatever kind of step sends it.</summary>
internal static class CamlView
{
    /// <remarks>
    /// The query goes first. After the fields SharePoint does not heed <c>AllowIncrementalResults</c>, and refuses to order a whole List past the
    /// list view threshold, also by an indexed column (verified on a tenant).
    /// </remarks>
    /// <param name="scope">The folders it reads: one of <see cref="CamlScope"/>.</param>
    /// <param name="fields">The fields it reads.</param>
    /// <param name="filter">The filter its items meet; <c>null</c> for none.</param>
    /// <param name="keys">The condition on a chunk of keys that its items meet too; <c>null</c> for none.</param>
    /// <param name="areKeysOfSeveral">Whether that condition is on a column that holds several values.</param>
    /// <param name="joins">The Server Joins it makes.</param>
    /// <param name="orderings">What it orders its items by, most significant first.</param>
    /// <param name="take">The most items wanted in all; <c>null</c> for every one.</param>
    public static string Of(
        XAttribute scope,
        IReadOnlyCollection<ViewField> fields,
        Filter? filter = null,
        XElement? keys = null,
        bool areKeysOfSeveral = false,
        IReadOnlyList<ServerJoin>? joins = null,
        IReadOnlyList<Ordering>? orderings = null,
        int? take = null) =>
        TextOf(new XElement("View",
            scope,
            Query(CamlWhere.NotTooDeep(CamlWhere.Both(filter is null ? null : CamlWhere.Condition(filter, areKeysOfSeveral), keys)), orderings ?? []),
            ViewFields(fields, filter),
            CamlJoins.Render(joins ?? []),
            CamlPaging.RowLimit(take)));

    /// <summary>
    /// The view that finds what another does among some items, by their ids: a page of them at a time, in any order. The ids go first, since past the list view threshold SharePoint goes by
    /// the first condition that has an index.
    /// </summary>
    /// <param name="view">The other view.</param>
    /// <param name="ids">The ids, at most <see cref="CamlWhere.MaxInValues"/>.</param>
    public static string Among(string view, IEnumerable<object> ids)
    {
        var among = XElement.Parse(view);
        var query = among.Element("Query");
        query?.Remove();
        among.AddFirst(Query(CamlWhere.Both(CamlWhere.In(FilterColumn.Id, ids), query?.Element("Where")?.Elements().Single()), orderings: []));
        among.Element("RowLimit")!.ReplaceWith(CamlPaging.RowLimit());
        return TextOf(among);
    }

    /// <summary>
    /// A view as it is sent. XML reads a <c>\r</c> as <c>\n</c> unless it is written as <c>&amp;#xD;</c>, and SharePoint then finds an item with a line break of Windows
    /// only for that (verified on a tenant).
    /// </summary>
    public static string TextOf(XElement view)
    {
        var text = new StringBuilder();
        using (var writer = XmlWriter.Create(text, new XmlWriterSettings { OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.Entitize }))
        {
            view.WriteTo(writer);
        }

        return text.ToString();
    }

    /// <summary>A reference to a field of the List, or to a projected one.</summary>
    /// <param name="name">Its internal name.</param>
    /// <param name="byId">Whether it is a lookup or Person column that is meant by its id, and not by what it shows.</param>
    public static XElement FieldRef(string name, bool byId = false) =>
        new("FieldRef", new XAttribute("Name", name), byId ? new XAttribute("LookupId", "TRUE") : null);

    /// <summary>
    /// The fields a view reads, each once. One is read for what it shows, which comes with its id, if anything wants that, unless the filter
    /// needs it read by its id.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Microsoft documents <c>LookupId</c> for conditions, not for ViewFields. There it is verified on a tenant only. If SharePoint ignored
    /// it, the ids would come back all the same, but more of them than <see cref="LookupColumnThreshold.Limit"/> would be refused.
    /// </para>
    /// <para>
    /// Those read by their id go last. After a lookup read that way, SharePoint gives a dependent lookup of the same item without its id, as
    /// <c>text;#text</c>, but not before it (verified on a tenant).
    /// </para>
    /// </remarks>
    private static XElement ViewFields(IReadOnlyCollection<ViewField> fields, Filter? filter)
    {
        var neededById = filter is null ? [] : CamlWhere.ReadById(filter).ToList();
        var shown = fields.Where(field => !field.ById).Select(field => field.Name).Except(neededById, StringComparer.Ordinal).ToList();
        var byId = fields.Where(field => field.ById).Select(field => field.Name).Union(neededById, StringComparer.Ordinal).Except(shown, StringComparer.Ordinal);
        return new XElement("ViewFields", shown.Select(name => FieldRef(name)), byId.Select(name => FieldRef(name, byId: true)));
    }

    /// <summary>The condition and the ordering share one <c>Query</c>, which a view of every item in any order has none of.</summary>
    private static XElement? Query(XElement? condition, IReadOnlyList<Ordering> orderings) =>
        condition is null && orderings.Count == 0
            ? null
            : new XElement("Query",
                condition is null ? null : new XElement("Where", condition),
                orderings.Count == 0 ? null : new XElement("OrderBy", orderings.Select(OrderByField)));

    private static XElement OrderByField(Ordering ordering)
    {
        var field = FieldRef(ordering.ColumnName);
        if (ordering.Descending)
        {
            field.Add(new XAttribute("Ascending", "FALSE"));
        }

        return field;
    }
}
