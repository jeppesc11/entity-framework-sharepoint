using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>What SharePoint looks up for a view, found on a tenant by asking for views that need as much as it takes, and a little more.</summary>
internal static class SharePointLookups
{
    /// <summary>The most columns it looks up for one query. It refuses one that needs more.</summary>
    public const int Limit = 12;

    /// <summary>
    /// How many columns it looks up: each lookup, person and managed metadata column that the view reads, orders by or compares with null,
    /// and each join. Not one read by its id, even to compare it with null, nor one compared by its id. A column that holds several values
    /// is looked up to be read, however it is named, and not to be compared with null.
    /// </summary>
    /// <param name="view">The view.</param>
    /// <param name="columns">The columns of its List.</param>
    /// <param name="placeOf">
    /// Where the column that a join from a joined List follows lies in the database, by the alias of that List and its name. SharePoint looks
    /// it up once more if the join shows two fields or more, but once for all that lie in one place. Each of another name in one of its own, if
    /// <c>null</c>.
    /// </param>
    public static int LookedUpFor(XElement view, IReadOnlyList<ColumnSchema> columns, Func<string, string, object>? placeOf = null)
    {
        var fields = view.Elements("ViewFields").Elements("FieldRef").ToList();
        var byId = fields.Where(field => field.Attribute("LookupId") is not null).Select(NameOf).ToHashSet();
        var query = view.Elements("Query").ToList();
        var read = fields.Select(NameOf).Where(name => HoldsSeveral(name) || !byId.Contains(name));
        var ordered = query.Elements("OrderBy").Elements("FieldRef").Select(NameOf);
        var comparedWithNull = query.Descendants("FieldRef")
            .Where(field => field.Parent!.Name.LocalName is "IsNull" or "IsNotNull").Select(NameOf)
            .Where(name => !HoldsSeveral(name) && !byId.Contains(name));

        // A join looks up the column it follows, which then is not looked up once more to be read.
        var joins = view.Elements("Joins").Elements("Join")
            .Select(join => (Alias: join.Attribute("ListAlias")!.Value, Follows: join.Elements("Eq").Elements("FieldRef").First()))
            .Select(join => (join.Alias, From: join.Follows.Attribute("List")?.Value, Column: NameOf(join.Follows)))
            .ToList();
        var followed = joins.Where(join => join.From is null).Select(join => join.Column);
        var shownBy = view.Elements("ProjectedFields").Elements("Field").ToLookup(field => field.Attribute("List")!.Value);
        var again = joins.Where(join => join.From is not null && shownBy[join.Alias].Count() > 1)
            .Select(join => placeOf is null ? join.Column : placeOf(join.From!, join.Column)).Distinct().Count();
        return joins.Count + again + read.Concat(ordered).Concat(comparedWithNull).Where(IsLookedUp).Except(followed).Count();

        bool IsLookedUp(string name) => ColumnNamed(name) is { } column && (column.Type is FieldType.Lookup or FieldType.User || column.IsTaxonomy);
        bool HoldsSeveral(string name) => ColumnNamed(name)?.AllowsMultipleValues == true;
        ColumnSchema? ColumnNamed(string name) => columns.FirstOrDefault(column => column.InternalName == name);
    }

    private static string NameOf(XElement field) => field.Attribute("Name")!.Value;
}
