using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Keeps every request within SharePoint's lookup column threshold: SharePoint refuses a query for which it has to look up more than
/// <see cref="Limit"/> columns.
/// </summary>
/// <remarks>
/// <para>
/// SharePoint looks up a lookup, person or managed metadata column to read what it shows, to order by that, or to tell whether it is empty,
/// once for all of these. It looks up each Server Join too, which covers the column the join follows. It looks up nothing for a column read
/// by its id, nor to compare one by its id. One that holds several values it looks up to read them, whether by id or not, but not to tell
/// whether there are any. (Each verified on a tenant.)
/// </para>
/// <para>
/// For a join that goes on from a joined List it looks up the column followed once more, if the join projects more than one field, as each
/// of the library's does. It takes several such columns for one if they lie in the same place of its database, and a dependent lookup for
/// one with the lookup it belongs to (verified on a tenant too). The schema tells neither, so what is counted here is the most it can be: a
/// step may be split that need not be, but it is refused only for what is certain.
/// </para>
/// </remarks>
internal static class LookupColumnThreshold
{
    /// <summary>The most columns SharePoint looks up for one query.</summary>
    public const int Limit = 12;

    /// <summary>Why a step fetches some columns by the ids of its items, as the log says it.</summary>
    public static readonly string OnlySoMany = $"SharePoint looks up at most {Limit} columns for one query";

    /// <summary>
    /// The step, reading otherwise what it only reads if SharePoint would look up more for it than the threshold: user ids by id, and the
    /// last of the other columns, as few as needed, by the ids of its items.
    /// </summary>
    /// <remarks>
    /// The type of a property tells what its column may be. What it is only the List's schema tells: an <c>int</c> holds a number or a user
    /// id. That is loaded only for a step that would pass the threshold if SharePoint looked up every column it may. It takes the schema to
    /// read user ids by id too: of some system columns, such as <c>SMTotalFileStreamSize</c>, SharePoint then gives nothing (verified on a
    /// tenant).
    /// </remarks>
    /// <exception cref="NotSupportedException">What the step joins through, orders by and compares with null alone passes the threshold.</exception>
    public static async Task<TStep> KeepWithinAsync<TStep>(TStep step, ListContext context, CancellationToken cancellationToken)
        where TStep : QueryPlanStep
    {
        var names = step.Entity.Lookups.Select(l => l.LookupColumn)
            .Concat(step.Entity.Columns.Where(c => MayBeLookedUp(c.Property.PropertyType)).Select(c => c.ColumnName))
            .ToHashSet(StringComparer.Ordinal);
        if (LookedUp.For(step, step.Caml, names.Select(name => new ColumnSchema(name, FieldType.Lookup))).AtMost <= Limit)
        {
            return step;
        }

        var (_, _, schema) = await context.Metadata.GetAsync(step.Entity, cancellationToken).ConfigureAwait(false);
        var columns = schema.Columns.Where(column => column.IsLookedUp && names.Contains(column.InternalName)).ToList();
        var all = LookedUp.For(step, step.Caml, columns);
        if (all.AtMost <= Limit)
        {
            return step;
        }

        var userIds = columns.Where(column => IsUserId(column, step.Entity)).Select(column => column.InternalName);
        var split = new LookupSplit(all.AtMost, UserIds: all.Names.Intersect(userIds).ToList(), Apart: []);
        var left = LookedUp.For(step, split.AppliedTo(step.Caml), columns);
        if (left.Needed.Count > Limit)
        {
            throw new NotSupportedException(
                $"A query on List {step.List} on Site {step.Site} (Entity '{step.Entity.Name}') has SharePoint look up {left.Names.Count} columns " +
                $"({string.Join(", ", left.Names)}), but it refuses a query that needs more than {Limit}. The library fetches those a query only " +
                $"reads separately, but this query joins through, orders by or compares with null {left.Needed.Count} of them. " +
                "Include, order by or compare fewer of them in one query.");
        }

        // These may be all it only reads, and the rest still too much for SharePoint. Only SharePoint can tell.
        split = split with { Apart = [.. left.OnlyRead.TakeLast(left.AtMost - Limit)] };
        return split.UserIds.Count + split.Apart.Count > 0 ? QueryPlanStep.WithLookupSplit(step, split) : step;
    }

    private static bool MayBeLookedUp(Type type) => PropertyTypes.IsId(type) || PropertyTypes.IsIdList(type) || PropertyTypes.IsFieldValue(type);

    /// <summary>Whether a column holds one person, of whom the Entity holds no more than the user id.</summary>
    private static bool IsUserId(ColumnSchema column, EntityModel entity) =>
        column is { Type: FieldType.User, AllowsMultipleValues: false } &&
        entity.Columns.Where(c => c.ColumnName == column.InternalName).All(c => PropertyTypes.IsId(c.Property.PropertyType));

    /// <summary>The columns SharePoint looks up for a request, by internal name.</summary>
    /// <param name="Read">Those it reads.</param>
    /// <param name="Needed">
    /// Those it needs for anything else. One followed by a join from a joined List has the alias of that List before it.
    /// </param>
    /// <param name="Again">How many of them it may look up once more, for joins that go on from a joined List.</param>
    private sealed record LookedUp(IReadOnlyList<string> Read, IReadOnlyList<string> Needed, int Again)
    {
        public IReadOnlyList<string> OnlyRead { get; } = Read.Except(Needed).ToList();

        public IReadOnlyList<string> Names => [.. Needed, .. OnlyRead];

        public int AtMost => Names.Count + Again;

        /// <param name="step">The step the request is of.</param>
        /// <param name="caml">The CAML of the request.</param>
        /// <param name="columns">The columns of its List that SharePoint looks up unless they are meant by their id.</param>
        public static LookedUp For(QueryPlanStep step, string caml, IEnumerable<ColumnSchema> columns)
        {
            var holdsSeveral = columns.ToDictionary(column => column.InternalName, column => column.AllowsMultipleValues, StringComparer.Ordinal);
            var view = XElement.Parse(caml);
            var fields = view.Elements("ViewFields").Elements("FieldRef").ToLookup(field => field.Attribute("LookupId") is not null, Name);
            var ordered = view.Elements("Query").Elements("OrderBy").Elements("FieldRef").Select(Name);
            var comparedWithNull = view.Elements("Query").Descendants("FieldRef")
                .Where(field => field.Parent!.Name.LocalName is "IsNull" or "IsNotNull")
                .Select(Name)
                .Where(name => !fields[true].Contains(name) && !holdsSeveral.GetValueOrDefault(name));

            // Each join counts, also a second one that follows the same column.
            var joined = step.Joins.Select(join => $"{(join.Parent is { } parent ? $"{parent.Alias}." : "")}{join.Relationship.LookupColumn}").ToList();
            var fromJoined = step.Joins.Where(join => join.Parent is not null).Select(join => (join.Relationship.Referencing.List, join.Relationship.LookupColumn));
            return new LookedUp(
                Read: fields[false].Where(holdsSeveral.ContainsKey).ToList(),
                Needed: [.. joined, .. ordered.Concat(comparedWithNull).Where(holdsSeveral.ContainsKey).Except(joined)],
                Again: fromJoined.Distinct().Count());
        }

        private static string Name(XElement field) => (string)field.Attribute("Name")!;
    }
}

/// <summary>How a step reads some columns otherwise, for its requests to stay within the lookup column threshold.</summary>
/// <param name="AtMost">The most columns SharePoint would have to look up for a request without it.</param>
/// <param name="UserIds">The Person columns that a request reads by their id, also if it only compared them with null before.</param>
/// <param name="Apart">The columns that a request leaves out, to be fetched by the ids of its items once those are known.</param>
internal sealed record LookupSplit(int AtMost, IReadOnlyList<string> UserIds, IReadOnlyList<string> Apart)
{
    /// <summary>The CAML of one of the step's requests, with its ViewFields as the split has them.</summary>
    public string AppliedTo(string caml)
    {
        var view = XElement.Parse(caml);
        var fields = view.Element("ViewFields")!;
        fields.Elements("FieldRef").Where(field => UserIds.Concat(Apart).Contains((string?)field.Attribute("Name"))).Remove();
        fields.Add(UserIds.Select(name => CamlView.FieldRef(name, byId: true)));
        return view.ToString(SaveOptions.DisableFormatting);
    }
}
