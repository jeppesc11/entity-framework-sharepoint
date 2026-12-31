using System.Linq.Expressions;
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Turns a <see cref="LogicalQuery"/> into a <see cref="QueryPlan"/>, from the model, the Site bindings and, where the
/// strategy or the CAML depends on column types, the List schemas in the process-wide metadata cache. It never fetches
/// items, and it loads metadata only where it needs it: a query on one List alone sends no request to plan, unless it
/// filters on an enum property, whose column may be a Choice or a Text column, or on a text, or is ordered, and the List Context has a connection.
/// </summary>
/// <remarks>
/// The include tree is split into Server Join segments: a segment is the List a step reads and the chain of Lookup
/// Relationships SharePoint joins to it on that List's Site. The query starts the first segment; every Logical
/// Relationship in the tree, wherever it sits, starts another, as an In-Memory Join step reading the Referenced List on
/// its own Site. Steps come in the order their inputs are known: a step after the step it starts from.
/// </remarks>
internal sealed partial class QueryPlanner
{
    /// <summary>What <see cref="Projects"/> comes to, as the log says it.</summary>
    public const string ProjectsOnly = "a join brings only lines of text, numbers, amounts and dates";

    /// <summary>What <see cref="FiltersThroughJoin"/> comes to, as the log says it.</summary>
    public const string FiltersOnly = "SharePoint filters through a join only by a line of text";

    private readonly LogicalQuery _query;
    private readonly ListContext _context;
    private readonly bool _isToRun;
    private readonly CancellationToken _cancellationToken;
    private readonly bool _allowIncrementalResults;

    /// <summary>The schema of the List that an ordered query starts from; <c>null</c> for a query that is not, or if it is not known (<see cref="OrderedSchemaAsync"/>).</summary>
    private readonly ListSchema? _orderedSchema;

    /// <summary>The steps after the query's own planned so far, in plan order.</summary>
    private readonly List<KeyedStep> _keyed = [];

    private QueryPlanner(LogicalQuery query, ListContext context, bool isToRun, ListSchema? orderedSchema, CancellationToken cancellationToken)
    {
        _query = query;
        _context = context;
        _isToRun = isToRun;
        _orderedSchema = orderedSchema;
        _cancellationToken = cancellationToken;
        _allowIncrementalResults = query.AllowIncrementalResults ?? context.AllowIncrementalResultsByDefault;
    }

    /// <summary>Plans a query.</summary>
    /// <param name="query">The query.</param>
    /// <param name="context">The List Context to run it in.</param>
    /// <param name="isToRun">Whether it is about to run, or somebody only asks for its plan.</param>
    /// <param name="cancellationToken">Cancels the metadata requests.</param>
    public static async Task<QueryPlan> PlanAsync(LogicalQuery query, ListContext context, bool isToRun, CancellationToken cancellationToken)
    {
        // A Site that is not bound is told of first, also for a query that needs no request at all.
        var site = context.SiteFor(query.Root.SiteRole);
        if (query.RowLimit == 0)
        {
            return new QueryPlan(query.Root, query: null, keyed: []);
        }

        var orderedSchema = await OrderedSchemaAsync(query, context, isToRun, cancellationToken).ConfigureAwait(false);
        await InvalidQueries.ThrowIfInvalidAsync(query, orderedSchema, context, cancellationToken).ConfigureAwait(false);
        var includes = await WithoutLackingAsync(query.Includes, context, cancellationToken).ConfigureAwait(false);
        return await new QueryPlanner(SharedItems.ReadAlike(query with { Includes = includes }), context, isToRun, orderedSchema, cancellationToken).PlanAsync(site).ConfigureAwait(false);
    }

    /// <summary>
    /// The schema of the List that a query starts from, if it takes one to tell whether SharePoint can order it so, also where the order is left out; <c>null</c> if not, or if
    /// the Site does not have the List, which the query says when it runs. A query that is about to run needs the schema anyway. Whoever only asks for the plan may do so
    /// without a connection, as the application's own tests do, and gets it all the same: it then does not say what only the schema tells.
    /// </summary>
    private static async Task<ListSchema?> OrderedSchemaAsync(LogicalQuery query, ListContext context, bool isToRun, CancellationToken cancellationToken)
    {
        if (!RefusedOrder.MayBe(query.OrderingsSaid))
        {
            return null;
        }

        try
        {
            return (await context.Metadata.FindAsync(query.Root, cancellationToken).ConfigureAwait(false))?.Schema;
        }
        catch (Exception) when (!isToRun && !cancellationToken.IsCancellationRequested)
        {
            return null;
        }
    }

    private async Task<QueryPlan> PlanAsync(Uri site)
    {
        var segment = new Segment(_query.Root, site, navigation: "", round: 0);
        foreach (var include in _query.Includes)
        {
            await IncludeAsync(include, segment, parent: null).ConfigureAwait(false);
        }

        var query = await WithinThresholdAsync(await QueryStepAsync(segment).ConfigureAwait(false)).ConfigureAwait(false);
        var plan = new QueryPlan(_query.Root, query, await WithinThresholdAsync(_keyed).ConfigureAwait(false))
        {
            Projection = Compile(_query),
        };
        foreach (var step in plan.Steps)
        {
            ConditionLimit.ThrowIfPassed(step);
        }

        return plan;
    }

    /// <summary>The step that queries the List the query starts from, once its includes are planned.</summary>
    private async Task<QueryStep> QueryStepAsync(Segment segment)
    {
        var (remaining, walk) = await SplitOffReverseWalkAsync().ConfigureAwait(false);
        var (own, lacked) = remaining is null ? (null, []) : await TypeAsync(remaining, _query.Root).ConfigureAwait(false);
        var filter = own is null ? null : await ResolveRelatedColumnsAsync(own, segment).ConfigureAwait(false);
        var requests = walk is null
            ? RequestsFor(filter, segment.Joins)
            : await RequestsAfterAsync(walk, filter, segment).ConfigureAwait(false);
        return new QueryStep(_query.Root, segment.Site, requests, _allowIncrementalResults)
        {
            RowLimit = _query.RowLimit,
            Joins = segment.Joins,
            Selection = _query.Selection,
            LackedChoices = lacked,
            ShownApart = filter is null ? [] : ShownApart(filter),
            RefusedOrder = _orderedSchema is null
                ? null
                : RefusedOrder.Of(_query.Orderings, filter, (requests as QueryRequests.PerWalkedKeys)?.Fetch, _orderedSchema),
        };
    }

    /// <summary>
    /// The lookups that the filter has the query read by their id, though a property it reads holds what they show, as an
    /// <see cref="IFieldLookupValue"/> does. Where every item found has an empty one, there is nothing it shows.
    /// </summary>
    private List<string> ShownApart(Filter filter)
    {
        var byId = CamlWhere.ReadById(filter)
            .Where(lookup => !filter.Implies(leaf => CamlWhere.FindsEmptyLookup(leaf) && leaf.Column.ColumnName == lookup))
            .ToHashSet(StringComparer.Ordinal);
        return _query.Selection.Columns.Select(column => column.ColumnName).Where(byId.Contains).Distinct(StringComparer.Ordinal).ToList();
    }

    /// <summary>The requests of a query with this filter: one, unless it is filtered on more values than one takes.</summary>
    private QueryRequests RequestsFor(Filter? filter, IReadOnlyList<ServerJoin> joins)
    {
        if (filter is null || ValueChunks.ManyIn(filter) is not { } many)
        {
            return new QueryRequests.One(Caml(filter, joins));
        }

        if (_query.Orderings.Count == 0)
        {
            return ValueChunks.Of(filter, many, chunk => Caml(chunk, joins));
        }

        // SharePoint orders the items of one request, so an ordered query is not split.
        return many.Column.HoldsSeveral
            ? throw new NotSupportedException(
                $"The query on Entity '{_query.Root.Name}' is ordered, and asks for the items whose column '{many.Column.ColumnName}' holds one of " +
                $"{many.Values.Count} ids, more than the {CamlWhere.MaxInValues} one request carries. SharePoint orders the items of each request on its own, " +
                "so the items of several cannot be returned in one order. Ask for fewer ids, or remove OrderBy and order the items in memory.")
            : new QueryRequests.One(Caml(filter, joins));
    }

    private Task<TStep> WithinThresholdAsync<TStep>(TStep step) where TStep : QueryPlanStep =>
        LookupColumnThreshold.KeepWithinAsync(step, _context, _cancellationToken);

    private async Task<IReadOnlyList<KeyedStep>> WithinThresholdAsync(IReadOnlyList<KeyedStep> steps)
    {
        var within = new List<KeyedStep>(steps.Count);
        foreach (var step in steps)
        {
            within.Add(await WithinThresholdAsync(step).ConfigureAwait(false));
        }

        return within;
    }

    /// <summary>A filter on an Entity's own List, typed by its schema, and the columns that it asks for no choice of.</summary>
    private async Task<(Filter Filter, IReadOnlyList<LackedChoice> Lacked)> TypeAsync(Filter filter, EntityModel entity)
    {
        var (typed, schema) = await SchemaTypes.TypeAsync(filter, entity, _context, _isToRun, _cancellationToken).ConfigureAwait(false);
        return (typed, schema is null ? [] : LackedChoice.In(typed, entity, schema));
    }

    /// <summary>
    /// The <c>Select</c> selector as a delegate over the materialized root item, the ids its lookups hold and where the navigations lead that only the
    /// selector goes by, or <c>null</c> without one.
    /// </summary>
    private Func<object, IReadOnlyList<int?>, UnfilledNavigations, object?>? Compile(LogicalQuery query)
    {
        if (query.Projection is not { } projection)
        {
            return null;
        }

        var selector = new EntitiesMade(_context).Visit(projection);
        var item = Expression.Parameter(typeof(object), "item");
        var (lookupIds, unfilled) = (Expression.Parameter(typeof(IReadOnlyList<int?>), "lookupIds"), Expression.Parameter(typeof(UnfilledNavigations), "unfilled"));
        Func<EntityModel, Uri> sites = entity => _context.SiteFor(entity.SiteRole);
        var body = Expression.Invoke(selector, Expression.Convert(item, query.Root.ClrType), lookupIds, unfilled, Expression.Constant(sites));
        return Expression.Lambda<Func<object, IReadOnlyList<int?>, UnfilledNavigations, object?>>(Expression.Convert(body, typeof(object)), item, lookupIds, unfilled).Compile();
    }

    /// <summary>
    /// An include tree without the lookups that follow an Optional Column their List lacks: nothing is there to follow, so
    /// their navigations stay <c>null</c>. SharePoint refuses a join through a column it does not know.
    /// </summary>
    private static async Task<IReadOnlyList<IncludeNode>> WithoutLackingAsync(
        IReadOnlyList<IncludeNode> includes, ListContext context, CancellationToken cancellationToken)
    {
        var kept = new List<IncludeNode>(includes.Count);
        foreach (var include in includes)
        {
            if (include.Relationship is not LookupRelationship lookup ||
                !await LacksAsync(lookup.Referencing, lookup.LookupColumn, context, cancellationToken).ConfigureAwait(false))
            {
                kept.Add(include with { Children = await WithoutLackingAsync(include.Children, context, cancellationToken).ConfigureAwait(false) });
            }
        }

        return kept;
    }

    /// <summary>Whether an Entity's List lacks a column. Only for an Optional Column is the schema loaded to tell.</summary>
    private static async Task<bool> LacksAsync(EntityModel entity, string columnName, ListContext context, CancellationToken cancellationToken)
    {
        if (!entity.OptionalColumns.Contains(columnName))
        {
            return false;
        }

        var (_, _, schema) = await context.Metadata.GetAsync(entity, cancellationToken).ConfigureAwait(false);
        return entity.Lacks(columnName, schema);
    }

    /// <summary>
    /// Plans an include under a segment, from the segment's own Entity or, continued with <c>ThenInclude</c>, from the
    /// Entity of a <paramref name="parent"/> join in it. A lookup of one item extends the segment's Server Join. Any other
    /// Relationship starts a new segment, on the Referenced List's Site, connected by an In-Memory Join.
    /// </summary>
    private Task IncludeAsync(IncludeNode include, Segment segment, ServerJoin? parent) =>
        include.Relationship is SingleLookupRelationship lookup
            ? ServerJoinAsync(include, lookup, segment, parent)
            : InMemoryJoinAsync(include, segment, parent);

    /// <summary>
    /// An included lookup of one item becomes a Server Join that projects the Referenced Entity's Projectable Columns,
    /// told apart by the Referenced List's schema (<see cref="Projects"/>). Every other column, and the ids of the
    /// included Entity's own lookups, come from a follow-up fetch by id. A <c>ThenInclude</c> under the include continues the
    /// same Server Join from the joined List, so a chain of Lookup Relationships is one CAML query; joins are added parent
    /// first. The join that continues over a lookup tells its id as well, unless it finds no item there.
    /// </summary>
    private async Task ServerJoinAsync(IncludeNode include, SingleLookupRelationship lookup, Segment segment, ServerJoin? parent)
    {
        // A Select may read only some of the Referenced Entity's columns.
        var types = await ColumnTypesAsync(lookup).ConfigureAwait(false);
        var read = types.Where(c => include.Selection.Columns.Contains(c.Key)).ToList();
        var projected = read.Where(c => Projects(c.Value)).Select(c => (c.Key, c.Value));
        var join = ServerJoinOver(segment, lookup, projected, await NamesAsync(segment).ConfigureAwait(false), parent) with { Include = include };
        segment.Joins.Add(join);

        var anew = include.Selection with { Columns = read.Select(c => c.Key).ToList(), NavigationIds = [] };
        var followUp = new FollowUp(segment, join, anew with { Columns = read.Where(c => !Projects(c.Value)).Select(c => c.Key).ToList() })
        {
            Anew = anew,
            FetchAnew = new KeyedFetch(FilterColumn.Id, [.. FieldsOfItems(anew), .. LookupsFollowed(include).Select(followed => new ViewField(followed.LookupColumn, ById: true))]),
        };
        if (!followUp.Fills.IsEmpty)
        {
            segment.FollowUps[join.Path] = followUp;
            _keyed.Add(FollowUpStep(followUp, segment));
        }

        foreach (var child in include.Children)
        {
            await IncludeAsync(child, segment, join).ConfigureAwait(false);
        }
    }

    private KeyedStep FollowUpStep(FollowUp followUp, Segment segment)
    {
        var fetch = new KeyedFetch(FilterColumn.Id, [.. FieldsOfItems(followUp.Fills)]);
        return new KeyedStep(followUp, segment.Site, fetch, _allowIncrementalResults) { Selection = followUp.Fills };
    }

    /// <summary>The lookups by which a Server Join goes on from the items of an include.</summary>
    private static IEnumerable<SingleLookupRelationship> LookupsFollowed(IncludeNode include) =>
        include.Children.Select(child => child.Relationship).OfType<SingleLookupRelationship>();

    /// <summary>
    /// An included Logical Relationship, or multi-value lookup, becomes an In-Memory Join: once the referencing items are known, the
    /// Referenced List, on the Site bound to its own Site Role, is fetched in chunks by the keys they hold, and its items are matched to the
    /// referencing items by them. The Referenced List starts a Server Join segment of its own: the lookups of one item included from it in
    /// turn are joined by SharePoint in the same fetch. Its strategy needs no schema, so planning it sends no request unless such a join
    /// needs the schema of a List it joins, or its key is an <c>int</c>, which may be a user id (<see cref="SchemaTypes.KeyColumnAsync"/>).
    /// </summary>
    /// <remarks>SharePoint refuses a join through a lookup that holds several values (verified on a tenant), so that is never a Server Join.</remarks>
    private async Task InMemoryJoinAsync(IncludeNode include, Segment from, ServerJoin? parent)
    {
        var (relationship, referenced) = (include.Relationship, include.Relationship.Referenced);
        var navigation = parent is null ? from.PathTo(relationship.Navigation.Name) : $"{parent.Navigation}.{relationship.Navigation.Name}";
        var round = from.Round + (parent is not null && KeysComeWithFollowUp(relationship, from, parent) ? 2 : 1);
        var segment = new Segment(referenced, _context.SiteFor(referenced.SiteRole), navigation, round);

        // The step's place comes before the steps of the segment it starts, which need its Entities.
        var place = _keyed.Count;
        foreach (var child in include.Children)
        {
            await IncludeAsync(child, segment, parent: null).ConfigureAwait(false);
        }

        var fields = CamlJoins.ViewFields(FieldsOfItems(include.Selection), segment.Joins);
        var referencing = parent?.Navigation ?? from.Navigation;
        (InMemoryJoin Fills, KeyedFetch Fetch) join = relationship switch
        {
            LogicalRelationship logical => (
                new LogicalJoin(from, include, logical, referencing, segment),
                new KeyedFetch(await SchemaTypes.KeyColumnAsync(referenced, logical.ReferencedKey, _context, _cancellationToken).ConfigureAwait(false), fields)
                {
                    Scope = CamlScope.Of(referenced),
                }),
            MultiLookupRelationship multiLookup => (
                new MultiLookupJoin(from, include, multiLookup, referencing, segment),
                new KeyedFetch(FilterColumn.Id, fields)),
            _ => throw new InvalidOperationException($"Unknown Relationship {relationship}."),
        };
        _keyed.Insert(place, new KeyedStep(join.Fills, segment.Site, join.Fetch with { Joins = segment.Joins }, _allowIncrementalResults)
        {
            Joins = segment.Joins,
            Selection = include.Selection,
        });
    }

    /// <summary>
    /// Whether the keys that lead on from the items a Server Join finds arrive with the join's follow-up fetch: the ids in a multi-value lookup,
    /// and a referencing key that is not a Projectable Column.
    /// </summary>
    private static bool KeysComeWithFollowUp(Relationship relationship, Segment segment, ServerJoin join) =>
        segment.FollowUps.TryGetValue(join.Path, out var followUp) &&
        (relationship is not LogicalRelationship logical || followUp.Fills.Columns.Any(c => c.ColumnName == logical.ReferencingKey.ColumnName));

    /// <summary>
    /// Whether a Server Join projects a column of this type: SharePoint projects Text, Number, Currency and DateTime
    /// values as text in a fixed format the library reads exactly (invariant numbers with 15 significant digits,
    /// as a direct read returns them too; ISO 8601 UTC dates), verified against a live tenant. Other types
    /// come from a follow-up fetch by id.
    /// </summary>
    /// <remarks>
    /// SharePoint projects a calculated column that gives text too, but not as a direct read has it: a number that the formula gives as <c>2.50000000000000</c> in place of
    /// <c>2.5</c>, and where the formula fails the number of the error, such as <c>0</c>, which nothing tells from a result. A filter there finds no number by its text, and not that a text is
    /// empty (each verified on a tenant).
    /// </remarks>
    private static bool Projects(FieldType type) =>
        type is FieldType.Text or FieldType.Number or FieldType.Currency or FieldType.DateTime;

    /// <summary>
    /// Whether a filter on a related column of this type runs on its projected field inside the Server Join. Only Text:
    /// SharePoint compares projected Number, Currency and DateTime values wrongly without an error (an <c>Eq</c> finds
    /// nothing, a Currency comparison finds nothing, a DateTime <c>Gt</c> acts as <c>Geq</c>), so a filter on
    /// them takes a Reverse Walk, which compares them on their own List.
    /// </summary>
    private static bool FiltersThroughJoin(FieldType type) => type is FieldType.Text;

    /// <summary>
    /// The types of the Referenced Entity's columns, in model order, from the Referenced List's schema, without the Optional
    /// Columns it lacks. A Lookup Relationship never leaves its Site Role, so the Referenced List is on the same Site.
    /// </summary>
    private async Task<Dictionary<ColumnMapping, FieldType>> ColumnTypesAsync(SingleLookupRelationship lookup)
    {
        var referenced = lookup.Referenced;
        var (site, _, schema) = await _context.Metadata.GetAsync(referenced, _cancellationToken).ConfigureAwait(false);
        return referenced.Columns.Where(column => !referenced.Lacks(column.ColumnName, schema)).ToDictionary(
            column => column,
            column => (schema.FindColumn(column.ColumnName) ?? throw referenced.NoSuchColumn(column, site)).Type);
    }

    /// <summary>
    /// A Server Join over a Lookup Relationship, projecting <paramref name="columns"/>, from the segment's List or, continued
    /// with <c>ThenInclude</c>, from the List of its <paramref name="parent"/> join. A join from a joined List reads the
    /// related item's id from that List's ID, projected, since its lookup column is not on the segment's List.
    /// </summary>
    private static ServerJoin ServerJoinOver(
        Segment segment,
        SingleLookupRelationship lookup,
        IEnumerable<(ColumnMapping Column, FieldType Type)> columns,
        JoinNames names,
        ServerJoin? parent = null)
    {
        var name = lookup.Navigation.Name;
        var alias = names.Alias(parent?.Alias, name);
        var path = parent is null ? name : $"{parent.Path}.{name}";
        return new ServerJoin(
            lookup,
            path,
            alias,
            parent is null ? lookup.LookupColumn : names.Field(alias, EntityModel.KeyColumnName),
            columns.Select(c => Projected(alias, c.Column, c.Type, names)).ToList())
        {
            Navigation = segment.PathTo(path),
            Parent = parent,
            VersionField = names.Field(alias, EntityModel.VersionColumnName),
        };
    }

    private static ProjectedColumn Projected(string alias, ColumnMapping column, FieldType type, JoinNames names) =>
        new(column, names.Field(alias, column.ColumnName), type);

    /// <summary>The names in use in a segment's step, which start with the columns of the List the step reads.</summary>
    private async Task<JoinNames> NamesAsync(Segment segment)
    {
        if (segment.Names is null)
        {
            var (_, _, schema) = await _context.Metadata.GetAsync(segment.Entity, _cancellationToken).ConfigureAwait(false);
            segment.Names = new JoinNames(schema);
        }

        return segment.Names;
    }

    /// <summary>
    /// Resolves the filter's columns of related Entities to the fields their Server Joins project them as. A filter on a
    /// navigation that is not included joins its List just to filter, without loading the navigation. Every related
    /// column left in the filter is one over a Lookup Relationship that <see cref="FiltersThroughJoin"/>, or the item it leads to: any
    /// other went to a Reverse Walk.
    /// </summary>
    private async Task<Filter> ResolveRelatedColumnsAsync(Filter filter, Segment segment)
    {
        var joins = segment.Joins;
        var resolved = new Dictionary<FilterColumn, FilterColumn>();
        foreach (var column in filter.Columns.Where(c => c.Via is not null).Distinct())
        {
            var names = await NamesAsync(segment).ConfigureAwait(false);
            var index = JoinAlong(column.Followed.Cast<SingleLookupRelationship>(), segment, names);
            var (join, field) = Projecting(joins[index], column, names);
            joins[index] = join;
            resolved[column] = new FilterColumn(field, ValueKind.Lookup);
        }

        return filter.MapLeaves(leaf => resolved.TryGetValue(leaf.Column, out var field) ? Resolved(leaf, field) : leaf);
    }

    /// <summary>
    /// Where in a segment's joins the last of some lookups is followed, each from the List that the one before it joins, the first from the step's own. It adds a
    /// join for each that an <c>Include</c> or another condition does not follow already.
    /// </summary>
    private static int JoinAlong(IEnumerable<SingleLookupRelationship> lookups, Segment segment, JoinNames names)
    {
        var (joins, index) = (segment.Joins, -1);
        foreach (var lookup in lookups)
        {
            var parent = index < 0 ? null : joins[index];
            index = joins.FindIndex(join => join.Parent?.Path == parent?.Path && join.Relationship == lookup);
            if (index < 0)
            {
                joins.Add(ServerJoinOver(segment, lookup, [], names, parent));
                index = joins.Count - 1;
            }
        }

        return index;
    }

    /// <summary>
    /// A condition on a related Entity's column as one on the field its join projects it as. One that there is an item asks for a
    /// lookup that holds an id too. SharePoint finds that by the lookup's index, and refuses the other by itself on a List past the
    /// list view threshold.
    /// </summary>
    private static Filter Resolved(ColumnFilter condition, FilterColumn field)
    {
        var resolved = condition with { Column = field };
        return condition is NullFilter { IsNull: false, Column: { Via: SingleLookupRelationship lookup, RelatedColumn: null } }
            ? new AndFilter(new NullFilter(FilterColumn.LookupIdOf(lookup), IsNull: false), resolved)
            : resolved;
    }

    /// <summary>
    /// A join that projects what a filter asks of its item, and the field it does so as. An included navigation's join already projects
    /// the item's version and every Projectable Column; a join just to filter projects only what is filtered on.
    /// </summary>
    private static (ServerJoin Join, string Field) Projecting(ServerJoin join, FilterColumn column, JoinNames names)
    {
        if (column.RelatedColumn is not { } related)
        {
            return (join with { IsAskedForItem = true }, join.VersionField);
        }

        if (join.Columns.FirstOrDefault(c => c.Column == related) is { } projected)
        {
            return (join, projected.FieldName);
        }

        projected = Projected(join.Alias, related, FieldType.Text, names); // Only Text filters through a join.
        return (join with { Columns = [.. join.Columns, projected] }, projected.FieldName);
    }

    /// <summary>
    /// The fields that items are made from: their id and Item Version, then their mapped columns and the
    /// columns of their lookups' id properties, or those of them a <c>Select</c> reads.
    /// </summary>
    private static IEnumerable<ViewField> FieldsOfItems(Selection selection) =>
        [new(EntityModel.KeyColumnName), new(EntityModel.VersionColumnName), .. FieldsOf(selection)];

    /// <summary>The fields that fill what is read of an Entity, from its own List. The id property of a lookup needs only its id.</summary>
    private static IEnumerable<ViewField> FieldsOf(Selection selection) =>
    [
        .. selection.Columns.Select(column => new ViewField(column.ColumnName)),
        .. selection.LookupIds.Concat(selection.NavigationIds).Select(lookup => new ViewField(lookup.LookupColumn, ById: true)),

        // Of several values SharePoint gives what each shows too, however it is asked (verified on a tenant).
        .. selection.MultiLookupIds.Concat(selection.Followed).Select(lookup => new ViewField(lookup.LookupColumn)),
    ];

    /// <summary>
    /// The CAML of the query on the List the query starts from, with <paramref name="keys"/>, the condition on one chunk
    /// of a Reverse Walk's keys, if any, joined to the filter with <c>And</c>.
    /// </summary>
    private string Caml(Filter? filter, IReadOnlyList<ServerJoin> joins, XElement? keys = null, bool areKeysOfSeveral = false) =>
        CamlView.Of(
            CamlScope.Of(_query.Root),
            CamlJoins.ViewFields(FieldsOfItems(_query.Selection), joins),
            filter,
            keys,
            areKeysOfSeveral,
            joins,
            _query.Orderings,
            _query.RowLimit);
}
