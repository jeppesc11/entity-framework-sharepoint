using System.Diagnostics.CodeAnalysis;
using System.Linq.Expressions;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Translates a <c>Select</c> selector into what the query must fetch: the columns it reads of each Entity, and the
/// navigations it follows, as the include tree the planner already turns into Server Joins, follow-up fetches and
/// In-Memory Joins. The selector itself runs on the materialized items, so it may compute anything from the members it
/// reads; but every member it reads of an Entity must be mapped, or it would silently read a default.
/// </summary>
/// <remarks>
/// <para>
/// An Entity read only through its members is fetched with just those columns, and by each navigation with those that are read by it. An Entity
/// the selector uses whole (e.g. <c>r => r</c>, <c>r => new { r.Customer }</c>, or passed to a method) is fetched with every column, and with the
/// navigations <c>Include</c> and <c>ThenInclude</c> load from it, as Entity Framework does; any other <c>Include</c>
/// is ignored, because the projection does not return the Entity it loads.
/// </para>
/// <para>
/// That goes for the items of a collection navigation too. A selector runs LINQ on them in memory, as <c>p => p.Topics.Select(t => t.Title)</c> does,
/// so what it reads of them is what its lambdas read, and those can go on by the items' own navigations, as with <c>t.Area.Title</c>. Where the
/// lambdas do not tell all that is read, the items are used whole (<see cref="SelectorPaths"/>).
/// </para>
/// <para>
/// The id of a navigation of the query's own Entity is read from its lookup column, whether the selector follows the navigation for
/// anything else or not: it needs no Server Join. That is not so of whether the navigation is <c>null</c>, which only a join tells:
/// a lookup keeps the id of an item that is gone.
/// </para>
/// <para>
/// An Entity gets a navigation filled if that is included, or if the selector returns the item it leads to beside the Entity (<see cref="EntitiesReturned"/>).
/// Any other that the selector goes by is left as it is, and the selector follows it in the <see cref="UnfilledNavigations"/> of the run instead. A selector that
/// only reads a customer's city would else leave a customer on the order that has nothing but a city.
/// </para>
/// </remarks>
internal static partial class ProjectionTranslator
{
    public static LogicalQuery Translate(LogicalQuery source, LambdaExpression selector)
    {
        selector = HeldLambdas.WrittenOut(selector);
        var paths = new SelectorPaths(source.Root, selector.Parameters[0]);
        paths.NoteAll(selector.Body);
        var usage = new Usage(source.Root, paths);
        usage.Visit(selector.Body);
        usage.Own.Keep(source.Includes);
        foreach (var path in EntitiesReturned.PathsIn(selector, paths))
        {
            // A property of type object may hold an Entity, as far as its type tells. One that is not used whole is not returned.
            if (usage.Own.Find(path) is { IsWhole: true } read)
            {
                read.IsReturned = true;
            }
        }

        var (ids, unfilled) = (Expression.Parameter(typeof(IReadOnlyList<int?>), "lookupIds"), Expression.Parameter(typeof(UnfilledNavigations), "unfilled"));
        var sites = Expression.Parameter(typeof(Func<EntityModel, Uri>), "sites");
        var body = new MissingValues(paths, usage, selector.Parameters[0], ids, unfilled, sites).Visit(selector.Body);
        return source with
        {
            Selection = usage.Own.Selection with { NavigationIds = usage.NavigationIds },
            Includes = usage.Own.Includes,
            Projection = Expression.Lambda(body, selector.Parameters[0], ids, unfilled, sites),
        };
    }

    /// <summary>
    /// The lookup that a member reads the id through, as <c>r.Customer.Id</c> does; <c>null</c> for any other, or if it is not of the query's Entity. It has to be
    /// read of the navigation itself: an operator that gives the same customer may also find none.
    /// </summary>
    private static SingleLookupRelationship? LookupReadForItsId(MemberExpression node, SelectorPaths paths) =>
        node.Expression is { } navigation && paths.ToOne(navigation) is [SingleLookupRelationship lookup] && node.Member.Name == lookup.Referenced.IdProperty.Name
        && MemberPath.WithoutCasts(navigation) is MemberExpression { Expression: { } from } && MemberPath.WithoutCasts(from) is ParameterExpression
            ? lookup
            : null;

    /// <summary>What a selector reads of the Entities that a navigation path leads to, and by which navigations it goes on from them.</summary>
    private sealed class Read(EntityModel entity)
    {
        private readonly HashSet<ColumnMapping> _columns = [];
        private readonly HashSet<LookupRelationship> _ids = [];
        private readonly List<(Relationship Navigation, Read Read)> _next = [];

        /// <summary>Whether the selector uses the Entities themselves, and so anything they hold.</summary>
        public bool IsWhole { get; set; }

        /// <summary>Whether the selector returns the Entities, and does not only work something out with them.</summary>
        public bool IsReturned { get; set; }

        /// <summary>Whether <c>Include</c> or <c>ThenInclude</c> loads the Entities from others that the selector uses whole.</summary>
        private bool IsIncluded { get; set; }

        public Selection Selection => IsWhole
            ? Selection.Whole(entity)
            : new Selection(
                entity,
                entity.Columns.Where(_columns.Contains).ToList(),
                entity.LookupsWithIdProperty.Where(_ids.Contains).ToList(),
                entity.MultiLookupsWithIdProperty.Where(_ids.Contains).ToList());

        public IReadOnlyList<IncludeNode> Includes =>
            _next.Select(next => new IncludeNode(next.Navigation)
            {
                Selection = next.Read.Selection,
                IsFilled = IsFilled(next.Navigation),
                Children = next.Read.Includes,
            }).ToList();

        /// <summary>Whether the Entities get a navigation filled: if the items it leads to are included, or if the selector returns those beside the Entities.</summary>
        public bool IsFilled(Relationship navigation) => Find(navigation) is { } read && (read.IsIncluded || (IsReturned && read.IsReturned));

        /// <summary>What is read of the Entities that a path leads to from these; <c>null</c> if the selector does not go by it.</summary>
        public Read? Find(IEnumerable<Relationship> path) => path.Aggregate((Read?)this, (read, navigation) => read?.Find(navigation));

        /// <summary>What is read of the Entities that a navigation leads to from these.</summary>
        public Read By(Relationship navigation)
        {
            if (Find(navigation) is { } known)
            {
                return known;
            }

            var read = new Read(navigation.Referenced);
            _next.Add((navigation, read));

            // A Logical Relationship is matched on its key columns, whether the projection reads them or not.
            if (navigation is LogicalRelationship logical)
            {
                TryRead(logical.ReferencingKey.Property.Name);
                read.TryRead(logical.ReferencedKey.Property.Name);
            }

            return read;
        }

        /// <summary>
        /// Notes that a property is read of the Entities: their id, a column, or the id or ids of a lookup. Returns whether it is one of those, which
        /// a query can fetch.
        /// </summary>
        public bool TryRead(string property)
        {
            // Every materialized item is read with its id and Item Version.
            if (property == entity.IdProperty.Name || property == entity.VersionProperty?.Name)
            {
                return true;
            }

            if (entity.FindMapping(property) is { } column)
            {
                _columns.Add(column);
                return true;
            }

            if (entity.Lookups.FirstOrDefault(lookup => lookup.IdProperty?.Name == property) is { } held)
            {
                _ids.Add(held);
                return true;
            }

            return false;
        }

        /// <summary>Keeps what <c>Include</c> loads from the Entities that the selector uses whole.</summary>
        public void Keep(IReadOnlyList<IncludeNode> includes)
        {
            foreach (var include in includes)
            {
                if (IsWhole)
                {
                    var included = By(include.Relationship);
                    (included.IsWhole, included.IsIncluded) = (true, true);
                }

                Find(include.Relationship)?.Keep(include.Children);
            }
        }

        private Read? Find(Relationship navigation) => _next.FirstOrDefault(next => next.Navigation == navigation).Read;
    }

    /// <summary>Collects what a selector reads.</summary>
    private sealed class Usage(EntityModel root, SelectorPaths paths) : ExpressionVisitor
    {
        private readonly ComparedEntities _compared = new(paths);

        /// <summary>What it reads of the query's own Entity.</summary>
        public Read Own { get; } = new(root);

        /// <summary>The lookups of the root Entity that the selector reads the id of through their navigation.</summary>
        public List<SingleLookupRelationship> NavigationIds { get; } = [];

        /// <summary>An expression that yields Entities, and is not only read a member of or gone on from (<see cref="VisitPartly"/>), uses them whole.</summary>
        [return: NotNullIfNotNull(nameof(node))]
        public override Expression? Visit(Expression? node)
        {
            if (node is null || paths.To(node) is not { } path)
            {
                return base.Visit(node);
            }

            ReadBy(path).IsWhole = true;
            VisitPartly(node);
            return node;
        }

        /// <summary>Visits an expression that yields Entities of which something is read, by a member of it or by going on from them.</summary>
        private void VisitPartly(Expression entities)
        {
            switch (entities)
            {
                case UnaryExpression converted:
                    VisitPartly(converted.Operand);
                    return;
                case MemberExpression { Expression: { } from }:
                    ReadBy(paths.To(entities)!);
                    if (paths.To(from) is null)
                    {
                        Visit(from); // An object of an anonymous type, as after a let.
                    }
                    else
                    {
                        VisitPartly(from);
                    }

                    return;
                case MethodCallExpression call:
                    VisitOperator(call);
                    return;
            }
        }

        /// <summary>What is read of the Entities that a navigation path leads to, which the selector follows.</summary>
        private Read ReadBy(IReadOnlyList<Relationship> path) => path.Aggregate(Own, (read, navigation) => read.By(navigation));

        /// <summary>The access ends at the first column, id or lookup id property; whatever is read of that value runs in memory.</summary>
        protected override Expression VisitMember(MemberExpression node)
        {
            if (node.Expression is not { } from)
            {
                return node;
            }

            if (LookupReadForItsId(node, paths) is { } lookup)
            {
                if (!NavigationIds.Contains(lookup))
                {
                    NavigationIds.Add(lookup);
                }

                return node;
            }

            if (paths.ToOne(from) is { } path)
            {
                ReadValue(path, node.Member.Name);
                VisitPartly(from);
                return node;
            }

            if (paths.FollowedFromUnknown(node) is { } relationship)
            {
                throw new NotSupportedException(
                    $"The projection reads '{relationship}' of '{SelectorCode.Of(from)}'. The library cannot tell by which navigation that comes from the query, so it does not know what to " +
                    $"fetch. Read '{relationship.Navigation.Name}' where the navigation is named, as in Select(x => x.Items.Select(i => i.{relationship.Navigation.Name})), " +
                    "or Include it, and make the projection in memory once the query has run.");
            }

            // Of a collection itself only something like its Count is read.
            if (paths.To(from) is not null)
            {
                VisitPartly(from);
                return node;
            }

            return base.VisitMember(node);
        }

        protected override Expression VisitMethodCall(MethodCallExpression node)
        {
            if (QueriesInSelect.RefusalOf(node) is { } inner)
            {
                throw new NotSupportedException(inner);
            }

            if (_compared.RefusalOf(node) is { } reason)
            {
                throw new NotSupportedException(reason);
            }

            // What gives something else than Entities, such as Count, has read what its lambda does. A method of the application's may read anything of them,
            // and so may whoever is given a result that holds them.
            VisitSources(node, areUsedWhole: !SelectorPaths.IsOperator(node.Method) || paths.MayHoldEntities(node.Type) || !paths.TellsWhatIsRead(node));
            foreach (var lambda in SelectorPaths.LambdasOf(node))
            {
                Visit(lambda);
            }

            return node;
        }

        /// <summary>An operator that passes on Entities of its source, or yields those that its lambda goes on to, such as <c>Where</c> and <c>Select</c>.</summary>
        private void VisitOperator(MethodCallExpression call)
        {
            VisitSources(call, areUsedWhole: !paths.TellsWhatIsRead(call));
            foreach (var lambda in SelectorPaths.LambdasOf(call))
            {
                if (SelectorPaths.Projects(call))
                {
                    VisitPartly(lambda.Body);
                }
                else
                {
                    Visit(lambda);
                }
            }
        }

        private void VisitSources(MethodCallExpression call, bool areUsedWhole)
        {
            foreach (var source in SelectorPaths.SourcesOf(call))
            {
                if (paths.ReadUnseen(call, source) is { } entity)
                {
                    throw new NotSupportedException(
                        $"The projection gives '{call.Method.Name}' an expression that is made from the item, '{SelectorCode.Of(source)}'. That is not there before the query runs, so " +
                        $"the library cannot tell what it reads of '{entity.Name}', nor what to fetch. Write the lambda itself there, or make the projection in memory once the query has run.");
                }

                if (areUsedWhole || paths.To(source) is null)
                {
                    Visit(source);
                }
                else
                {
                    VisitPartly(source);
                }
            }
        }

        /// <summary>The parameters of a lambda are no use of what they stand for.</summary>
        protected override Expression VisitLambda<T>(Expression<T> node)
        {
            Visit(node.Body);
            return node;
        }

        protected override Expression VisitBinary(BinaryExpression node)
        {
            if (_compared.RefusalOf(node) is { } reason)
            {
                throw new NotSupportedException(reason);
            }

            // r.Customer == null only needs to know whether there is one, and p.Topics == null whether there are any.
            if (ComparedWithNull(node) is { } other && paths.To(other) is not null)
            {
                VisitPartly(other);
                return node;
            }

            return base.VisitBinary(node);
        }

        /// <summary>What an <c>==</c> or <c>!=</c> compares with <c>null</c>; <c>null</c> for any other operation.</summary>
        private static Expression? ComparedWithNull(BinaryExpression node)
        {
            if (node.NodeType is not (ExpressionType.Equal or ExpressionType.NotEqual))
            {
                return null;
            }

            if (IsNull(node.Right))
            {
                return node.Left;
            }

            return IsNull(node.Left) ? node.Right : null;
        }

        private static bool IsNull(Expression expression) =>
            expression is ConstantExpression { Value: null }
            || expression is UnaryExpression { NodeType: ExpressionType.Convert, Operand: ConstantExpression { Value: null } };

        /// <summary>
        /// Records a read of a value of the Entity at the end of a path. Of an item of a collection it may be one that no query can fetch, such as a
        /// property that works something out from the others, which takes them all.
        /// </summary>
        private void ReadValue(IReadOnlyList<Relationship> path, string property)
        {
            var read = ReadBy(path);
            if (read.TryRead(property))
            {
                return;
            }

            if (path is not [.., MultiLookupRelationship])
            {
                var entity = paths.EntityAt(path);
                throw new NotSupportedException(
                    $"The projection reads '{entity.Name}.{property}', which is not mapped to a column of List {entity.List}, " +
                    "so SharePoint cannot fetch it. Project mapped properties and navigations only.");
            }

            read.IsWhole = true;
        }
    }
}
