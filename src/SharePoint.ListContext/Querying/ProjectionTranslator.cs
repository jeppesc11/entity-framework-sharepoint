using System.Diagnostics.CodeAnalysis;
using System.Linq.Expressions;
using System.Reflection;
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
internal static class ProjectionTranslator
{
    public static LogicalQuery Translate(LogicalQuery source, LambdaExpression selector)
    {
        var paths = new SelectorPaths(source.Root, selector.Parameters[0]);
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
        var body = new NullNavigations(paths, usage, ids, unfilled).Visit(selector.Body);
        return source with
        {
            Selection = usage.Own.Selection with { NavigationIds = usage.NavigationIds },
            Includes = usage.Own.Includes,
            Projection = Expression.Lambda(body, selector.Parameters[0], ids, unfilled),
        };
    }

    /// <summary>The lookup that a member reads the id through, as <c>r.Customer.Id</c> does; <c>null</c> for any other, or if it is not of the query's Entity.</summary>
    private static SingleLookupRelationship? LookupReadForItsId(MemberExpression node, SelectorPaths paths) =>
        node.Expression is { } navigation && paths.ToOne(navigation) is [SingleLookupRelationship lookup] && node.Member.Name == lookup.Referenced.IdProperty.Name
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
                    VisitPartly(from);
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
                    $"The projection reads '{relationship}' of '{from}'. The library cannot tell by which navigation that comes from the query, so it does not know what to " +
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
            paths.Enter(node);

            // What gives something else than Entities, such as Count, has read what its lambda does. A method of the application's may read anything of them,
            // and so may whoever is given a result that holds them.
            VisitSources(node, areUsedWhole: node.Method.DeclaringType != typeof(Enumerable) || paths.MayHoldEntities(node.Type) || !paths.TellsWhatIsRead(node));
            foreach (var lambda in node.Arguments.OfType<LambdaExpression>())
            {
                Visit(lambda);
            }

            return node;
        }

        /// <summary>An operator that passes on Entities of its source, or yields those that its lambda goes on to, such as <c>Where</c> and <c>Select</c>.</summary>
        private void VisitOperator(MethodCallExpression call)
        {
            paths.Enter(call);
            VisitSources(call, areUsedWhole: !paths.TellsWhatIsRead(call));
            foreach (var lambda in call.Arguments.OfType<LambdaExpression>())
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
            // r.Customer == null only needs to know whether there is one.
            if (ComparedWithNull(node) is { } other && paths.ToOne(other) is not null)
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

    /// <summary>
    /// Makes a member read through a navigation yield <c>null</c> where the navigation is <c>null</c>, as a LEFT join
    /// does, so <c>r.Customer.Title</c> is <c>null</c> for an item that references no customer. A collection read that way is empty. A value
    /// that cannot be <c>null</c> fails with a message saying how to project it. An id that a lookup holds is read as such, and a navigation
    /// that is not filled is followed where the run has noted what it leads to. A part of a value in one of the library's own types, as in
    /// <c>p.Link.Url</c>, is read as through a navigation, since an empty column has no such value.
    /// </summary>
    /// <param name="paths">Tells the expressions that yield Entities.</param>
    /// <param name="usage">What the selector reads.</param>
    /// <param name="lookupIds">The parameter that gives the ids of the lookups whose id is read through their navigation, in the same order.</param>
    /// <param name="unfilled">The parameter that gives the <see cref="UnfilledNavigations"/> of the run.</param>
    private sealed class NullNavigations(SelectorPaths paths, Usage usage, ParameterExpression lookupIds, ParameterExpression unfilled) : ExpressionVisitor
    {
        private static readonly ConstructorInfo InvalidOperation = typeof(InvalidOperationException).GetConstructor([typeof(string)])!;

        private static readonly PropertyInfo LookupId = typeof(IReadOnlyList<int?>).GetProperty("Item")!;

        protected override Expression VisitMember(MemberExpression node)
        {
            if (LookupIdOf(node) is { } id)
            {
                return Expression.Coalesce(id, CannotBeNull(node));
            }

            return HolderOf(node) is { } holder
                ? IfThere(Visit(holder), Without(node), there => Read(there, node))
                : Read(Visit(node.Expression), node);
        }

        /// <summary>A member of a navigation converted to a nullable type, e.g. <c>(int?)r.Ledger.Number</c>, is <c>null</c> where the navigation is.</summary>
        protected override Expression VisitUnary(UnaryExpression node)
        {
            if (node.NodeType is not (ExpressionType.Convert or ExpressionType.ConvertChecked)
                || !PropertyTypes.CanBeNull(node.Type)
                || node.Operand is not MemberExpression member
                || HolderOf(member) is not { } holder)
            {
                return base.VisitUnary(node);
            }

            return LookupIdOf(member) is { } id
                ? node.Update(id)
                : IfThere(Visit(holder), Expression.Default(node.Type), there => node.Update(Read(there, member)));
        }

        /// <summary>Reads a member.</summary>
        /// <param name="from">What it is read of, as rewritten; <c>null</c> for a static one.</param>
        /// <param name="node">The member, as the selector has it.</param>
        private Expression Read(Expression? from, MemberExpression node)
        {
            var member = Expression.MakeMemberAccess(from, node.Member);
            if (from is null || UnfilledOf(node) is not { } navigation)
            {
                return member;
            }

            var followed = Expression.Call(unfilled, nameof(UnfilledNavigations.Follow), null, from, Expression.Constant(navigation, typeof(Relationship)), member);
            return Expression.Convert(followed, node.Type);
        }

        /// <summary>The navigation that a member of an Entity is, if it is not filled; <c>null</c> for one that is, and for any other member.</summary>
        private Relationship? UnfilledOf(MemberExpression node) =>
            paths.To(node) is [.., var navigation] path && usage.Own.Find(path.SkipLast(1)) is { } from && !from.IsFilled(navigation) ? navigation : null;

        /// <summary>
        /// What a member is read of, if it may not be there: an Entity that a navigation leads to, or an operator such as <c>FirstOrDefault</c> looks
        /// for, or a column's value; <c>null</c> for a parameter, and for any other expression.
        /// </summary>
        private Expression? HolderOf(MemberExpression node) =>
            node.Expression is { } holder and not ParameterExpression && (paths.ToOne(holder) is not null || IsColumnsValue(holder)) ? holder : null;

        /// <summary>Whether an expression is what an Entity of the query holds for a column in one of the library's own types.</summary>
        private bool IsColumnsValue(Expression expression) =>
            expression is MemberExpression { Expression: { } entity } && OwnValueType.Of(expression.Type) is { IsSeveral: false } && paths.ToOne(entity) is not null;

        /// <summary>The id that a lookup holds, or <c>null</c>, for a member that reads it through its navigation; <c>null</c> for any other.</summary>
        private IndexExpression? LookupIdOf(MemberExpression node) =>
            LookupReadForItsId(node, paths) is { } lookup
                ? Expression.Property(lookupIds, LookupId, Expression.Constant(usage.NavigationIds.IndexOf(lookup)))
                : null;

        /// <summary>What a member is where that which it is read of is not there.</summary>
        private Expression Without(MemberExpression node)
        {
            if (paths.To(node) is [.., MultiLookupRelationship several])
            {
                return Expression.Convert(Expression.New(typeof(List<>).MakeGenericType(several.Referenced.ClrType)), node.Type);
            }

            return PropertyTypes.CanBeNull(node.Type) ? Expression.Default(node.Type) : CannotBeNull(node);
        }

        private UnaryExpression CannotBeNull(MemberExpression node) =>
            Expression.Throw(
                Expression.New(InvalidOperation, Expression.Constant(
                    $"The projection reads '{node}' of type {node.Type.Name}, but '{node.Expression}' is null for an item " +
                    $"{(IsColumnsValue(node.Expression!) ? "whose column is empty" : "that references nothing")}. " +
                    $"Project it as a nullable value, e.g. ({node.Type.Name}?){node}, " +
                    $"or check '{node.Expression}' for null.")),
                node.Type);

        /// <summary>Reads something of an Entity if it is there. What yields it runs once.</summary>
        private static BlockExpression IfThere(Expression entity, Expression without, Func<Expression, Expression> read)
        {
            var there = Expression.Variable(entity.Type);
            return Expression.Block(
                [there],
                Expression.Assign(there, entity),
                Expression.Condition(Expression.ReferenceEqual(there, Expression.Constant(null, entity.Type)), without, read(there)));
        }
    }
}
