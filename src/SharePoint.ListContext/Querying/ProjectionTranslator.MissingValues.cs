using System.Diagnostics.CodeAnalysis;
using System.Linq.Expressions;
using System.Reflection;
using System.Runtime.CompilerServices;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

internal static partial class ProjectionTranslator
{
    /// <summary>
    /// Has a selector find nothing in what is not there, as Entity Framework does: each <c>.</c> on something of the query works as <c>?.</c> would, which C# does
    /// not allow in an expression. So an empty column, and an item that a navigation or an operator does not find, make <c>null</c> of what can be
    /// <c>null</c>, no items of a collection navigation, and <c>false</c> of a condition. A yes/no value that is itself a condition is not met then, nor is its
    /// opposite, as in a filter. Any other value fails with a message that says how to project it.
    /// </summary>
    /// <remarks>
    /// <para>
    /// While the selector is rewritten, a value that cannot be <c>null</c> but may be missing has the nullable type instead: <c>o.Stage.Length</c> becomes an
    /// <c>int?</c>. What the overrides return may be such a value, and <see cref="Visit"/> asks for one that is there. What is made of a missing value is missing
    /// too, until something takes the <c>null</c>, as <c>(int?)</c> does.
    /// </para>
    /// <para>
    /// Only what comes from the query is missing. A variable of the application's that is <c>null</c>, or what its methods return, is an error of its own.
    /// </para>
    /// <para>
    /// An id that a lookup holds is read as such, and a navigation that is not filled is followed where the run has noted what it leads to.
    /// </para>
    /// </remarks>
    /// <param name="paths">Tells the expressions that yield Entities.</param>
    /// <param name="usage">What the selector reads.</param>
    /// <param name="item">The selector's own parameter, which always is an item.</param>
    /// <param name="lookupIds">The parameter that gives the ids of the lookups whose id is read through their navigation, in the same order.</param>
    /// <param name="unfilled">The parameter that gives the <see cref="UnfilledNavigations"/> of the run.</param>
    /// <param name="sites">The parameter that gives the Site an Entity's List is on, for a message.</param>
    private sealed class MissingValues(
        SelectorPaths paths,
        Usage usage,
        ParameterExpression item,
        ParameterExpression lookupIds,
        ParameterExpression unfilled,
        ParameterExpression sites) : ExpressionVisitor
    {
        private static readonly PropertyInfo LookupId = typeof(IReadOnlyList<int?>).GetProperty("Item")!;

        private static readonly MethodInfo ErrorMethod = typeof(MissingValues).GetMethod(nameof(Error), BindingFlags.NonPublic | BindingFlags.Static)!;

        /// <summary>The parameters of the lambdas that a method of the application's gets as they are written.</summary>
        private readonly HashSet<ParameterExpression> _asWritten = [];

        /// <summary>An expression as the selector has it, of the same type. If its value is missing and cannot be <c>null</c>, the selector fails.</summary>
        [return: NotNullIfNotNull(nameof(node))]
        public override Expression? Visit(Expression? node) => node is null ? null : Found(node, base.Visit(node), takenBy: null);

        protected override Expression VisitMember(MemberExpression node)
        {
            if (LookupIdOf(node) is { } id)
            {
                return id;
            }

            if (node.Expression is not { } from)
            {
                return node;
            }

            // Of a value that can be null, HasValue tells just that.
            if (Nullable.GetUnderlyingType(from.Type) is not null)
            {
                return node.Member.Name == nameof(Nullable<int>.Value) && IsOfQuery(from) ? Visit(from) : base.VisitMember(node);
            }

            return IfThere([Source(from)], node.Type, there => Read(there[0], node), NoItemsOf(node));
        }

        protected override Expression VisitUnary(UnaryExpression node)
        {
            if (node.NodeType == ExpressionType.Quote)
            {
                return base.VisitUnary(node);
            }

            var operand = node.NodeType == ExpressionType.ArrayLength ? Source(node.Operand) : Operand(node.Operand);
            return IfThere(
                [IsReadAsValue(node) ? operand with { MayBeMissing = true } : operand],
                node.Type,
                there => Expression.MakeUnary(node.NodeType, there[0], node.Type, node.Method));
        }

        protected override Expression VisitBinary(BinaryExpression node)
        {
            var (left, right) = (node.NodeType == ExpressionType.ArrayIndex ? Source(node.Left) : Operand(node.Left), Operand(node.Right));
            if (!left.MayBeMissing && !right.MayBeMissing)
            {
                return node.Update(left.Value, node.Conversion, right.Value);
            }

            switch (node.NodeType)
            {
                // The right side counts only if the left one is null, which C# may have converted if not.
                case ExpressionType.Coalesce:
                    var known = Expression.Variable(left.Value.Type);
                    return Expression.Block(
                        [known],
                        Expression.Assign(known, left.Value),
                        Expression.Condition(IsNull(known), right.Value, OrNull(node.Update(known, node.Conversion, Expression.Default(node.Right.Type)))));

                // The right side counts only if the left one does not decide.
                case ExpressionType.AndAlso or ExpressionType.OrElse when node.Method is null:
                    return IfThere([left], node.Type, there => node.NodeType == ExpressionType.AndAlso
                        ? Expression.Condition(there[0], OrNull(right.Value), OrNull(Expression.Constant(false)))
                        : Expression.Condition(there[0], OrNull(Expression.Constant(true)), OrNull(right.Value)));

                // As C# compares values that can be null: one that is missing equals only another that is, and is neither less nor more than any.
                case var comparison when IsComparison(comparison) && node.Left.Type == node.Right.Type:
                    return Expression.MakeBinary(comparison, OrNull(left.Value), OrNull(right.Value), liftToNull: false, node.Method);

                default:
                    return IfThere([left, right], node.Type, there => node.Update(there[0], node.Conversion, there[1]));
            }
        }

        protected override Expression VisitConditional(ConditionalExpression node)
        {
            var (test, one, other) = (Condition(node.Test, isNegated: false), Operand(node.IfTrue), Operand(node.IfFalse));
            return one.MayBeMissing || other.MayBeMissing
                ? Expression.Condition(test, OrNull(one.Value), OrNull(other.Value))
                : node.Update(test, one.Value, other.Value);
        }

        /// <summary>
        /// A condition, or its opposite, that is always met or not. The <c>!</c> is taken to its parts, as <see cref="PredicateTranslator"/> does: a yes/no value that
        /// is missing meets neither.
        /// </summary>
        private Expression Condition(Expression node, bool isNegated)
        {
            switch (node)
            {
                case UnaryExpression { NodeType: ExpressionType.Not, Method: null } not:
                    return Condition(not.Operand, !isNegated);
                case BinaryExpression { NodeType: ExpressionType.AndAlso or ExpressionType.OrElse, Method: null } both:
                    var isAnd = both.NodeType == ExpressionType.AndAlso != isNegated;
                    return Expression.MakeBinary(isAnd ? ExpressionType.AndAlso : ExpressionType.OrElse, Condition(both.Left, isNegated), Condition(both.Right, isNegated));
            }

            var met = base.Visit(node);
            return IsMissable(node, met) ? Expression.Equal(met, Expression.Constant(!isNegated, typeof(bool?))) : isNegated ? Expression.Not(met) : met;
        }

        /// <summary>A lambda by which a method of .NET's chooses items.</summary>
        private Expression ConditionIn(Expression argument, LambdaExpression condition)
        {
            var met = Expression.Lambda(condition.Type, Condition(condition.Body, isNegated: false), condition.Parameters);
            return argument.NodeType == ExpressionType.Quote ? Expression.Quote(met) : met;
        }

        /// <summary>
        /// A method is not called on something that is missing, and one of .NET's not with a value that is either, or with a <c>null</c> of the query that it
        /// does not take. LINQ's operators read as methods of their source, and count as such. Every other static method is called, and so are the
        /// application's own: with <c>null</c> where they take it. The selector fails where one of .NET's does not, which would name neither the item nor the column.
        /// </summary>
        protected override Expression VisitMethodCall(MethodCallExpression node)
        {
            var isOperator = SelectorPaths.IsOperator(node.Method) || node.Method.DeclaringType == typeof(MemoryExtensions);
            var needsAll = isOperator || (node.Object is not null && IsOfDotNet(node.Method));
            if (!needsAll)
            {
                // Such a method may run a quoted lambda, or read a name from it, as SortedBy(o => o.Title) does. It has to be rewritten only to follow what is not filled.
                _asWritten.UnionWith(node.Arguments.Where(argument => argument.NodeType == ExpressionType.Quote && !UnfilledFinder.IsIn(argument, this))
                    .SelectMany(argument => SelectorPaths.LambdaIn(argument)!.Parameters));
            }

            var arguments = node.Arguments
                .Select((argument, i) => argument switch
                {
                    _ when isOperator && i == 0 => Source(argument),
                    _ when IsOfDotNet(node.Method) && SelectorPaths.LambdaIn(argument) is { } condition && TakesCondition(node.Method, i) =>
                        new Part(ConditionIn(argument, condition), MayBeMissing: false),
                    _ when isOperator && i == 1 && node.Method.Name == nameof(Enumerable.SelectMany) => new Part(OrNone(argument, node.Method), MayBeMissing: false),
                    _ when needsAll && IsOfQuery(argument) && TakesNoNull(node.Method, i) => Source(argument),
                    _ when needsAll => Operand(argument),
                    _ when IsOfDotNet(node.Method) && PropertyTypes.CanBeNull(argument.Type) && IsOfQuery(argument) && TakesNoNull(node.Method, i) =>
                        new Part(OrError(argument, base.Visit(argument), takenBy: node), MayBeMissing: false),
                    _ => new Part(Found(argument, base.Visit(argument), takenBy: node), MayBeMissing: false),
                });
            var condition = node.Type == typeof(bool) ? Expression.Constant(false) : null;

            return node.Object is { } on
                ? IfThere([Source(on), .. arguments], node.Type, there => node.Update(there[0], there.Skip(1)), condition)
                : IfThere([.. arguments], node.Type, there => node.Update(null, there), condition);
        }

        /// <summary>
        /// Whether .NET says that a parameter takes no <c>null</c>, as a text's <c>Contains</c> does and its <c>CompareTo</c> does not. Only the definition of a
        /// generic type tells that a <c>List</c> takes one and a <c>Dictionary</c> none for a key, and the interfaces of a dictionary do not tell even that. An item that a
        /// generic method looks for may be <c>null</c>, though a span's <c>Contains</c> says otherwise.
        /// </summary>
        private static bool TakesNoNull(MethodInfo method, int parameter)
        {
            var definition = DefinitionOf(method);
            var taken = definition.GetParameters()[parameter];
            return IsKeyOfDictionary(definition, taken.ParameterType)
                || (!taken.ParameterType.IsGenericMethodParameter && new NullabilityInfoContext().Create(taken).WriteState == NullabilityState.NotNull);
        }

        /// <summary>Whether a method takes a lambda that always gives a <c>bool</c>, as <c>Where</c> does, and not one of any value, as <c>Select</c> and <c>OrderBy</c> do.</summary>
        private static bool TakesCondition(MethodInfo method, int parameter)
        {
            var type = DefinitionOf(method).GetParameters()[parameter].ParameterType;
            var taken = type.IsAssignableTo(typeof(LambdaExpression)) ? type.GetGenericArguments()[0] : type;
            return taken.GetMethod(nameof(Action.Invoke))?.ReturnType == typeof(bool);
        }

        /// <summary>A method as its class has it, whatever it is used for.</summary>
        private static MethodInfo DefinitionOf(MethodInfo method)
        {
            var type = method.DeclaringType!;
            return (MethodInfo)(type.IsGenericType ? type.GetGenericTypeDefinition() : type).GetMemberWithSameMetadataDefinitionAs(method);
        }

        /// <summary>Whether a type is that of the keys of a dictionary, which a method is of or is given.</summary>
        private static bool IsKeyOfDictionary(MethodInfo definition, Type type) =>
            type.IsGenericParameter
            && definition.GetParameters().Select(parameter => parameter.ParameterType).Prepend(definition.DeclaringType!)
                .SelectMany(one => one.GetInterfaces().Prepend(one))
                .Any(one => one.IsGenericType
                    && (one.GetGenericTypeDefinition() == typeof(IReadOnlyDictionary<,>) || one.GetGenericTypeDefinition() == typeof(IDictionary<,>))
                    && one.GetGenericArguments()[0] == type);

        /// <summary>The lambda of a <c>SelectMany</c> that gives several for each item: none for an empty column of several values, which is read as <c>null</c>.</summary>
        private Expression OrNone(Expression argument, MethodInfo selectMany)
        {
            if (SelectorPaths.LambdaIn(argument) is not { } several || !IsOfQuery(several.Body))
            {
                return Visit(argument);
            }

            var parameter = selectMany.GetParameters()[1].ParameterType;
            var type = argument.NodeType == ExpressionType.Quote ? parameter.GenericTypeArguments[0] : parameter;
            var items = type.GetMethod(nameof(Action.Invoke))!.ReturnType;
            var none = Expression.Call(typeof(Enumerable), nameof(Enumerable.Empty), items.GenericTypeArguments);
            var orNone = Expression.Lambda(type, Expression.Coalesce(Expression.Convert(Visit(several.Body), items), none), several.Parameters);
            return argument.NodeType == ExpressionType.Quote ? Expression.Quote(orNone) : orNone;
        }

        /// <summary>Part of an expression, as rewritten.</summary>
        /// <param name="Value">The part, which is of a nullable type where the selector's is not if its value may be missing.</param>
        /// <param name="MayBeMissing">Whether what is made of it is missing where this is <c>null</c>.</param>
        private sealed record Part(Expression Value, bool MayBeMissing);

        /// <summary>A part that takes a <c>null</c> as it is, if its type can hold one.</summary>
        private Part Operand(Expression node)
        {
            var value = base.Visit(node);
            return new(value, IsMissable(node, value));
        }

        /// <summary>A part that something is read of or called on. An <c>int?</c> and its like answer that themselves, as <c>HasValue</c> does.</summary>
        private Part Source(Expression node)
        {
            var operand = Operand(node);
            return operand with { MayBeMissing = operand.MayBeMissing || (!node.Type.IsValueType && node != item && IsOfQuery(node)) };
        }

        /// <summary>Whether a part got a nullable type that the selector's does not have.</summary>
        private static bool IsMissable(Expression node, Expression rewritten) => !PropertyTypes.CanBeNull(node.Type) && Nullable.GetUnderlyingType(rewritten.Type) is not null;

        /// <summary>Makes something of parts if all are there. What yields those that may not be runs once.</summary>
        /// <param name="parts">The parts.</param>
        /// <param name="type">The type of what is made.</param>
        /// <param name="make">Makes it, of parts that have the types they have in the selector.</param>
        /// <param name="without">What there is if a part is missing; <c>null</c> for a <c>null</c> of the type, or of the nullable one.</param>
        private static Expression IfThere(IReadOnlyList<Part> parts, Type type, Func<IReadOnlyList<Expression>, Expression> make, Expression? without = null)
        {
            var known = parts.Select(part => part.MayBeMissing ? Expression.Variable(part.Value.Type) : null).ToList();
            if (!known.Exists(value => value is not null))
            {
                return make([.. parts.Select(part => part.Value)]);
            }

            without ??= Expression.Default(NullableOf(type));
            var made = make([.. parts.Zip(known, (part, value) => value is null ? part.Value : ValueOf(value))]);
            return Expression.Block(
                known.OfType<ParameterExpression>(),
                [
                    .. parts.Zip(known).Where(one => one.Second is not null).Select(one => Expression.Assign(one.Second!, one.First.Value)),
                    Expression.Condition(
                        known.OfType<ParameterExpression>().Select(IsNull).Aggregate(Expression.OrElse),
                        without,
                        made.Type == without.Type ? made : Expression.Convert(made, without.Type)),
                ]);
        }

        private static Expression IsNull(ParameterExpression value) =>
            value.Type.IsValueType ? Expression.Not(Expression.Property(value, nameof(Nullable<int>.HasValue))) : Expression.ReferenceEqual(value, Expression.Constant(null));

        private static Expression ValueOf(ParameterExpression value) => value.Type.IsValueType ? Expression.Property(value, nameof(Nullable<int>.Value)) : value;

        private static Type NullableOf(Type type) => PropertyTypes.CanBeNull(type) ? type : typeof(Nullable<>).MakeGenericType(type);

        private static Expression OrNull(Expression value) => PropertyTypes.CanBeNull(value.Type) ? value : Expression.Convert(value, NullableOf(value.Type));

        private static bool IsComparison(ExpressionType type) =>
            type is ExpressionType.Equal or ExpressionType.NotEqual
                or ExpressionType.LessThan or ExpressionType.LessThanOrEqual or ExpressionType.GreaterThan or ExpressionType.GreaterThanOrEqual;

        /// <summary>
        /// Whether a conversion reads the value of something that can be <c>null</c>, as <c>(int)o.Count</c> does, which is <c>o.Count.Value</c>. An operator of the
        /// application's that takes a <c>null</c> gets it.
        /// </summary>
        private bool IsReadAsValue(UnaryExpression node) =>
            node.NodeType is ExpressionType.Convert or ExpressionType.ConvertChecked
            && !PropertyTypes.CanBeNull(node.Type)
            && PropertyTypes.CanBeNull(node.Operand.Type)
            && (node.Method is null || node.Method.GetParameters()[0].ParameterType == Nullable.GetUnderlyingType(node.Operand.Type))
            && IsOfQuery(node.Operand);

        /// <summary>
        /// Whether what an expression yields comes from the query, so that it is <c>null</c> only where a column is empty or an item is not found. What a method of the
        /// application's returns does not, whatever it was given.
        /// </summary>
        private bool IsOfQuery(Expression node) =>
            node switch
            {
                ParameterExpression one => paths.IsOfQuery(one) && !_asWritten.Contains(one),
                MemberExpression { Expression: { } from } => IsOfQuery(from),
                UnaryExpression unary => IsOfQuery(unary.Operand),
                BinaryExpression { NodeType: ExpressionType.ArrayIndex } element => IsOfQuery(element.Left),
                BinaryExpression binary => IsOfQuery(binary.Left) || IsOfQuery(binary.Right),
                ConditionalExpression either => IsOfQuery(either.IfTrue) || IsOfQuery(either.IfFalse),
                NewArrayExpression array => array.Expressions.Any(IsOfQuery),
                NewExpression made => made.Arguments.Any(IsOfQuery),
                MemberInitExpression made => IsOfQuery(made.NewExpression) || made.Bindings.OfType<MemberAssignment>().Any(binding => IsOfQuery(binding.Expression)),
                ListInitExpression made => made.Initializers.SelectMany(initializer => initializer.Arguments).Any(IsOfQuery),
                MethodCallExpression call when IsOfDotNet(call.Method) =>
                    call.Object is { } on
                        ? IsOfQuery(on)
                        : SelectorPaths.SourcesOf(call).Any(IsOfQuery)
                            || (SelectorPaths.Projects(call) && SelectorPaths.LambdasOf(call).Any(lambda => IsOfQuery(lambda.Body))),
                _ => false,
            };

        private static bool IsOfDotNet(MethodInfo method) =>
            method.DeclaringType?.Namespace is { } name && (name == nameof(System) || name.StartsWith("System.", StringComparison.Ordinal));

        /// <summary>Reads a member.</summary>
        /// <param name="from">What it is read of, as rewritten.</param>
        /// <param name="node">The member, as the selector has it.</param>
        private Expression Read(Expression from, MemberExpression node)
        {
            var member = Expression.MakeMemberAccess(from, node.Member);
            if (UnfilledOf(node) is not { } navigation)
            {
                return member;
            }

            var followed = Expression.Call(unfilled, nameof(UnfilledNavigations.Follow), null, from, Expression.Constant(navigation, typeof(Relationship)), member);
            return Expression.Convert(followed, node.Type);
        }

        /// <summary>The navigation that a member of an Entity is, if it is not filled; <c>null</c> for one that is, and for any other member.</summary>
        private Relationship? UnfilledOf(MemberExpression node) =>
            paths.To(node) is [.., var navigation] path && usage.Own.Find(path.SkipLast(1)) is { } from && !from.IsFilled(navigation) ? navigation : null;

        /// <summary>Finds a navigation that is not filled.</summary>
        private sealed class UnfilledFinder(MissingValues values) : ExpressionVisitor
        {
            private bool _isFound;

            public static bool IsIn(Expression node, MissingValues values)
            {
                var finder = new UnfilledFinder(values);
                finder.Visit(node);
                return finder._isFound;
            }

            protected override Expression VisitMember(MemberExpression node)
            {
                _isFound |= values.UnfilledOf(node) is not null;
                return base.VisitMember(node);
            }
        }

        /// <summary>The id that a lookup holds, or <c>null</c>, for a member that reads it through its navigation; <c>null</c> for any other.</summary>
        private IndexExpression? LookupIdOf(MemberExpression node) =>
            LookupReadForItsId(node, paths) is { } lookup
                ? Expression.Property(lookupIds, LookupId, Expression.Constant(usage.NavigationIds.IndexOf(lookup)))
                : null;

        /// <summary>What a collection navigation of an Entity that is not there holds; <c>null</c> for any other member.</summary>
        private UnaryExpression? NoItemsOf(MemberExpression node) =>
            paths.To(node) is [.., MultiLookupRelationship several]
                ? Expression.Convert(Expression.New(typeof(List<>).MakeGenericType(several.Referenced.ClrType)), node.Type)
                : null;

        /// <summary>A value of the type it has in the selector.</summary>
        /// <param name="node">The expression, as the selector has it.</param>
        /// <param name="rewritten">The expression, as rewritten.</param>
        /// <param name="takenBy">The method that takes it as an argument; <c>null</c> for any other use, for which it can be made nullable.</param>
        private Expression Found(Expression node, Expression rewritten, MethodCallExpression? takenBy) =>
            IsMissable(node, rewritten) ? OrError(node, rewritten, takenBy) : rewritten;

        /// <summary>A value, or an error that says what is empty and what to write instead.</summary>
        /// <param name="node">The expression, as the selector has it.</param>
        /// <param name="rewritten">The expression, as rewritten.</param>
        /// <param name="takenBy">The method that takes it as an argument; <c>null</c> for any other use, for which it can be made nullable.</param>
        private BinaryExpression OrError(Expression node, Expression rewritten, MethodCallExpression? takenBy)
        {
            // A conversion around it is mostly not even written, and what is missing is what it converts.
            var value = node;
            while (value is UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.ConvertChecked } converted)
            {
                value = converted.Operand;
            }

            var (shown, type) = (CastsInCode.Of(value), PropertyTypes.CodeOf(PropertyTypes.WithoutNull(value.Type)));
            var empty = (PropertyTypes.CanBeNull(node.Type) ? [node] : EmptyIn(node)).ToList();
            var names = empty.Select(CastsInCode.Of).Distinct().ToList();
            var isNull = string.Join(" || ", names.Select(name => $"{name} == null"));
            var instead = takenBy is null
                ? $"Project it as a value that can be null, as in ({type}?){shown}, or check '{names[0]}' for null."
                : $"'{InCode(takenBy)}' cannot take null for it. Say what to project then, as in {isNull} ? null : {NullableInCode(takenBy)}.";

            var items = ItemsNamedFor(empty[0]).ToList();
            return Expression.Coalesce(rewritten, Expression.Throw(
                Expression.Call(
                    ErrorMethod,
                    sites,
                    Expression.Constant(items.Select(paths.ToOne).Select(path => paths.EntityAt(path!)).ToArray()),
                    Expression.NewArrayInit(typeof(object), items),
                    Expression.Constant($"The projection reads '{shown}' of type {type}, but there is none for "),
                    Expression.Constant($", where {string.Join(" or ", names.Select(name => $"'{name}'"))} is null. {instead}")),
                node.Type));
        }

        /// <summary>A call as C# has it, where an expression does not say of which class a static method is.</summary>
        private static string InCode(MethodCallExpression call) =>
            call.Object is null && !call.Method.IsDefined(typeof(ExtensionAttribute)) ? $"{call.Method.DeclaringType?.Name}.{CastsInCode.Of(call)}" : CastsInCode.Of(call);

        private static string NullableInCode(MethodCallExpression call) =>
            PropertyTypes.CanBeNull(call.Type) ? InCode(call) : $"({PropertyTypes.CodeOf(call.Type)}?){InCode(call)}";

        /// <summary>Shows casts as C# has them. An expression shows one as <c>Convert(o.Count.Value, Decimal)</c>, which no developer wrote.</summary>
        private sealed class CastsInCode : ExpressionVisitor
        {
            public static string Of(Expression node) => new CastsInCode().Text(node);

            private string Text(Expression node) => ExpressionText.Of(Visit(node));

            /// <summary>An expression shows a parameter by its name, which may be anything.</summary>
            protected override Expression VisitUnary(UnaryExpression node)
            {
                if (node.NodeType is not (ExpressionType.Convert or ExpressionType.ConvertChecked))
                {
                    return base.VisitUnary(node);
                }

                var isNullable = Nullable.GetUnderlyingType(node.Type) is not null;
                return Expression.Parameter(node.Type, $"({PropertyTypes.CodeOf(PropertyTypes.WithoutNull(node.Type))}{(isNullable ? "?" : "")}){Text(node.Operand)}");
            }

            protected override Expression VisitMember(MemberExpression node) => node.Update(Enclosed(node.Expression));

            protected override Expression VisitMethodCall(MethodCallExpression node) => node.Update(Enclosed(node.Object), Visit(node.Arguments));

            /// <summary>What a <c>.</c> comes after.</summary>
            private Expression? Enclosed(Expression? node) =>
                node is UnaryExpression { NodeType: ExpressionType.Convert or ExpressionType.ConvertChecked } ? Expression.Parameter(node.Type, $"({Text(node)})") : Visit(node);
        }

        /// <summary>What may be <c>null</c> where the value of an expression is missing.</summary>
        private IEnumerable<Expression> EmptyIn(Expression node)
        {
            IEnumerable<Expression> parts = node switch
            {
                MemberExpression { Expression: { } from } => [from],
                UnaryExpression unary => [unary.Operand],
                BinaryExpression binary => [binary.Left, binary.Right],
                ConditionalExpression either => [either.IfTrue, either.IfFalse],
                MethodCallExpression call => SelectorPaths.SourcesOf(call),
                _ => [],
            };
            return parts.SelectMany(part => PropertyTypes.CanBeNull(part.Type) && part != item && IsOfQuery(part) ? [part] : EmptyIn(part));
        }

        /// <summary>The items to name in the error for something that is empty, by the parameters they are: the one it is read of, if that is there, and else the query's own.</summary>
        private IEnumerable<ParameterExpression> ItemsNamedFor(Expression empty)
        {
            Expression? from = empty;
            while (from is not (null or ParameterExpression))
            {
                from = from switch
                {
                    MemberExpression member => member.Expression,
                    UnaryExpression unary => unary.Operand,
                    BinaryExpression binary => binary.Left,
                    ConditionalExpression either => either.IfTrue,
                    MethodCallExpression call => SelectorPaths.SourcesOf(call).FirstOrDefault(),
                    _ => null,
                };
            }

            return from is ParameterExpression one && one != item && paths.ToOne(one) is not null ? [one, item] : [item];
        }

        /// <summary>The error for a value that is missing, which names the first of the items that is there.</summary>
        private static InvalidOperationException Error(Func<EntityModel, Uri> sites, EntityModel[] entities, object?[] items, string before, string after)
        {
            var named = Array.FindIndex(items, one => one is not null);
            var entity = entities[named];
            return new($"{before}item {entity.IdProperty.GetValue(items[named])} in List {entity.List} on Site {sites(entity)}{after}");
        }
    }
}
