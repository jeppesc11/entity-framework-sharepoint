using System.Collections.Immutable;
using System.Runtime.CompilerServices;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.FlowAnalysis;
using Microsoft.CodeAnalysis.Operations;

namespace SharePoint.Lists.Analyzers;

/// <summary>
/// Goes through the code of a function, by every way that it can take, and finds what is set on the items that it reads, and is not saved when it saves. Whatever gets an item, and is
/// not known here to do no harm, may register it. So nothing is said of that item.
/// </summary>
internal sealed class FunctionWalk
{
    private static readonly IReadOnlyList<Value> Nothing = [];

    private readonly LibraryTypes _library;
    private readonly Compilation _compilation;
    private readonly CancellationToken _cancellationToken;

    /// <summary>The changes that a save has come after.</summary>
    private readonly HashSet<Change> _saved = [];

    /// <summary>The items that something else has got, which may register them.</summary>
    private readonly HashSet<ItemsRead> _taken = [];

    /// <summary>The changes whose value was put on another object too, by the type of that. It may be registered in place of the item.</summary>
    private readonly HashSet<(Change Change, ITypeSymbol On)> _putOnOthers = [];

    /// <summary>The Entities that an Add, an Update or a Remove was called for.</summary>
    private readonly HashSet<ITypeSymbol> _registered = new(SymbolEqualityComparer.Default);

    /// <summary>The parts of expressions that the compiler keeps while it goes on with the others.</summary>
    private readonly Dictionary<CaptureId, IOperation> _parts = [];

    /// <summary>The variables that another function in this one uses too. It may do so at any time, so whatever they hold, it has got.</summary>
    private readonly ISet<ISymbol> _shared;

    /// <summary>The function, or the lambda in it, that the walk is in.</summary>
    private ControlFlowGraph _function;

    /// <summary>What the lambda is called with that the walk is in; <c>null</c> if it is in none.</summary>
    private Value.Items? _calledWith;

    /// <summary>Whether that lambda returns what it is called with.</summary>
    private bool _returnsIt;

    /// <summary>What may be so at the place that the walk has come to.</summary>
    private ImmutableHashSet<Fact> _known = ImmutableHashSet<Fact>.Empty;

    private FunctionWalk(ControlFlowGraph function, ISet<ISymbol> shared, LibraryTypes library, Compilation compilation, CancellationToken cancellationToken)
    {
        _function = function;
        _shared = shared;
        _library = library;
        _compilation = compilation;
        _cancellationToken = cancellationToken;
    }

    /// <summary>The changes that are not saved in a function.</summary>
    /// <param name="function">The function.</param>
    /// <param name="shared">The variables that more than one function uses.</param>
    /// <param name="library">The library's types.</param>
    /// <param name="compilation">The application.</param>
    /// <param name="cancellationToken">Stops the walk.</param>
    public static IReadOnlyList<Change> LostIn(
        ControlFlowGraph function, ISet<ISymbol> shared, LibraryTypes library, Compilation compilation, CancellationToken cancellationToken)
    {
        var walk = new FunctionWalk(function, shared, library, compilation, cancellationToken);
        ControlFlow.Follow(function, ImmutableHashSet<Fact>.Empty, walk.After, cancellationToken);
        return walk._saved.Where(change => !walk._taken.Contains(change.Items) && !walk.IsSavedByAnother(change)).ToList();
    }

    /// <summary>Whether another object with the same value may be registered: one that can be the item's Entity, or another that something is registered of. One that is only shown is neither.</summary>
    private bool IsSavedByAnother(Change change) =>
        _putOnOthers.Any(put => put.Change == change && (CanHold(put.On, change.Items.Entity) || _registered.Any(entity => CanHold(put.On, entity))));

    private ImmutableHashSet<Fact> After(ImmutableHashSet<Fact> known, IOperation operation)
    {
        _known = known;
        var values = ValueOf(operation);
        if (_calledWith is { } items && operation is not IExpressionStatementOperation)
        {
            // What a lambda returns goes to its caller. Only what it was called with is known to be in what that gives.
            Take(values.Where(value => value != items));
            _returnsIt |= values.Contains(items);
        }

        return _known;
    }

    /// <summary>What the value of an expression may be, with what the expression does noted.</summary>
    /// <exception cref="InsufficientExecutionStackException">The expression has a thousand parts, or more.</exception>
    private IReadOnlyList<Value> ValueOf(IOperation operation)
    {
        RuntimeHelpers.EnsureSufficientExecutionStack();
        return operation switch
        {
            IExpressionStatementOperation statement => ValueOf(statement.Operation),
            ILocalReferenceOperation reference => HeldBy(reference.Local),
            IParameterReferenceOperation reference => HeldBy(reference.Parameter),
            IFlowCaptureOperation capture => Keep(capture),
            IFlowCaptureReferenceOperation reference => _known.OfType<Fact.Keeps>().Where(fact => fact.Part.Equals(reference.Id)).Select(fact => fact.Value).ToList(),
            IConversionOperation { OperatorMethod: null } conversion => ValueOf(conversion.Operand),
            IConversionOperation { OperatorMethod: { } method } conversion when LibraryTypes.IsAnswer(method) => LookAt([conversion.Operand]),
            IAwaitOperation wait => ValueOf(wait.Operation),
            IArgumentOperation argument => ValueOf(argument.Value),
            ITranslatedQueryOperation query => ValueOf(query.Operation),
            IPropertyReferenceOperation reference => Property(reference),
            IArrayElementReferenceOperation element => Element(element, element.ArrayReference, element.Indices),
            IImplicitIndexerReferenceOperation element => Element(element, element.Instance, [element.Argument]),
            ISimpleAssignmentOperation assignment => Assign(assignment),
            ICompoundAssignmentOperation assignment => Set(assignment.Target, ValueOf(assignment.Value)),
            IIncrementOrDecrementOperation step => Set(step.Target, Nothing),
            IInvocationOperation call => _library.IsSave(call.TargetMethod) ? Save(call) : Call(call),
            IIsNullOperation check => LookAt([check.Operand]),
            IBinaryOperation { OperatorMethod: null } comparison => LookAt([comparison.LeftOperand, comparison.RightOperand]),
            IIsPatternOperation match => Match(match),
            _ => Take(operation.ChildOperations),
        };
    }

    private IReadOnlyList<Value> Keep(IFlowCaptureOperation capture)
    {
        _parts[capture.Id] = capture.Value;
        var values = ValueOf(capture.Value);
        _known = _known.Except(_known.OfType<Fact.Keeps>().Where(fact => fact.Part.Equals(capture.Id))).Union(values.Select(value => new Fact.Keeps(capture.Id, value)));
        return Nothing;
    }

    /// <summary>Looks at values without doing anything to them, and gives what was set of what they are made of.</summary>
    private IReadOnlyList<Value> LookAt(IEnumerable<IOperation> operations) => operations.SelectMany(ValueOf).OfType<Value.Changed>().ToList();

    /// <summary>Compares a value with a pattern, whose variables have it from then on.</summary>
    private IReadOnlyList<Value> Match(IIsPatternOperation match)
    {
        var values = ValueOf(match.Value);
        foreach (var variable in match.Pattern.DescendantsAndSelf().Select(VariableOf).OfType<ILocalSymbol>())
        {
            Hold(variable, values.Where(value => value is Value.Changed || (value is Value.Items items && CanHold(variable.Type, items.Read.Entity))).ToList());
        }

        return Nothing;
    }

    private static ISymbol? VariableOf(IOperation pattern) =>
        pattern switch
        {
            IDeclarationPatternOperation declaration => declaration.DeclaredSymbol,
            IRecursivePatternOperation properties => properties.DeclaredSymbol,
            IListPatternOperation list => list.DeclaredSymbol,
            _ => null,
        };

    private IReadOnlyList<Value> Property(IPropertyReferenceOperation reference)
    {
        if (ListOf(reference, reference.Instance) is { } list)
        {
            return [list];
        }

        // A property of .NET's is one of what holds the items, such as a list. Any other is one of an item.
        if (HoldingTypes.IsDotNet(reference.Property))
        {
            return Element(reference, reference.Instance, reference.Arguments);
        }

        Take(reference.Arguments);
        var of = reference.Instance is { } instance ? ValueOf(instance) : Nothing;
        var changes = _known.OfType<Fact.IsChanged>().Select(fact => fact.Change).Where(change => change.Property == reference.Property.Name).ToList();
        return of.OfType<Value.Changed>()
            .Concat(of.OfType<Value.Items>().SelectMany(items => changes.Where(change => change.Items == items.Read)).Select(change => new Value.Changed(change)))
            .ToList();
    }

    /// <summary>What an indexer, or another property, gives of something that holds items.</summary>
    private IReadOnlyList<Value> Element(IOperation element, IOperation? holder, IEnumerable<IOperation> indices)
    {
        Take(indices);
        return On(holder, value => value is Value.Items items && CanHold(element.Type, items.Read.Entity) ? items : null);
    }

    private IReadOnlyList<Value> Assign(ISimpleAssignmentOperation assignment)
    {
        var values = ValueOf(assignment.Value);
        if (Target(assignment.Target) is not ILocalReferenceOperation { Local: var variable } || (variable.IsRef && !assignment.IsRef))
        {
            return Set(assignment.Target, values);
        }

        Hold(variable, values);
        return values;
    }

    /// <summary>Sets something that is no variable, from where anything may get the values. If it is a column of an item, the item is changed.</summary>
    private IReadOnlyList<Value> Set(IOperation target, IReadOnlyList<Value> values)
    {
        Take(values);
        if (Target(target) is not IPropertyReferenceOperation { Instance: { } instance } reference)
        {
            LookAt([target]);
            return values;
        }

        LookAt(reference.Arguments);
        var items = ValueOf(instance).OfType<Value.Items>().ToList();
        if (instance.Type is { } type)
        {
            _putOnOthers.UnionWith(values.OfType<Value.Changed>()
                .Where(value => items.All(item => item.Read != value.Change.Items))
                .Select(value => (value.Change, type)));
        }

        if (_library.CanBeColumn(reference.Property))
        {
            _known = _known.Union(items
                .Where(item => HoldingTypes.HasProperty(item.Read.Entity, reference.Property, _compilation))
                .Select(item => new Fact.IsChanged(new Change(item.Read, reference.Property.Name, reference.Syntax))));
        }

        return values;
    }

    /// <summary>What is assigned to. The compiler keeps it as a part if it has to branch to find the value.</summary>
    private IOperation Target(IOperation target) =>
        target is IFlowCaptureReferenceOperation reference && _parts.TryGetValue(reference.Id, out var part) ? part : target;

    private void Hold(ISymbol variable, params IReadOnlyList<Value> values)
    {
        if (_shared.Contains(variable))
        {
            Take(values);
        }

        // If it held a List Context, that is another one now, and a save of it is none of what was read with the one before.
        _known = _known
            .Except(_known.Where(fact => fact switch
            {
                Fact.Holds holds => IsSame(holds.Variable, variable),
                Fact.IsChanged { Change.Items: var items } => IsSame(items.Context, variable),
                _ => false,
            }))
            .Union(values.Select(value => new Fact.Holds(variable, value)));
    }

    private IReadOnlyList<Value> HeldBy(ISymbol variable) =>
        _known.OfType<Fact.Holds>().Where(fact => IsSame(fact.Variable, variable)).Select(fact => fact.Value).ToList();

    private IReadOnlyList<Value> Save(IInvocationOperation call)
    {
        _saved.UnionWith(_known.OfType<Fact.IsChanged>().Select(fact => fact.Change).Where(change => IsSame(change.Items.Context, ContextIn(call.Instance))));
        return Nothing;
    }

    private IReadOnlyList<Value> Call(IInvocationOperation call)
    {
        if (ListOf(call, call.Instance) is { } list)
        {
            return [list];
        }

        if (LibraryTypes.IsAnswer(call.TargetMethod))
        {
            return LookAt(call.ChildOperations);
        }

        // An extension method is called on its first argument.
        var on = call.Instance ?? call.Arguments.FirstOrDefault(argument => argument.Parameter is { Ordinal: 0 });
        var others = call.Arguments.Where(argument => argument != on).ToList();
        var madeOf = Take(others);
        foreach (var variable in others.Where(argument => argument.Parameter is { RefKind: RefKind.Out }).Select(argument => VariableIn(argument.Value)).OfType<ILocalSymbol>())
        {
            Hold(variable);
        }

        var given = On(on, value => value switch
        {
            Value.Query when _library.IsQuery(call.TargetMethod.ReturnType) => value,
            Value.Query query when _library.IsOwn(call.TargetMethod) && call.TargetMethod.ReturnsVoid => Register(query),
            Value.Query query when _library.IsOwn(call.TargetMethod) && CanHold(call.Type, query.Entity) => new Value.Items(new ItemsRead(call.Syntax, query.Context, query.Entity)),
            Value.Items items when HoldingTypes.IsDotNet(call.TargetMethod) => CallOfDotNet(call, items, others),
            Value.Items items => Take(items),
            _ => null,
        });

        // What the library reads is what SharePoint has. Any other method may give what it got.
        return _library.IsOwn(call.TargetMethod) ? given : given.Concat(madeOf).ToList();
    }

    private Value? Register(Value.Query query)
    {
        _registered.Add(query.Entity);
        return null;
    }

    /// <summary>Calls a method of .NET's on something that holds items, such as a list. Its lambdas are called for them, and what it gives may have them.</summary>
    private Value? CallOfDotNet(IInvocationOperation call, Value.Items items, IReadOnlyList<IArgumentOperation> arguments)
    {
        var givesOthers = false;
        foreach (var argument in arguments)
        {
            if (argument.Value is IDelegateCreationOperation { Target: IFlowAnonymousFunctionOperation lambda })
            {
                // One that makes a new object of each item, as in a Select, has the method give those.
                givesOthers |= !Run(lambda, items) && CanHold(lambda.Symbol.ReturnType, items.Read.Entity);
            }
            else if (argument.Parameter is { RefKind: RefKind.Out } && VariableIn(argument.Value) is { } variable)
            {
                Hold(variable, CanHold(variable.Type, items.Read.Entity) ? [items] : Nothing);
            }
            else if (CanHold(argument.Parameter?.Type, items.Read.Entity))
            {
                // It may put them there, as CopyTo does, or be called with them, as any other delegate is.
                Take(items);
            }
        }

        return !givesOthers && CanHold(call.Type, items.Read.Entity) ? items : null;
    }

    /// <summary>The variable that a method sets with an <c>out</c>, if it is one.</summary>
    private ILocalSymbol? VariableIn(IOperation set) =>
        Target(set) switch
        {
            IDeclarationExpressionOperation declaration => VariableIn(declaration.Expression),
            ILocalReferenceOperation reference => reference.Local,
            _ => null,
        };

    /// <summary>Goes through a lambda that is called with items, any number of times, and tells whether it returns them.</summary>
    private bool Run(IFlowAnonymousFunctionOperation lambda, Value.Items items)
    {
        var (function, calledWith, returnedIt, known) = (_function, _calledWith, _returnsIt, _known);
        (_calledWith, _returnsIt) = (items, false);
        _function = function.GetAnonymousFunctionControlFlowGraph(lambda);
        for (var before = -1; before != known.Count;)
        {
            before = known.Count;
            _known = known;
            foreach (var parameter in lambda.Symbol.Parameters)
            {
                Hold(parameter, CanHold(parameter.Type, items.Read.Entity) ? [items] : Nothing);
            }

            known = known.Union(ControlFlow.Follow(_function, _known, After, _cancellationToken));
        }

        var returnsIt = _returnsIt;
        (_function, _calledWith, _returnsIt, _known) = (function, calledWith, returnedIt, known);
        return returnsIt;
    }

    /// <summary>The List that an expression gives, if it is one of a List Context, as <c>context.Orders</c> and <c>context.Set&lt;Order>()</c> are.</summary>
    private Value.Query? ListOf(IOperation operation, IOperation? instance) =>
        _library.EntityOf(operation.Type) is { } entity && ContextIn(instance) is { } context ? new Value.Query(context, entity) : null;

    /// <summary>What a member gives, by what the value that it is called on may be. Whatever it gives of something that was set is made of that.</summary>
    private IReadOnlyList<Value> On(IOperation? operation, Func<Value, Value?> gives) =>
        operation is null ? Nothing : ValueOf(operation).Select(value => value is Value.Changed ? value : gives(value)).OfType<Value>().ToList();

    /// <summary>Notes that these may register whatever items they have got, and gives what was set of what they are made of.</summary>
    private IReadOnlyList<Value> Take(IEnumerable<IOperation> operations)
    {
        var values = operations.SelectMany(ValueOf).ToList();
        Take(values);
        return values.OfType<Value.Changed>().ToList();
    }

    private void Take(IEnumerable<Value> values) => _taken.UnionWith(values.OfType<Value.Items>().Select(items => items.Read));

    private Value? Take(Value.Items items)
    {
        _taken.Add(items.Read);
        return null;
    }

    private bool CanHold(ITypeSymbol? type, ITypeSymbol entity) => HoldingTypes.CanHold(type, entity, _compilation);

    /// <summary>The variable, or the member, that holds a List Context, or the class if that is the List Context itself.</summary>
    private ISymbol? ContextIn(IOperation? operation) =>
        operation is null ? null : Target(operation) switch
        {
            ILocalReferenceOperation reference => reference.Local,
            IParameterReferenceOperation reference => reference.Parameter,
            IMemberReferenceOperation { Instance: null or IInstanceReferenceOperation } reference => reference.Member,
            IInstanceReferenceOperation { ReferenceKind: InstanceReferenceKind.ContainingTypeInstance } own => own.Type,
            IConversionOperation { OperatorMethod: null } conversion => ContextIn(conversion.Operand),
            _ => null,
        };

    private static bool IsSame(ISymbol symbol, ISymbol? other) => SymbolEqualityComparer.Default.Equals(symbol, other);
}
