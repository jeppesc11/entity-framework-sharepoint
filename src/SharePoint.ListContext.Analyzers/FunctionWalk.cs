using System.Collections.Immutable;
using System.Runtime.CompilerServices;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.FlowAnalysis;
using Microsoft.CodeAnalysis.Operations;

namespace SharePoint.Lists.Analyzers;

/// <summary>
/// Goes through the code of a function, by every way that it can take, and finds what is set on the items that it reads, and is not saved when it saves. Whatever gets an item, and is
/// not known here to do no harm, may register it. So nothing is said of that item. The same goes for a value that was set on one, and for whatever is made of that: once it is where the
/// walk does not see it any more, somebody else may save it.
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

    /// <summary>The changes that something else may save, since it has got the value.</summary>
    private readonly HashSet<Change> _given = [];

    /// <summary>The changes whose value was put on another object too, by the type of that. It may be registered in place of the item.</summary>
    private readonly HashSet<(Change Change, ITypeSymbol On)> _putOnOthers = [];

    /// <summary>The types of what something else has got. An object that has what was set may be in it, by whichever variable.</summary>
    private readonly HashSet<ITypeSymbol> _givenTypes = new(SymbolEqualityComparer.Default);

    /// <summary>The variables that have held an item.</summary>
    private readonly HashSet<(ISymbol Variable, ItemsRead Items)> _held = [];

    /// <summary>The Entities that an Add, an Update or a Remove was called for.</summary>
    private readonly HashSet<ITypeSymbol> _registered = new(SymbolEqualityComparer.Default);

    /// <summary>The parts of expressions that the compiler keeps while it goes on with the others.</summary>
    private readonly Dictionary<CaptureId, IOperation> _parts = [];

    /// <summary>The variables that another function in this one uses too. It may do so at any time, so whatever they hold, it has got.</summary>
    private readonly SharedVariables _shared;

    /// <summary>The function, or the lambda in it, that the walk is in.</summary>
    private ControlFlowGraph _function;

    /// <summary>What the lambda is called with that the walk is in; <c>null</c> if it is in none.</summary>
    private Value.Items? _calledWith;

    /// <summary>What that lambda returns; <c>null</c> if the walk is in none.</summary>
    private HashSet<Value>? _returned;

    /// <summary>What may be so at the place that the walk has come to.</summary>
    private ImmutableHashSet<Fact> _known = ImmutableHashSet<Fact>.Empty;

    private FunctionWalk(ControlFlowGraph function, SharedVariables shared, LibraryTypes library, Compilation compilation, CancellationToken cancellationToken)
    {
        _function = function;
        _shared = shared;
        _library = library;
        _compilation = compilation;
        _cancellationToken = cancellationToken;
    }

    /// <summary>The changes that are not saved in a function.</summary>
    /// <param name="function">The function.</param>
    /// <param name="shared">What more than one function uses.</param>
    /// <param name="library">The library's types.</param>
    /// <param name="compilation">The application.</param>
    /// <param name="cancellationToken">Stops the walk.</param>
    public static IReadOnlyList<Change> LostIn(
        ControlFlowGraph function, SharedVariables shared, LibraryTypes library, Compilation compilation, CancellationToken cancellationToken)
    {
        var walk = new FunctionWalk(function, shared, library, compilation, cancellationToken);
        ControlFlow.Follow(function, ImmutableHashSet<Fact>.Empty, walk.After, cancellationToken);
        return walk._saved.Where(change => !walk._taken.Contains(change.Items) && !walk.IsSavedByAnother(change)).ToList();
    }

    /// <summary>
    /// Whether something else may save the same value: whatever has got it, or an object with it, or an object of an Entity that something is registered of. One that is only shown is none
    /// of them.
    /// </summary>
    private bool IsSavedByAnother(Change change) =>
        _given.Contains(change)
        || _putOnOthers.Any(put => put.Change == change && (_registered.Any(entity => CanHold(put.On, entity)) || _givenTypes.Any(type => CanHold(type, put.On))))
        || _shared.Properties.Any(use => use.Property == change.Property && _held.Any(held => held.Items == change.Items && IsSame(held.Variable, use.Variable)));

    private ImmutableHashSet<Fact> After(ImmutableHashSet<Fact> known, IOperation operation)
    {
        _known = known;
        var values = ValueOf(operation);
        if (_returned is { } returned && operation is not IExpressionStatementOperation)
        {
            // What a lambda returns goes to its caller. Of the items, only what it was called with is known to be in what that gives.
            Take(values.Where(value => value != _calledWith));
            returned.UnionWith(values);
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
            IDeconstructionAssignmentOperation assignment => Deconstruct(assignment),
            ICompoundAssignmentOperation assignment => Set(assignment.Target, ValueOf(assignment.Value)),
            IIncrementOrDecrementOperation step => Set(step.Target, Nothing),
            IInvocationOperation call => _library.IsSave(call.TargetMethod) ? Save(call) : Call(call),
            IIsNullOperation check => LookAt([check.Operand]),
            IBinaryOperation { OperatorMethod: null } comparison => LookAt([comparison.LeftOperand, comparison.RightOperand]),
            IIsPatternOperation match => Match(match),
            IObjectCreationOperation creation => Make(creation),
            IMethodReferenceOperation { Method: var method } reference when !HoldingTypes.IsDotNet(method) => Give(reference.ChildOperations),
            IDynamicInvocationOperation or IFunctionPointerInvocationOperation => Give(operation.ChildOperations),

            // A yield return, which has the caller go on before the save. What is returned at the end is the answer.
            IReturnOperation => Give(operation.ChildOperations),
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

        // The object may have got what was set by another variable, or in a list.
        var put = _putOnOthers.Where(put => IsSame(put.On, reference.Instance?.Type)).Select(put => new Value.Changed(put.Change));
        return ChangedIn(of.Concat(put)).Concat(ChangesOf(of.OfType<Value.Items>(), reference.Property)).Distinct().ToList();
    }

    /// <summary>What was set on a property of these items.</summary>
    private IEnumerable<Value.Changed> ChangesOf(IEnumerable<Value.Items> items, IPropertySymbol property)
    {
        var changes = _known.OfType<Fact.IsChanged>().Select(fact => new Value.Changed(fact.Change)).Where(value => value.Change.Property == property.Name).ToList();
        return ChangedIn(items.SelectMany(each => changes.Where(value => value.Change.Items == each.Read)));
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

    /// <summary>
    /// Sets something that is no variable, from where anything may get the values, or adds to a variable. If it is a column of an item, the item is changed. What this gives, as in
    /// <c>var stage = order.Stage = "Closed"</c>, is what was set.
    /// </summary>
    private IReadOnlyList<Value> Set(IOperation target, IReadOnlyList<Value> values)
    {
        Take(values);
        GiveTypeOf(target);
        if (Target(target) is not IPropertyReferenceOperation { Instance: { } instance } reference)
        {
            LookAt([target]);
            Put(ChangedIn(values), target);
            return values;
        }

        LookAt(reference.Arguments);
        var items = ValueOf(instance).OfType<Value.Items>().ToList();
        Put(ChangedIn(values).Where(value => items.All(item => item.Read != value.Change.Items)).ToList(), instance);
        if (!_library.CanBeColumn(reference.Property))
        {
            return values;
        }

        var changes = items
            .Where(item => HoldingTypes.HasProperty(item.Read.Entity, reference.Property, _compilation))
            .Select(item => new Change(item.Read, reference.Property.Name, reference.Syntax))
            .ToList();
        _known = _known.Union(changes.Select(change => new Fact.IsChanged(change)));
        return values.Concat(ChangesOf(items, reference.Property)).ToList();
    }

    /// <summary>Sets several at once. Which gets which value is not looked up, so each may have any.</summary>
    private IReadOnlyList<Value> Deconstruct(IDeconstructionAssignmentOperation assignment)
    {
        var changed = Take(assignment.ChildOperations);
        foreach (var target in PartsOf(assignment.Target))
        {
            if (Target(target) is ILocalReferenceOperation { Local: { IsRef: false } variable })
            {
                Hold(variable, changed);
            }
            else
            {
                Put(changed, target is IPropertyReferenceOperation { Instance: { } instance } ? instance : target);
            }
        }

        return changed;
    }

    private static IEnumerable<IOperation> PartsOf(IOperation target) =>
        target switch
        {
            ITupleOperation tuple => tuple.Elements.SelectMany(PartsOf),
            IDeclarationExpressionOperation declaration => PartsOf(declaration.Expression),
            _ => [target],
        };

    /// <summary>Makes an object, which may have what its constructor gets.</summary>
    private IReadOnlyList<Value> Make(IObjectCreationOperation creation)
    {
        var changed = Take(creation.ChildOperations);
        PutOn(creation.Type, changed);
        if (creation.Type is { } type && !HoldingTypes.IsDotNet(type))
        {
            creation.Arguments.ToList().ForEach(argument => GiveTypeOf(argument.Value));
        }

        return changed;
    }

    /// <summary>
    /// Puts what was set in something: on an object, or in a list or a text. The variable that has it is followed from then on, as one that holds what was set. If it is in no variable,
    /// anything may have it.
    /// </summary>
    /// <param name="values">What was set.</param>
    /// <param name="on">What they are put on.</param>
    /// <returns>Those that are now on something else than the item they were set on.</returns>
    private IReadOnlyList<Value.Changed> Put(IReadOnlyList<Value.Changed> values, IOperation on)
    {
        if (values.Count == 0)
        {
            return values;
        }

        var put = on switch
        {
            ILocalReferenceOperation { Local: { IsRef: false } variable } => PutIn(variable, values),
            IFlowCaptureReferenceOperation part => PutIn(part, values),
            _ when HolderOf(on) is { } holder => Put(values, holder),
            _ when IsMadeHere(on) => values,
            _ => Give(Others(values, on is IParameterReferenceOperation reference ? HeldBy(reference.Parameter) : Nothing)),
        };
        PutOn(on.Type, put);
        return put;
    }

    /// <summary>What something is a part of, or was got from.</summary>
    private static IOperation? HolderOf(IOperation part) =>
        part switch
        {
            IPropertyReferenceOperation reference => reference.Instance,
            IArrayElementReferenceOperation element => element.ArrayReference,
            IImplicitIndexerReferenceOperation element => element.Instance,
            IConversionOperation conversion => conversion.Operand,
            IInvocationOperation call when HoldingTypes.IsDotNet(call.TargetMethod) => CalledOn(call),
            _ => null,
        };

    /// <summary>Whether an expression makes what it gives, which is then followed as its value. What is discarded is gone.</summary>
    private static bool IsMadeHere(IOperation operation) =>
        operation is IObjectCreationOperation or IAnonymousObjectCreationOperation or IArrayCreationOperation or IWithOperation or ILiteralOperation or IDiscardOperation
            or IInstanceReferenceOperation { ReferenceKind: InstanceReferenceKind.ImplicitReceiver }
        || (operation is IInvocationOperation call && HoldingTypes.IsDotNet(call.TargetMethod));

    /// <summary>Whether something is in a variable of the function, or in none yet, so that nothing else has it.</summary>
    private bool IsInSight(IOperation operation)
    {
        while (HolderOf(Target(operation)) is { } holder)
        {
            operation = holder;
        }

        return Target(operation) is ILocalReferenceOperation { Local.IsRef: false } || IsMadeHere(Target(operation));
    }

    private IReadOnlyList<Value.Changed> PutIn(ILocalSymbol variable, IReadOnlyList<Value.Changed> values)
    {
        var others = Others(values, HeldBy(variable));
        if (_shared.Whole.Contains(variable) || _shared.Properties.Any(use => IsSame(use.Variable, variable)))
        {
            Give(others);
        }

        _known = _known.Union(others.Select(value => new Fact.Holds(variable, value)));
        return others;
    }

    private IReadOnlyList<Value.Changed> PutIn(IFlowCaptureReferenceOperation part, IReadOnlyList<Value.Changed> values)
    {
        var others = _parts.TryGetValue(part.Id, out var whole) ? Put(values, whole) : values;
        _known = _known.Union(others.Select(value => new Fact.Keeps(part.Id, value)));
        return others;
    }

    /// <summary>What was set on other items than these.</summary>
    private static IReadOnlyList<Value.Changed> Others(IReadOnlyList<Value.Changed> values, IReadOnlyList<Value> items) =>
        values.Where(value => items.OfType<Value.Items>().All(item => item.Read != value.Change.Items)).ToList();

    /// <summary>Notes the type of an object that has what was set. If it can be the item's Entity, it may be registered in its place. .NET's own is only followed.</summary>
    private void PutOn(ITypeSymbol? type, IReadOnlyList<Value.Changed> values)
    {
        if (type is not null && !HoldingTypes.IsDotNet(type))
        {
            _putOnOthers.UnionWith(values.Select(value => (value.Change, type)));
            Give(values.Where(value => CanHold(type, value.Change.Items.Entity)).ToList());
        }
    }

    /// <summary>Notes that something else has got what was set, and may save it.</summary>
    private IReadOnlyList<Value.Changed> Give(IReadOnlyList<Value.Changed> values)
    {
        _given.UnionWith(values.Select(value => value.Change));
        return values;
    }

    /// <summary>Notes that something else has got what these give.</summary>
    private IReadOnlyList<Value.Changed> Give(IEnumerable<IOperation> operations)
    {
        var given = operations.ToList();
        given.ForEach(GiveTypeOf);
        return Give(Take(given));
    }

    private void GiveTypeOf(IOperation operation)
    {
        if ((operation is IConversionOperation conversion ? conversion.Operand : operation).Type is { } type)
        {
            _givenTypes.Add(type);
        }
    }

    /// <summary>What is assigned to. The compiler keeps it as a part if it has to branch to find the value.</summary>
    private IOperation Target(IOperation target) =>
        target is IFlowCaptureReferenceOperation reference && _parts.TryGetValue(reference.Id, out var part) ? part : target;

    private void Hold(ISymbol variable, params IReadOnlyList<Value> values)
    {
        _held.UnionWith(values.OfType<Value.Items>().Select(items => (variable, items.Read)));
        if (_shared.Whole.Contains(variable))
        {
            Take(values);
            Give(ChangedIn(values));
            _givenTypes.UnionWith(new[] { (variable as ILocalSymbol)?.Type }.OfType<ITypeSymbol>());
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

        var method = call.TargetMethod;
        var on = CalledOn(call);
        var others = call.Arguments.Where(argument => argument.Value != on).ToList();
        var got = Take(others);
        foreach (var variable in others.Where(argument => argument.Parameter is { RefKind: RefKind.Out }).Select(argument => VariableIn(argument.Value)).OfType<ILocalSymbol>())
        {
            Hold(variable);
        }

        var values = on is null ? Nothing : [.. ValueOf(on), .. PutInListOf(on.Type)];
        var changed = got.Concat(ChangedIn(values)).Distinct().ToList();
        if (_library.IsOwn(method) || values.Any(value => value is Value.Query))
        {
            if (method.ReturnsVoid || !_library.IsOwn(method))
            {
                Give(got);
            }

            // What the library reads is what SharePoint has.
            Take(values);
            return values.OfType<Value.Query>().ToList() is { Count: > 0 } queries ? queries.Select(query => CallOfQuery(call, query)).OfType<Value>().ToList() : changed;
        }

        if (HoldingTypes.IsDotNet(method) && method.MethodKind is not MethodKind.DelegateInvoke)
        {
            return CallOfDotNet(call, values, changed);
        }

        Take(values);
        if (LibraryTypes.IsLog(method))
        {
            return Nothing;
        }

        call.Arguments.Select(argument => argument.Value).Concat(new[] { on }.OfType<IOperation>()).ToList().ForEach(GiveTypeOf);
        return Give(changed);
    }

    /// <summary>What a method is called on. An extension method is called on its first argument.</summary>
    private static IOperation? CalledOn(IInvocationOperation call) =>
        call.Instance ?? call.Arguments.FirstOrDefault(argument => argument.Parameter is { Ordinal: 0 })?.Value;

    private Value? CallOfQuery(IInvocationOperation call, Value.Query query) =>
        call.TargetMethod switch
        {
            var method when _library.IsQuery(method.ReturnType) => query,
            { ReturnsVoid: true } method when _library.IsOwn(method) => Register(query),
            var method when _library.IsOwn(method) && CanHold(call.Type, query.Entity) => new Value.Items(new ItemsRead(call.Syntax, query.Context, query.Entity)),
            _ => null,
        };

    private Value? Register(Value.Query query)
    {
        _registered.Add(query.Entity);
        return null;
    }

    /// <summary>Calls a method of .NET's. What it gets it may keep in what it is called on, as in a list, and what it gives may have it.</summary>
    private IReadOnlyList<Value> CallOfDotNet(IInvocationOperation call, IReadOnlyList<Value> values, IReadOnlyList<Value.Changed> changed)
    {
        foreach (var kept in KeptIn(call))
        {
            Put(changed, kept);
            if (!IsInSight(kept))
            {
                call.Arguments.Select(argument => argument.Value).Where(argument => argument != kept).ToList().ForEach(GiveTypeOf);
            }
        }

        var items = values.OfType<Value.Items>().ToList();
        return items.Count == 0 && changed.Count == 0
            ? Nothing
            : items.DefaultIfEmpty<Value.Items?>(null).SelectMany(each => CallLambdas(call, each, changed)).Concat(changed).Distinct().ToList();
    }

    /// <summary>Where a method of .NET's may keep what it gets: in what it is called on, in what it has by reference, and in an array or any object, as <c>CopyTo</c> does.</summary>
    private static IEnumerable<IOperation> KeptIn(IInvocationOperation call)
    {
        var on = CalledOn(call);
        return call.Arguments
            .Where(argument => argument.Value != on)
            .Where(argument => argument.Parameter is { RefKind: RefKind.Ref } or { Type: IArrayTypeSymbol or { SpecialType: SpecialType.System_Object } })
            .Select(argument => argument.Value)
            .Concat(new[] { on }.OfType<IOperation>())
            .Where(kept => HoldingTypes.CanKeep(call.TargetMethod, kept is IConversionOperation conversion ? conversion.Operand.Type : kept.Type));
    }

    /// <summary>
    /// Calls the lambdas that a method of .NET's gets, for the items that the method is called on, and for what was set. Gives what is then in what the method gives.
    /// </summary>
    private IReadOnlyList<Value> CallLambdas(IInvocationOperation call, Value.Items? items, IReadOnlyList<Value.Changed> changed)
    {
        var given = new List<Value>();
        var givesOthers = false;
        foreach (var argument in call.Arguments.Where(argument => argument.Value != CalledOn(call)))
        {
            if (argument.Value is IDelegateCreationOperation { Target: IFlowAnonymousFunctionOperation lambda })
            {
                // One that makes a new object of each item, as in a Select, has the method give those. One that only tells which to take, as in a Where, gives nothing.
                var returned = Run(lambda, items, changed);
                givesOthers |= items is not null && !returned.Contains(items) && CanHold(lambda.Symbol.ReturnType, items.Read.Entity);
                given.AddRange(IsCondition(argument) ? Nothing : ChangedIn(returned));
            }
            else if (argument.Parameter is { RefKind: RefKind.Out })
            {
                Set(argument.Value, items, changed);
            }
            else
            {
                // It may put them there, as CopyTo does, or be called with them, as any other delegate is.
                Take(items is not null && CanHold(argument.Parameter?.Type, items.Read.Entity) ? [items] : Nothing);
                Give(argument.Parameter is { Type.TypeKind: TypeKind.Delegate } ? changed : []);
            }
        }

        return items is not null && !givesOthers && CanHold(call.Type, items.Read.Entity) ? [items, .. given] : given;
    }

    /// <summary>Sets what a method of .NET's has as an <c>out</c>.</summary>
    private void Set(IOperation target, Value.Items? items, IReadOnlyList<Value.Changed> changed)
    {
        if (VariableIn(target) is not { } variable)
        {
            Put(changed, target);
            return;
        }

        Hold(variable, items is not null && CanHold(variable.Type, items.Read.Entity) ? [items, .. changed] : changed);
    }

    /// <summary>Whether .NET's own method takes a lambda that tells whether something is so.</summary>
    private static bool IsCondition(IArgumentOperation argument) =>
        argument.Parameter?.OriginalDefinition.Type is INamedTypeSymbol { DelegateInvokeMethod.ReturnType.SpecialType: SpecialType.System_Boolean };

    /// <summary>The variable that a method sets with an <c>out</c>, if it is one.</summary>
    private ILocalSymbol? VariableIn(IOperation set) =>
        Target(set) switch
        {
            IDeclarationExpressionOperation declaration => VariableIn(declaration.Expression),
            ILocalReferenceOperation reference => reference.Local,
            _ => null,
        };

    /// <summary>Goes through a lambda that is called with items, and with what was set, any number of times, and tells what it returns.</summary>
    private IReadOnlyCollection<Value> Run(IFlowAnonymousFunctionOperation lambda, Value.Items? items, IReadOnlyList<Value.Changed> changed)
    {
        var (function, calledWith, outer, known) = (_function, _calledWith, _returned, _known);
        var returned = new HashSet<Value>();
        (_calledWith, _returned) = (items, returned);
        _function = function.GetAnonymousFunctionControlFlowGraph(lambda);
        for (var before = -1; before != known.Count;)
        {
            before = known.Count;
            _known = known;
            foreach (var parameter in lambda.Symbol.Parameters)
            {
                Hold(parameter, items is not null && CanHold(parameter.Type, items.Read.Entity) ? [items, .. changed] : changed);
            }

            known = known.Union(ControlFlow.Follow(_function, _known, After, _cancellationToken));
        }

        (_function, _calledWith, _returned, _known) = (function, calledWith, outer, known);
        return returned;
    }

    /// <summary>The List that an expression gives, if it is one of a List Context, as <c>context.Orders</c> and <c>context.Set&lt;Order>()</c> are.</summary>
    private Value.Query? ListOf(IOperation operation, IOperation? instance) =>
        _library.EntityOf(operation.Type) is { } entity && ContextIn(instance) is { } context ? new Value.Query(context, entity) : null;

    /// <summary>What a member gives, by what the value that it is called on may be. Whatever it gives of something that was set is made of that.</summary>
    private IReadOnlyList<Value> On(IOperation? operation, Func<Value, Value?> gives) =>
        operation is null ? Nothing : ValueOf(operation).Select(value => value is Value.Changed ? value : gives(value)).OfType<Value>().ToList();

    /// <summary>Notes that these may register whatever items they have got, and gives what was set of what they are made of.</summary>
    private IReadOnlyList<Value.Changed> Take(IEnumerable<IOperation> operations)
    {
        var values = operations.SelectMany(ValueOf).ToList();
        Take(values);
        return ChangedIn(values);
    }

    /// <summary>What was put on objects that a list may have, by whichever variable they got there.</summary>
    private IReadOnlyList<Value.Changed> PutInListOf(ITypeSymbol? list)
    {
        var types = list is IArrayTypeSymbol or INamedTypeSymbol { IsGenericType: true }
            ? _putOnOthers.Select(put => put.On).Distinct<ITypeSymbol>(SymbolEqualityComparer.Default).Where(type => CanHold(list, type)).ToList()
            : [];
        return types.Count == 0 ? [] : ChangedIn(_putOnOthers.Where(put => types.Exists(type => IsSame(type, put.On))).Select(put => new Value.Changed(put.Change)));
    }

    /// <summary>What was set, of these. What something else has got already is not followed any more.</summary>
    private IReadOnlyList<Value.Changed> ChangedIn(IEnumerable<Value> values) => values.OfType<Value.Changed>().Where(value => !_given.Contains(value.Change)).ToList();

    private void Take(IEnumerable<Value> values) => _taken.UnionWith(values.OfType<Value.Items>().Select(items => items.Read));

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
