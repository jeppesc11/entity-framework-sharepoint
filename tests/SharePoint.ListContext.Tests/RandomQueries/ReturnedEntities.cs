using System.Collections;
using System.Globalization;
using System.Reflection;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Holds the Entities a query returns, and all that they lead to, against those its items were made of. An item is one instance, it
/// holds what its item does, and leads where that does by every navigation included. What the caller sets on one stays as set.
/// </summary>
internal sealed class ReturnedEntities(AgencyContext context, RandomItems items)
{
    private const string Nothing = "nothing";

    private readonly Dictionary<(EntityModel Entity, int Id), object> _met = [];
    private readonly Dictionary<(object Entity, PropertyInfo Property), object?> _set = [];

    /// <summary>The Entities the caller has put into navigations, which are no items of the query's.</summary>
    private readonly List<object> _own = [];

    /// <summary>The navigations that a <c>Select</c> has filled, by the id of the item they go on from; <c>null</c> for a query without one.</summary>
    private HashSet<(Relationship Navigation, int Id)>? _filled;

    /// <summary>Takes in an Entity as the query returns it, and returns it with all it leads to.</summary>
    /// <param name="returned">The Entity.</param>
    /// <param name="included">The paths the query includes from it.</param>
    public IReadOnlyCollection<object> Take(object returned, IReadOnlyList<IReadOnlyList<Relationship>> included)
    {
        foreach (var path in included)
        {
            CheckIncluded(returned, path);
        }

        var reached = new HashSet<object>(ReferenceEqualityComparer.Instance);
        Reach(returned, reached);
        return reached;
    }

    /// <summary>Takes in the Entities in what a query with a <c>Select</c> returns.</summary>
    /// <param name="selected">What it returns.</param>
    /// <param name="found">The Entities that the items were made of which it selects from.</param>
    /// <param name="filled">The paths from those whose last navigation it fills (<see cref="NamedReads.Filled"/>). Any other navigation has to lead nowhere.</param>
    public void TakeSelected(IEnumerable<object?> selected, IReadOnlyList<object> found, IReadOnlyList<IReadOnlyList<Relationship>> filled)
    {
        _filled = [.. filled.SelectMany(path => found.SelectMany(from => Led(from, [.. path.SkipLast(1)])).Select(from => (path[^1], path[^1].Referencing.IdOf(from))))];
        var reached = new HashSet<object>(ReferenceEqualityComparer.Instance);
        foreach (var entity in selected.SelectMany(EntitiesIn))
        {
            Reach(entity, reached);
        }
    }

    /// <summary>Sets a property as the caller of the query.</summary>
    public void Set(object entity, PropertyInfo property, object? value)
    {
        property.SetValue(entity, value);
        _set[(entity, property)] = value;
    }

    /// <summary>Points a lookup elsewhere by its id, as the caller, who leaves its navigation empty.</summary>
    public void Point(object entity, SingleLookupRelationship lookup, int? id)
    {
        Set(entity, lookup.IdProperty!, id);
        lookup.Navigation.SetValue(entity, null);
        _set.Remove((entity, lookup.Navigation));
    }

    /// <summary>Puts an Entity of the caller's own into a navigation.</summary>
    public void Put(object entity, Relationship navigation, object own)
    {
        _own.Add(own);
        Set(entity, navigation.Navigation, own);
    }

    /// <summary>Checks every Entity taken in, once the query is done.</summary>
    public void Check()
    {
        foreach (var ((entity, id), instance) in _met)
        {
            var original = items.Find(entity, id);
            Assert.Equal($"{entity.Name} {id} has version {items.VersionOf(entity, original)}", $"{entity.Name} {id} has version {context.ItemVersions.Find(entity, instance)?.Value}");
            foreach (var property in ValuesOf(entity))
            {
                var due = _set.TryGetValue((instance, property), out var set) ? set : property.GetValue(original);
                Assert.Equal($"{entity.Name} {id}: {property.Name} is {Describe(due)}", $"{entity.Name} {id}: {property.Name} is {Describe(property.GetValue(instance))}");
            }

            // One that leads to nothing may not have been included. Of a Select it is known.
            foreach (var relationship in entity.Relationships.Where(relationship =>
                _filled is not null || LeadsTo(relationship, instance) != Nothing || _set.ContainsKey((instance, relationship.Navigation))))
            {
                Assert.Equal($"{relationship} of {id} leads to {Due(relationship, instance, original)}", $"{relationship} of {id} leads to {LeadsTo(relationship, instance)}");
            }
        }

        foreach (var own in _own)
        {
            var entity = context.Model.GetEntity(own.GetType());
            Assert.Equal(Describe(entity.NewInstance(entity.IdOf(own))), Describe(own));
        }
    }

    /// <summary>A value as text, and an Entity with every value it holds.</summary>
    public string Describe(object? value) =>
        value switch
        {
            null => Nothing,
            string text => $"'{text}'",
            IFieldLookupValue { LookupId: <= 0 } => Nothing, // An empty lookup, as PnP.Core gives it.
            IFieldLookupValue lookup => $"{lookup.LookupId} '{lookup.LookupValue}'",
            DateTime instant => instant.ToString("O", CultureInfo.InvariantCulture),
            IEnumerable several => $"[{string.Join(", ", several.Cast<object?>().Select(Describe))}]",
            _ when context.Model.Entities.FirstOrDefault(entity => entity.ClrType == value.GetType()) is { } entity =>
                $"{entity.Name}({string.Join(", ", ValuesOf(entity).Select(property => $"{property.Name} {Describe(property.GetValue(value))}"))})",
            _ => Convert.ToString(value, CultureInfo.InvariantCulture)!,
        };

    private static IEnumerable<PropertyInfo> ValuesOf(EntityModel entity) =>
        RandomQuery.ValuesOf(entity).Concat(RandomQuery.SeveralShownOf(entity)).Concat(RandomQuery.SeveralHeldBy(entity)).Concat(entity.MultiLookupsWithIdProperty.Select(lookup => lookup.IdProperty!));

    /// <summary>
    /// Checks that a path leads from an Entity where it does from the one its item was made of, and on from each of those, up to where the caller
    /// has set something.
    /// </summary>
    private void CheckIncluded(object returned, IReadOnlyList<Relationship> path)
    {
        if (path is not [var relationship, ..] || IsSet(returned, relationship))
        {
            return;
        }

        var id = relationship.Referencing.IdOf(returned);
        var due = LeadsTo(relationship, items.Find(relationship.Referencing, id));
        Assert.Equal($"{relationship} of {id} leads to {due}", $"{relationship} of {id} leads to {LeadsTo(relationship, returned)}");
        foreach (var next in In(relationship.Navigation.GetValue(returned)))
        {
            CheckIncluded(next, [.. path.Skip(1)]);
        }
    }

    /// <summary>Whether the caller has set where a navigation leads: the navigation itself, or the id that says so.</summary>
    private bool IsSet(object entity, Relationship relationship) =>
        _set.ContainsKey((entity, relationship.Navigation)) || (IdOf(relationship) is { } id && _set.ContainsKey((entity, id)));

    /// <summary>Where a navigation that leads somewhere has to: to what the caller put there, or to what an id they set names, and otherwise as its item does.</summary>
    private string Due(Relationship relationship, object entity, object original)
    {
        if (_set.TryGetValue((entity, relationship.Navigation), out var own))
        {
            return Lead(relationship, own);
        }

        if (IdOf(relationship) is { } id && _set.TryGetValue((entity, id), out var set))
        {
            return $"{set}";
        }

        return _filled?.Contains((relationship, relationship.Referencing.IdOf(original))) == false ? Nothing : LeadsTo(relationship, original);
    }

    /// <summary>The Entities that a path leads to from one.</summary>
    private static IEnumerable<object> Led(object from, IReadOnlyList<Relationship> path) =>
        path.Aggregate((IEnumerable<object>)[from], (reached, relationship) => reached.SelectMany(entity => In(relationship.Navigation.GetValue(entity))));

    /// <summary>The Entities in what a selector gives: it may be one, or hold some, or hold others that do.</summary>
    private IEnumerable<object> EntitiesIn(object? selected) =>
        selected switch
        {
            null or string => [],
            IEnumerable several => several.Cast<object?>().SelectMany(EntitiesIn),
            _ => context.Model.Entities.Any(entity => entity.ClrType == selected.GetType()) ? [selected] : [],
        };

    private string LeadsTo(Relationship relationship, object entity) => Lead(relationship, relationship.Navigation.GetValue(entity));

    /// <summary>What a navigation holds, by id; an Entity of the caller's own as such.</summary>
    private string Lead(Relationship relationship, object? held) =>
        In(held) is { Count: > 0 } entities
            ? string.Join(", ", entities.Select(entity => _own.IndexOf(entity) is >= 0 and var own ? $"the caller's own no. {own}" : $"{relationship.Referenced.IdOf(entity)}"))
            : Nothing;

    /// <summary>The Entities in a navigation: none, one or several.</summary>
    public static IReadOnlyList<object> In(object? navigation) =>
        navigation switch
        {
            null => [],
            IEnumerable several => [.. several.Cast<object>()],
            _ => [navigation],
        };

    private static PropertyInfo? IdOf(Relationship relationship) => (relationship as LookupRelationship)?.IdProperty;

    /// <summary>Goes through an Entity and all it leads to, and checks that no item is two instances.</summary>
    private void Reach(object entity, HashSet<object> reached)
    {
        if (_own.Contains(entity) || !reached.Add(entity))
        {
            return;
        }

        var model = context.Model.GetEntity(entity.GetType());
        if (!_met.TryAdd((model, model.IdOf(entity)), entity))
        {
            Assert.Same(_met[(model, model.IdOf(entity))], entity);
        }

        foreach (var next in model.Relationships.SelectMany(relationship => In(relationship.Navigation.GetValue(entity))))
        {
            Reach(next, reached);
        }
    }
}
