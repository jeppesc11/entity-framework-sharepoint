using System.Collections;
using System.Globalization;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;
using IList = System.Collections.IList;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Entities made at random for a model, their navigations filled. Once a SharePoint holds them as items, what a query on it returns
/// can be held against them.
/// </summary>
internal sealed class RandomItems
{
    /// <summary>How many there are of each Entity, with the ids from 1.</summary>
    public const int Each = 12;

    /// <summary>How many more there have been of each, with the ids after those, that are gone.</summary>
    public const int Gone = 3;

    /// <summary>The days on which the clocks change in Europe, one of which is an hour shorter and the other an hour longer.</summary>
    private static readonly DateOnly[] ClocksChange = [new(2026, 3, 29), new(2026, 10, 25)];

    private readonly Random _random;
    private readonly bool _manyLeadNowhere;
    private readonly Func<RandomItems, EntityModel, object, int> _versionOf;
    private readonly bool _someAreGone;
    private readonly bool _someKeysAreWrittenOtherwise;
    private readonly Dictionary<EntityModel, IReadOnlyList<object>> _entities;

    /// <summary>The ids that lookups keep of items that are gone.</summary>
    private readonly Dictionary<(object Entity, SingleLookupRelationship Lookup), int> _gone = [];

    /// <summary>The properties that cannot be <c>null</c>, of the Entities whose item has nothing in the column.</summary>
    private readonly HashSet<(object Entity, string Property)> _empty = [];

    /// <param name="model">The model.</param>
    /// <param name="random">What they are made from.</param>
    /// <param name="versionOf">The Item Version the item made of an Entity will have.</param>
    /// <param name="someAreGone">Whether some lookups keep the id of an item that is gone.</param>
    /// <param name="someKeysAreWrittenOtherwise">
    /// Whether some text keys have spaces or a mark that nobody sees at the end that those of the items they lead to do not have, or <c>ae</c> for their <c>æ</c>, by which they lead there
    /// on a Site in some languages only. All of them then have characters that count as nothing to SharePoint. Not for a tenant: nobody has tried whether PnP.Core, which adds the items there,
    /// keeps the spaces.
    /// </param>
    /// <param name="someAreEmpty">Whether some columns are empty whose property cannot be <c>null</c>. An item with one cannot be read whole.</param>
    /// <param name="language">How the Sites that will hold them compare text: as English ones do, unless a test says otherwise.</param>
    /// <param name="manyLeadNowhere">Whether half of the lookups and keys lead to no item, rather than a fifth.</param>
    /// <param name="countOf">How many there are of an Entity; <c>null</c> for <see cref="Each"/> of every one.</param>
    /// <param name="namesPeople">Whether columns with several people have any. Not for a tenant, where those that are made up here are nobody.</param>
    public RandomItems(
        ListModel model,
        Random random,
        Func<RandomItems, EntityModel, object, int> versionOf,
        bool someAreGone = false,
        bool someKeysAreWrittenOtherwise = false,
        bool someAreEmpty = false,
        SharePointText? language = null,
        bool manyLeadNowhere = false,
        Func<EntityModel, int>? countOf = null,
        bool namesPeople = true)
    {
        Language = language ?? SharePointText.English;
        _random = random;
        _versionOf = versionOf;
        _someAreGone = someAreGone;
        _manyLeadNowhere = manyLeadNowhere;
        _someKeysAreWrittenOtherwise = someKeysAreWrittenOtherwise;
        _entities = model.Entities.ToDictionary(entity => entity, entity => (IReadOnlyList<object>)Enumerable.Range(1, countOf?.Invoke(entity) ?? Each).Select(entity.NewInstance).ToList());
        ForEach((entity, instance) =>
        {
            foreach (var column in OwnColumnsOf(entity).Where(column => PropertyTypes.CanBeNull(column.Property.PropertyType) && !IsFilledLast(column)))
            {
                column.Property.SetValue(instance, TypeOf(column) is FieldType.Calculated ? AgencyContext.LabelOf(instance) : ValueFor(column));
            }
        });

        // A key that a Logical Relationship matches by is one item's alone.
        var keys = model.Entities.SelectMany(entity => entity.Relationships).OfType<LogicalRelationship>().ToLookup(logical => logical.Referenced, logical => logical.ReferencedKey);
        ForEach((entity, instance) =>
        {
            foreach (var key in keys[entity])
            {
                var id = entity.IdOf(instance);
                key.Property.SetValue(instance, key.Property.PropertyType == typeof(string) ? $"{entity.Name}{(someKeysAreWrittenOtherwise ? " æș🔴" : "")} {id}" : 100 + id);
            }
        });

        ForEach((entity, instance) =>
        {
            foreach (var relationship in entity.Relationships)
            {
                Relate(instance, relationship);
            }

            foreach (var shown in entity.Columns.Except(OwnColumnsOf(entity)))
            {
                shown.Property.SetValue(instance, ShownBy(instance, entity.Lookups.Single(lookup => lookup.LookupColumn == shown.ColumnName), shown.Property.PropertyType));
            }

            entity.VersionProperty?.SetValue(instance, VersionOf(entity, instance));
        });

        // Last, so that a property added here changes none of the others that a seed makes.
        ForEach((entity, instance) =>
        {
            foreach (var column in entity.Columns.Where(column => !PropertyTypes.CanBeNull(column.Property.PropertyType)))
            {
                var isEmpty = someAreEmpty && random.Next(4) == 0 && _empty.Add((instance, column.Property.Name));
                column.Property.SetValue(instance, isEmpty && column.Property.PropertyType == typeof(bool) ? false : ValueFor(column));
            }
        });
        ForEach((entity, instance) =>
        {
            foreach (var column in entity.Columns.Where(IsFilledLast))
            {
                var isNobody = !namesPeople && TypeOf(column) is FieldType.User;
                column.Property.SetValue(instance, isNobody ? new List<int>() : ValueFor(column));
            }
        });
    }

    /// <summary>How the Sites that hold them compare text.</summary>
    public SharePointText Language { get; }

    /// <summary>
    /// Whether an Entity's item has nothing in the column of a property that cannot be <c>null</c>. The property holds something all the same: <c>false</c>, if
    /// it is a <c>bool</c>.
    /// </summary>
    public bool IsEmpty(object? entity, string property) => entity is not null && _empty.Contains((entity, property));

    /// <summary>The Item Version of the item made of an Entity.</summary>
    public int VersionOf(EntityModel entity, object original) => _versionOf(this, entity, original);

    /// <summary>The Entities of a class, by id.</summary>
    public IReadOnlyList<object> Of(EntityModel entity) => _entities[entity];

    /// <summary>The highest id that an item of an Entity has, or has had: the last <see cref="Gone"/> of them are gone.</summary>
    public int HighestIdOf(EntityModel entity) => _entities[entity].Count + Gone;

    /// <summary>The Entity an item was made of.</summary>
    public object Find(EntityModel entity, int id) => _entities[entity][id - 1];

    /// <summary>The id that a lookup of an Entity's item holds: of the item its navigation leads to, or of one that is gone.</summary>
    public int? IdIn(object entity, SingleLookupRelationship lookup) =>
        lookup.Navigation.GetValue(entity) is { } related ? lookup.Referenced.IdOf(related) : _gone.TryGetValue((entity, lookup), out var gone) ? gone : null;

    /// <summary>The ids that a lookup of an Entity's item holds, whether of one item or of several.</summary>
    public IReadOnlyList<int> IdsIn(object entity, LookupRelationship lookup) =>
        lookup is SingleLookupRelationship single
            ? IdIn(entity, single) is { } id ? [id] : []
            : [.. ((IEnumerable)lookup.Navigation.GetValue(entity)!).Cast<object>().Select(lookup.Referenced.IdOf)];

    /// <summary>A value a property may hold: one of few, so that several items hold the same, or none.</summary>
    public object? ValueFor(ColumnMapping column)
    {
        var type = PropertyTypes.WithoutNull(column.Property.PropertyType);
        if (HoldsSeveral(type))
        {
            var some = Enumerable.Range(1, 4).OrderBy(_ => _random.Next()).Take(_random.Next(4)).ToList();
            return TypeOf(column) switch
            {
                FieldType.User => some,
                _ when some.Count == 0 => null, // As PnP.Core gives a column with several choices that is empty.
                _ => some.Select(each => $"{column.ColumnName} {each}").ToList(),
            };
        }

        if (PropertyTypes.CanBeNull(column.Property.PropertyType) && _random.Next(5) == 0)
        {
            return null;
        }

        if (type.IsEnum)
        {
            return _random.Pick([.. Enum.GetValues(type).Cast<object>()]);
        }

        return Type.GetTypeCode(type) switch
        {
            _ when TypeOf(column) is FieldType.User => _random.Next(1, 5),
            _ when type == typeof(HyperlinkValue) => new HyperlinkValue($"https://contoso.com/{_random.Next(1, 5)}", $"{column.ColumnName} {_random.Next(1, 5)}"),
            _ when type == typeof(DateOnly) => _random.Pick(ClocksChange).AddDays(_random.Next(-3, 4)),
            TypeCode.String => $"{column.ColumnName} {_random.Next(1, 5)}",
            TypeCode.Boolean => _random.Next(2) == 0,
            TypeCode.DateTime => new DateTime(2026, 1, 1, 8, 0, 0, DateTimeKind.Utc).AddHours(_random.Next(100)),
            _ => Convert.ChangeType(_random.Next(40) / 4m, type, CultureInfo.InvariantCulture),
        };
    }

    /// <summary>The columns of an Entity, without those of its lookups, which a property may map to as well, to read what they show.</summary>
    public static IEnumerable<ColumnMapping> OwnColumnsOf(EntityModel entity) => entity.Columns.Where(column => TypeOf(column) is not FieldType.Lookup);

    /// <summary>The type of the column a property maps to: what the property can hold, unless the model says another.</summary>
    public static FieldType TypeOf(ColumnMapping column)
    {
        var type = PropertyTypes.WithoutNull(column.Property.PropertyType);
        if (AgencyContext.ColumnTypes.TryGetValue(column.ColumnName, out var told))
        {
            return told;
        }

        return Type.GetTypeCode(type) switch
        {
            _ when PropertyTypes.CanHoldLookupValue(type) || HoldsSeveralShown(type) => FieldType.Lookup,
            _ when type == typeof(HyperlinkValue) => FieldType.URL,
            _ when PropertyTypes.IsTextList(type) => FieldType.MultiChoice,
            _ when type.IsEnum => FieldType.Choice,
            _ when PropertyTypes.IsDay(type) => FieldType.DateTime,
            TypeCode.String => FieldType.Text,
            TypeCode.Boolean => FieldType.Boolean,
            TypeCode.DateTime => FieldType.DateTime,
            TypeCode.Decimal => FieldType.Currency,
            _ => FieldType.Number,
        };
    }

    /// <summary>Whether a property holds what a lookup with several values shows.</summary>
    public static bool HoldsSeveralShown(Type type) => type == typeof(IReadOnlyList<LookupItemValue>);

    /// <summary>Whether a property that may be empty is of a kind that came to the model after others.</summary>
    private static bool IsFilledLast(ColumnMapping column) =>
        TypeOf(column) is FieldType.URL || HoldsSeveral(column.Property.PropertyType) || column.Property.PropertyType == typeof(DateOnly?) || column.Property.PropertyType == typeof(Grade?);

    /// <summary>Whether a property holds several choices, or the ids of several people.</summary>
    public static bool HoldsSeveral(Type type) => PropertyTypes.IsTextList(type) || PropertyTypes.IsIdList(type);

    /// <summary>What a lookup of an Entity's item shows, as a property of a type holds it.</summary>
    private object? ShownBy(object instance, LookupRelationship lookup, Type type)
    {
        if (HoldsSeveralShown(type))
        {
            return IdsIn(instance, lookup).Select(each => new LookupItemValue(each, TitleOf(Find(lookup.Referenced, each), lookup.Referenced))).ToList();
        }

        if (IdIn(instance, (SingleLookupRelationship)lookup) is not { } id)
        {
            return null;
        }

        var title = TitleOf(lookup.Navigation.GetValue(instance), lookup.Referenced);
        return type == typeof(LookupItemValue) ? new LookupItemValue(id, title) : new Projected(id, title);
    }

    private void ForEach(Action<EntityModel, object> fill)
    {
        foreach (var (entity, instances) in _entities)
        {
            foreach (var instance in instances)
            {
                fill(entity, instance);
            }
        }
    }

    /// <summary>Has an Entity reference another at random, or none, by its navigation and by its id, ids or key.</summary>
    private void Relate(object entity, Relationship relationship)
    {
        if (relationship is MultiLookupRelationship several)
        {
            // SharePoint leaves out those that the lookup shows nothing of. The others keep the order they were given in.
            var chosen = _entities[several.Referenced].Where(one => TitleOf(one, several.Referenced) is not null).OrderBy(_ => _random.Next()).Take(_random.Next(4)).ToList();
            several.Navigation.SetValue(entity, ListOf(several.Referenced.ClrType, chosen));
            several.IdProperty?.SetValue(entity, chosen.Select(several.Referenced.IdOf).ToList());
            return;
        }

        var one = _random.Next(10) < (_manyLeadNowhere ? 5 : 2) ? null : _random.Pick(_entities[relationship.Referenced]);
        relationship.Navigation.SetValue(entity, one);
        switch (relationship)
        {
            case SingleLookupRelationship lookup:
                if (_someAreGone && one is null && _random.Next(2) == 0)
                {
                    _gone.Add((entity, lookup), HighestIdOf(lookup.Referenced) - _random.Next(Gone));
                }

                lookup.IdProperty?.SetValue(entity, IdIn(entity, lookup));
                break;
            case LogicalRelationship logical:
                var key = one is null ? NoKey(logical.ReferencingKey) : Written(logical.ReferencedKey.ValueOf(one)!);
                logical.ReferencingKey.Property.SetValue(entity, key);
                if (one is not null && key is string written && !Language.Equals(written, (string)logical.ReferencedKey.ValueOf(one)!))
                {
                    logical.Navigation.SetValue(entity, null);
                }

                break;
        }
    }

    /// <summary>The Title of an Entity, which is what a lookup to its item shows; <c>null</c> for no Entity too.</summary>
    private static string? TitleOf(object? instance, EntityModel entity) =>
        instance is null ? null : (string?)entity.Columns.Single(column => column.ColumnName == "Title").Property.GetValue(instance);

    /// <summary>
    /// A key as it may be written in another List: SharePoint compares text regardless of case, and of spaces at the end, and on a Site in some languages
    /// it does not tell <c>æ</c> from <c>ae</c>.
    /// </summary>
    private object Written(object key)
    {
        if (key is not string text)
        {
            return key;
        }

        var written = _random.Next(3) == 0 ? text.ToUpperInvariant() : text;
        if (!_someKeysAreWrittenOtherwise)
        {
            return written;
        }

        return _random.Next(6) switch
        {
            0 => $"{written}  ",
            1 => $"{written}\u200E",
            2 or 3 => written.Replace("æ", "ae", StringComparison.OrdinalIgnoreCase),
            _ => written,
        };
    }

    /// <summary>A key that leads to no item: none, or one that no item has.</summary>
    private object? NoKey(KeyProperty key)
    {
        if (_random.Next(2) == 0)
        {
            return null;
        }

        return key.Property.PropertyType == typeof(string) ? "Nobody" : 999;
    }

    private static IList ListOf(Type entity, IReadOnlyList<object> instances)
    {
        var list = (IList)Activator.CreateInstance(typeof(List<>).MakeGenericType(entity))!;
        foreach (var instance in instances)
        {
            list.Add(instance);
        }

        return list;
    }
}

internal static class RandomExtensions
{
    /// <summary>One of several, each as likely.</summary>
    public static T Pick<T>(this Random random, IReadOnlyList<T> several) => several[random.Next(several.Count)];
}
