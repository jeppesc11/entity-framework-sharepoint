using System.Reflection;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// What a query reads of the items it starts from, or of those that a navigation path leads to, each in model order: the mapped columns of their
/// Entity, the Lookup Relationships whose id property it fills, and the multi-value lookups whose ids property it fills.
/// </summary>
internal sealed record Selection(
    EntityModel Entity,
    IReadOnlyList<ColumnMapping> Columns,
    IReadOnlyList<SingleLookupRelationship> LookupIds,
    IReadOnlyList<MultiLookupRelationship> MultiLookupIds)
{
    /// <summary>Every column, lookup id and ids property of an Entity.</summary>
    public static Selection Whole(EntityModel entity) =>
        new(entity, entity.Columns, entity.LookupsWithIdProperty.ToList(), entity.MultiLookupsWithIdProperty.ToList());

    /// <summary>Nothing of an Entity but the id and the Item Version, which every item is read with.</summary>
    public static Selection Nothing(EntityModel entity) => new(entity, [], [], []);

    /// <summary>
    /// The Lookup Relationships whose id a <c>Select</c> reads through their navigation, and gets from the lookup column. Only the
    /// Entity it selects from has any.
    /// </summary>
    public IReadOnlyList<SingleLookupRelationship> NavigationIds { get; init; } = [];

    /// <summary>The multi-value lookups that the query goes on by, whose ids the items' rows tell, whether a property holds them or not.</summary>
    public IReadOnlyList<MultiLookupRelationship> Followed { get; init; } = [];

    /// <summary>The properties that hold what it reads: of a lookup that no id property holds, its navigation.</summary>
    public IEnumerable<PropertyInfo> Properties =>
        Columns.Select(column => column.Property).Concat(
            LookupIds.Concat(NavigationIds).Concat<LookupRelationship>(MultiLookupIds).Concat(Followed).Distinct().Select(lookup => lookup.IdProperty ?? lookup.Navigation));

    /// <summary>Whether it reads nothing at all.</summary>
    public bool IsEmpty => !IsMoreThanLookupIds && LookupIds.Count == 0 && NavigationIds.Count == 0;

    /// <summary>Whether it reads anything but the ids of lookups of one item.</summary>
    public bool IsMoreThanLookupIds => Columns.Count > 0 || MultiLookupIds.Count > 0 || Followed.Count > 0;

    /// <summary>Whether it reads everything that an Update of the whole Entity writes: every mapped column, lookup id and ids property.</summary>
    public bool IsWhole =>
        Columns.Count == Entity.Columns.Count
        && LookupIds.Count == Entity.LookupsWithIdProperty.Count()
        && MultiLookupIds.Count == Entity.MultiLookupsWithIdProperty.Count();

    /// <summary>What this and another read of the Entity together.</summary>
    public Selection With(Selection other) => this with
    {
        Columns = Entity.Columns.Where(column => Columns.Contains(column) || other.Columns.Contains(column)).ToList(),
        LookupIds = Entity.LookupsWithIdProperty.Where(lookup => LookupIds.Contains(lookup) || other.LookupIds.Contains(lookup)).ToList(),
        MultiLookupIds = Entity.MultiLookupsWithIdProperty.Where(lookup => MultiLookupIds.Contains(lookup) || other.MultiLookupIds.Contains(lookup)).ToList(),
        NavigationIds = NavigationIds.Union(other.NavigationIds).ToList(),
        Followed = Followed.Union(other.Followed).ToList(),
    };

    /// <summary>Whether a row that was read for this holds what another reads too.</summary>
    public bool Covers(Selection other) =>
        Entity == other.Entity
        && other.Columns.All(Columns.Contains)
        && other.LookupIds.All(LookupIds.Concat(NavigationIds).Contains)
        && other.MultiLookupIds.Concat(other.Followed).All(MultiLookupIds.Concat(Followed).Contains);
}
