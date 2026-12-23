using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Types the values a filter compares by the schema of the List it runs on, where the type of a property does not tell: an enum
/// may map to a Choice or a Text column, an <c>int</c> hold a number or a user id, an <c>IFieldLookupValue</c> be a lookup's or a
/// person's, and a day is some instants in the Site's time zone. SharePoint finds nothing for a value typed wrongly, without an error.
/// The schema is loaded only for these.
/// </summary>
internal static class SchemaTypes
{
    /// <summary>
    /// A filter on an Entity's own List, typed: the values compared with an enum property of a Choice column as
    /// <c>Choice</c>, but of a Text or Note column as <c>Text</c>; a column of numbers is refused. An <c>int</c> property's of
    /// a Person column is a user id, compared by id (<c>LookupId="TRUE"</c>) as a lookup id is, of any other column a number.
    /// Whether a lookup read as a value is empty is asked by id too, unless it is one that holds none
    /// (<see cref="ColumnSchema.IsDependentLookup"/>). A condition on a <see cref="DateOnly"/> property becomes one on the instants its days
    /// begin and end at. A column of a related Entity is left as it is: a Server Join projects it, or a Reverse Walk types it on its own List.
    /// </summary>
    public static async Task<Filter> TypeAsync(Filter filter, EntityModel entity, ListContext context, CancellationToken cancellationToken)
    {
        if (!filter.Columns.Any(c => IsOwnChoice(c) || IsOwnInt(c) || IsOwnDay(c) || IsOwnValue(c)))
        {
            return filter;
        }

        var (site, _, schema) = await context.Metadata.GetAsync(entity, cancellationToken).ConfigureAwait(false);
        if (filter.Columns.Any(IsOwnDay))
        {
            entity.CheckDays(schema, site);
            var zone = await context.Gateway.GetTimeZoneAsync(site, cancellationToken).ConfigureAwait(false);
            filter = filter.MapLeaves(leaf => IsOwnDay(leaf.Column) ? ByInstant(leaf, zone) : leaf);
        }

        return filter.MapColumns(column => Typed(column, schema.FindColumn(column.ColumnName), entity, site));
    }

    /// <summary>
    /// The column a key property of a Logical Relationship maps to, with the type of its values: as a filter on the property
    /// compares it, so an <c>int</c> on a Person column by user id: compared as a number, SharePoint finds nothing, without an
    /// error (verified on a tenant).
    /// </summary>
    public static async Task<FilterColumn> KeyColumnAsync(EntityModel entity, KeyProperty key, ListContext context, CancellationToken cancellationToken)
    {
        if (key.ColumnName == EntityModel.KeyColumnName)
        {
            return FilterColumn.Id;
        }

        var keyType = PropertyTypes.WithoutNull(key.Property.PropertyType);
        var column = new FilterColumn(key.ColumnName, keyType == typeof(string) ? ValueKind.Text : ValueKind.Number, IsNullable: true)
        {
            MayBeUserId = PropertyTypes.IsId(keyType),
        };
        var typed = await TypeAsync(new NullFilter(column, IsNull: false), entity, context, cancellationToken).ConfigureAwait(false);
        return typed.Columns.Single();
    }

    private static bool IsOwnChoice(FilterColumn column) => column is { Kind: ValueKind.Choice, Via: null };

    private static bool IsOwnInt(FilterColumn column) => column is { Kind: ValueKind.Number, MayBeUserId: true, Via: null };

    private static bool IsOwnDay(FilterColumn column) => column is { Kind: ValueKind.Day, Via: null };

    private static bool IsOwnValue(FilterColumn column) => column is { MayBeLookup: true, Via: null };

    private static FilterColumn Typed(FilterColumn column, ColumnSchema? found, EntityModel entity, Uri site) =>
        found?.Type switch
        {
            // A choice's name matches no number: SharePoint would be asked for what the column cannot hold.
            FieldType.Number or FieldType.Currency or FieldType.Integer or FieldType.Counter when IsOwnChoice(column) =>
                throw new InvalidOperationException(
                    $"Property '{entity.Name}.{entity.Columns.First(c => c.ColumnName == column.ColumnName).Property.Name}' of enum type {column.EnumType!.Name} " +
                    $"maps to {found.Type} column '{column.ColumnName}' of List {entity.List} on Site {site}, but an enum holds " +
                    "a choice by its name. Map the column to a number."),
            FieldType.Text or FieldType.Note when IsOwnChoice(column) => column with { Kind = ValueKind.Text },
            FieldType.User when IsOwnInt(column) => column with { Kind = ValueKind.Lookup, LookupId = true },
            FieldType.Lookup when IsOwnValue(column) && !found.IsDependentLookup => column with { LookupId = true },
            _ => column,
        };

    /// <summary>
    /// A condition on days as one on instants. A date-only column may hold any instant of its day (verified on a tenant), so a day is all
    /// of them, from its first up to the next day's first.
    /// </summary>
    private static Filter ByInstant(ColumnFilter condition, SiteTimeZone zone) =>
        condition switch
        {
            ComparisonFilter { Value: DateOnly day } comparison => Compare(comparison.Operator, comparison.Column, day, zone),
            InFilter days => Filter.AnyOf([.. days.Values.Distinct().Select(day => Compare(ComparisonOperator.Eq, days.Column, (DateOnly)day, zone))]),
            _ => condition with { Column = condition.Column with { Kind = ValueKind.DateTime } },
        };

    private static Filter Compare(ComparisonOperator op, FilterColumn column, DateOnly day, SiteTimeZone zone)
    {
        var (start, end) = (zone.StartOf(day), zone.EndOf(day));
        return op switch
        {
            ComparisonOperator.Eq => new AndFilter(At(ComparisonOperator.Geq, start), At(ComparisonOperator.Lt, end)),
            ComparisonOperator.Neq => new OrFilter(At(ComparisonOperator.Lt, start), At(ComparisonOperator.Geq, end)),
            ComparisonOperator.Lt => At(ComparisonOperator.Lt, start),
            ComparisonOperator.Leq => At(ComparisonOperator.Lt, end),
            ComparisonOperator.Gt => At(ComparisonOperator.Geq, end),
            ComparisonOperator.Geq => At(ComparisonOperator.Geq, start),
            _ => throw new InvalidOperationException($"{op} does not compare days."),
        };

        ComparisonFilter At(ComparisonOperator at, DateTime instant) => new(at, column with { Kind = ValueKind.DateTime }, instant);
    }
}
