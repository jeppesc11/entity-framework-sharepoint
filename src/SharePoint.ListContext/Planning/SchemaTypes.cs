using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Metadata;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Types the values a filter compares by the schema of the List it runs on, where the type of a property does not tell: an enum
/// may map to a Choice or a Text column, an <c>int</c> hold a number or a user id, an <c>IFieldLookupValue</c> be a lookup's or a
/// person's, a text be what a formula gives, and a day is some instants in the Site's time zone. SharePoint finds nothing for a value typed wrongly, without an error.
/// The schema is loaded only for these, and to tell whether a column has the choice that it is asked for (<see cref="LackedChoice"/>).
/// </summary>
internal static class SchemaTypes
{
    /// <summary>
    /// A filter on an Entity's own List, typed: the values compared with an enum property of a Choice column as
    /// <c>Choice</c>, but of a Text or Note column as <c>Text</c>; a column of numbers is refused. An <c>int</c> property's of
    /// a Person column is a user id, compared by id (<c>LookupId="TRUE"</c>) as a lookup id is, of any other column a number.
    /// Whether a lookup read as a value is empty is asked by id too, unless it is one that holds none
    /// (<see cref="ColumnSchema.IsDependentLookup"/>). A text of a calculated column is what its formula gives (<see cref="ValueKind.Calculated"/>).
    /// A condition on a <see cref="DateOnly"/> property becomes one on the instants its days
    /// begin and end at. A column of a related Entity is left as it is: a Server Join projects it, or a Reverse Walk types it on its own List.
    /// </summary>
    /// <param name="filter">The filter.</param>
    /// <param name="entity">The Entity.</param>
    /// <param name="context">The List Context that the query runs in.</param>
    /// <param name="isToRun">
    /// Whether the query is about to run, which takes the schema anyway. Whoever only asks for the plan of a filter on text may do so without a connection, and gets it as for a line of text.
    /// </param>
    /// <param name="cancellationToken">Cancels loading the schema.</param>
    /// <returns>The filter, and the List's schema; <c>null</c> if the filter does not take it, or if it is not known.</returns>
    public static async Task<(Filter Filter, ListSchema? Schema)> TypeAsync(Filter filter, EntityModel entity, ListContext context, bool isToRun, CancellationToken cancellationToken)
    {
        var takesSchema = filter.Columns.Any(c => IsOwnChoice(c) || IsOwnInt(c) || IsOwnDay(c) || IsOwnValue(c));
        if (!takesSchema && !filter.Columns.Any(IsOwnText) && !filter.Leaves.Any(LackedChoice.MayBeOfOne))
        {
            return (filter, null);
        }

        ListMetadata list;
        try
        {
            list = await context.Metadata.GetAsync(entity, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception) when (!takesSchema && !isToRun && !cancellationToken.IsCancellationRequested)
        {
            return (filter, null);
        }

        var (site, _, schema) = list;
        if (filter.Columns.Any(IsOwnDay))
        {
            entity.CheckDays(schema, site);
            var zone = await context.Gateway.GetTimeZoneAsync(site, cancellationToken).ConfigureAwait(false);
            filter = filter.MapLeaves(leaf => IsOwnDay(leaf.Column) ? ByInstant(leaf, zone) : leaf);
        }

        var typed = filter.MapLeaves(leaf => Typed(TextOf(leaf.Column, schema), schema.FindColumn(leaf.Column.ColumnName), entity, site) is var column && column.LookupId && !leaf.Column.LookupId
            ? OnUserId(leaf, column)
            : leaf with { Column = column });
        return (typed, schema);
    }

    /// <summary>
    /// A condition on a number as one on a user id. Nobody has the id 0, so that stands for a value that is no id (<see cref="PossibleValues"/>). What matches nothing cannot:
    /// a condition on a related Entity then asks whether there is one.
    /// </summary>
    private static ColumnFilter OnUserId(ColumnFilter condition, FilterColumn column) =>
        condition switch
        {
            ComparisonFilter { Operator: var op, Value: var value } => PossibleValues.Compared(op, column, value) as ComparisonFilter ?? new ComparisonFilter(op, column, 0),
            InFilter { Values: var values } => new InFilter(column, PossibleValues.Among(column, values) is { Count: > 0 } ids ? ids : [0]),
            _ => condition with { Column = column },
        };

    /// <summary>A column of a List as a condition on text asks for it: one whose formula gives the text may hold a number in its place (<see cref="ValueKind.Calculated"/>).</summary>
    public static FilterColumn TextOf(FilterColumn column, ListSchema schema) =>
        IsOwnText(column) && schema.FindColumn(column.ColumnName)?.Type is FieldType.Calculated ? column with { Kind = ValueKind.Calculated } : column;

    /// <summary>
    /// The column a key property of a Logical Relationship maps to, with the type of its values: as a filter on the property
    /// compares it, so an <c>int</c> on a Person column by user id: compared as a number, SharePoint finds nothing, without an
    /// error (verified on a tenant). Whether a formula gives a text is looked up only when there are keys to ask for (<see cref="KeyedFetch.From"/>): a query whose keys lead nowhere then
    /// needs nothing of their Site.
    /// </summary>
    public static async Task<FilterColumn> KeyColumnAsync(EntityModel entity, KeyProperty key, ListContext context, CancellationToken cancellationToken)
    {
        if (key.ColumnName == EntityModel.KeyColumnName)
        {
            return FilterColumn.Id;
        }

        var keyType = PropertyTypes.WithoutNull(key.Property.PropertyType);
        var column = new FilterColumn(key.ColumnName, keyType == typeof(string) ? ValueKind.Text : ValueKind.Number)
        {
            MayBeUserId = PropertyTypes.IsId(keyType),
        };
        if (keyType == typeof(string))
        {
            return column;
        }

        var (typed, _) = await TypeAsync(new NullFilter(column, IsNull: false), entity, context, isToRun: true, cancellationToken).ConfigureAwait(false);
        return typed.Columns.Single();
    }

    private static bool IsOwnChoice(FilterColumn column) => column is { Kind: ValueKind.Choice, Via: null };

    private static bool IsOwnInt(FilterColumn column) => column is { Kind: ValueKind.Number, MayBeUserId: true, Via: null };

    private static bool IsOwnDay(FilterColumn column) => column is { Kind: ValueKind.Day, Via: null };

    private static bool IsOwnValue(FilterColumn column) => column is { MayBeLookup: true, Via: null };

    private static bool IsOwnText(FilterColumn column) => column is { Kind: ValueKind.Text, HoldsSeveral: false, Via: null };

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
    /// of them, from its first up to the next day's first, and days that follow each other are all from the first day's first up to where the last one ends.
    /// </summary>
    private static Filter ByInstant(ColumnFilter condition, SiteTimeZone zone) =>
        condition switch
        {
            ComparisonFilter { Value: DateOnly day } comparison => Compare(comparison.Operator, comparison.Column, day, zone),
            InFilter days => Filter.AnyOf([.. RunsOf(days.Values.Cast<DateOnly>()).Select(run => Within(days.Column, run.First, run.Last, zone))]),
            _ => condition with { Column = condition.Column with { Kind = ValueKind.DateTime } },
        };

    /// <summary>The runs of days that follow each other among some days, in the order of time.</summary>
    private static List<(DateOnly First, DateOnly Last)> RunsOf(IEnumerable<DateOnly> days)
    {
        var runs = new List<(DateOnly First, DateOnly Last)>();
        foreach (var day in days.Distinct().Order())
        {
            if (runs is [.., var run] && day.DayNumber == run.Last.DayNumber + 1)
            {
                runs[^1] = run with { Last = day };
            }
            else
            {
                runs.Add((day, day));
            }
        }

        return runs;
    }

    private static AndFilter Within(FilterColumn column, DateOnly first, DateOnly last, SiteTimeZone zone) =>
        new(At(ComparisonOperator.Geq, column, zone.StartOf(first)), At(ComparisonOperator.Lt, column, zone.EndOf(last)));

    private static Filter Compare(ComparisonOperator op, FilterColumn column, DateOnly day, SiteTimeZone zone)
    {
        var (start, end) = (zone.StartOf(day), zone.EndOf(day));
        return op switch
        {
            ComparisonOperator.Eq => Within(column, day, day, zone),
            ComparisonOperator.Neq => new OrFilter(At(ComparisonOperator.Lt, column, start), At(ComparisonOperator.Geq, column, end)),
            ComparisonOperator.Lt => At(ComparisonOperator.Lt, column, start),
            ComparisonOperator.Leq => At(ComparisonOperator.Lt, column, end),
            ComparisonOperator.Gt => At(ComparisonOperator.Geq, column, end),
            ComparisonOperator.Geq => At(ComparisonOperator.Geq, column, start),
            _ => throw new InvalidOperationException($"{op} does not compare days."),
        };
    }

    private static ComparisonFilter At(ComparisonOperator op, FilterColumn column, DateTime instant) =>
        new(op, column with { Kind = ValueKind.DateTime }, instant);
}
