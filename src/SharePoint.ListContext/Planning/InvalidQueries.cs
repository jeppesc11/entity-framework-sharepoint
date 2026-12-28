using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Refuses, before any item is fetched, a query that only the schemas of its Lists tell is wrong, where SharePoint would answer
/// wrongly or with an error that says something else. A schema is loaded only for a query that may be one.
/// </summary>
internal static class InvalidQueries
{
    /// <param name="query">The query.</param>
    /// <param name="orderedSchema">The schema of the List it starts from, if it is ordered; <c>null</c> if that is not known.</param>
    /// <param name="context">The List Context to run it in.</param>
    /// <param name="cancellationToken">Cancels the metadata requests.</param>
    public static async Task ThrowIfInvalidAsync(LogicalQuery query, ListSchema? orderedSchema, ListContext context, CancellationToken cancellationToken)
    {
        if (orderedSchema is not null)
        {
            ThrowIfOrderedWrongly(query, orderedSchema);
        }

        await ThrowIfColumnLackingAsync(query, context, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Refuses ordering by an <c>int</c> property mapped to a Person column, which holds a user id: SharePoint would sort
    /// by display name. So it does ordering by a text of several lines: SharePoint would give the items in no order, without an error (verified on a tenant).
    /// </summary>
    private static void ThrowIfOrderedWrongly(LogicalQuery query, ListSchema schema)
    {
        foreach (var column in query.Root.Columns.Where(column => query.OrderingsSaid.Any(ordering => ordering.ColumnName == column.ColumnName)))
        {
            switch (schema.FindColumn(column.ColumnName)?.Type)
            {
                case FieldType.User when PropertyTypes.IsId(column.Property.PropertyType):
                    throw QueryTranslator.PersonOrdering(query.Root, column);
                case FieldType.Note when column.Property.PropertyType == typeof(string):
                    throw QueryTranslator.LinesOrdering(query.Root, column);
            }
        }
    }

    /// <summary>
    /// Refuses a filter on, or an ordering by, an Optional Column the Site lacks, also one that a filter follows to another
    /// List: SharePoint refuses such a query too, but says that field types are not installed properly (verified on a tenant).
    /// </summary>
    private static async Task ThrowIfColumnLackingAsync(LogicalQuery query, ListContext context, CancellationToken cancellationToken)
    {
        foreach (var (entity, columnName) in ColumnsUsed(query).Where(u => u.Entity.OptionalColumns.Contains(u.ColumnName)).Distinct())
        {
            if (!await context.HasColumnAsync(entity, columnName, cancellationToken).ConfigureAwait(false))
            {
                throw new InvalidOperationException(
                    $"The query on Entity '{query.Root.Name}' filters on or orders by column '{columnName}', an Optional Column that List " +
                    $"{entity.List} on Site {context.SiteFor(entity.SiteRole)} (Site Role {entity.SiteRole}) lacks. Ask HasColumnAsync first, " +
                    "and leave the condition out where it is false.");
            }
        }
    }

    /// <summary>The columns a query orders by or filters on, and those its filter follows to another List.</summary>
    private static IEnumerable<(EntityModel Entity, string ColumnName)> ColumnsUsed(LogicalQuery query)
    {
        foreach (var ordering in query.OrderingsSaid)
        {
            yield return (query.Root, ordering.ColumnName);
        }

        foreach (var column in query.Filter?.Columns ?? [])
        {
            yield return (column.Via?.Referenced ?? query.Root, column.ColumnName);
            foreach (var relationship in column.Followed)
            {
                yield return (relationship.Referencing, relationship switch
                {
                    LookupRelationship lookup => lookup.LookupColumn,
                    LogicalRelationship logical => logical.ReferencingKey.ColumnName,
                    _ => throw new InvalidOperationException($"Unknown Relationship {relationship}."),
                });
            }
        }
    }
}
