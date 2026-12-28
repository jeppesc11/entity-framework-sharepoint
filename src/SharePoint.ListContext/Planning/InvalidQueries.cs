using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Refuses, before any item is fetched, a query that only the schemas of its Lists tell is wrong, where SharePoint would answer
/// wrongly or with an error that says something else. A schema is loaded only for a query that may be one.
/// </summary>
internal static class InvalidQueries
{
    public static async Task ThrowIfInvalidAsync(LogicalQuery query, ListContext context, CancellationToken cancellationToken)
    {
        await ThrowIfOrderedByUserIdAsync(query, context, cancellationToken).ConfigureAwait(false);
        await ThrowIfColumnLackingAsync(query, context, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Refuses ordering by an <c>int</c> property mapped to a Person column, which holds a user id: SharePoint would sort
    /// by display name.
    /// </summary>
    private static async Task ThrowIfOrderedByUserIdAsync(LogicalQuery query, ListContext context, CancellationToken cancellationToken)
    {
        var root = query.Root;
        var ordered = root.Columns
            .Where(c => PropertyTypes.IsId(c.Property.PropertyType) && OrderingsSaid(query).Any(o => o.ColumnName == c.ColumnName))
            .ToList();
        if (ordered.Count == 0)
        {
            return;
        }

        var (_, _, schema) = await context.Metadata.GetAsync(root, cancellationToken).ConfigureAwait(false);
        foreach (var column in ordered.Where(c => schema.FindColumn(c.ColumnName)?.Type is FieldType.User))
        {
            throw QueryTranslator.PersonOrdering(root, column);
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

    /// <summary>What a query is to be ordered by, also where that is not asked for: AnyAsync would pass a query that ToListAsync refuses.</summary>
    private static IEnumerable<Ordering> OrderingsSaid(LogicalQuery query) => query.Orderings.Concat(query.OrderingsLeftOut);

    /// <summary>The columns a query orders by or filters on, and those its filter follows to another List.</summary>
    private static IEnumerable<(EntityModel Entity, string ColumnName)> ColumnsUsed(LogicalQuery query)
    {
        foreach (var ordering in OrderingsSaid(query))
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
