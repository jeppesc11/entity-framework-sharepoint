using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Refuses a filter that compares with NaN or infinity. No column holds one, and what SharePoint finds for them nobody has tried. To find what C# would is no better: they
/// mostly come from a calculation that went wrong.
/// </summary>
internal static class NotFiniteNumbers
{
    /// <summary>Refuses a translated filter, which has only the conditions that count: one that a guard decides against is not in it.</summary>
    public static void ThrowIfIn(EntityModel entity, Filter filter)
    {
        if (filter.Leaves.FirstOrDefault(condition => condition.ComparedWith().Any(NumberColumns.IsNotFinite)) is { } refused)
        {
            throw new NotSupportedException(
                $"The filter on Entity '{entity.Name}' compares column '{refused.Column.ColumnName}' with NaN or infinity, which no column holds. " +
                "Compare with a finite number, and leave the condition out where there is no limit.");
        }
    }
}
