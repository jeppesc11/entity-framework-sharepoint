using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Leaves out what calculated columns hold of the items for which their formula fails (<see cref="FailedFormula"/>). Whoever may write an item can make it so, so the query does not
/// fail for all others: the column counts as empty there. The log warns of it once the run has ended, once for each column.
/// </summary>
/// <param name="context">The List Context that the query runs in.</param>
internal sealed class FailedFormulas(ListContext context)
{
    private static readonly Action<ILogger, string, string, Uri, int, int, Exception?> FormulaFails = LoggerMessage.Define<string, string, Uri, int, int>(
        LogLevel.Warning,
        new EventId(22, "FormulaFails"),
        "The formula of column '{Column}' in List {List} on Site {Site} fails for {Items} of the items that a query has read, the first of them item {First}. " +
        "They were read as if it were empty. Correct the items, or the formula.");

    /// <summary>The items it has left something out of, by the column, in the order that the query has met them. Many pages may reach the same item.</summary>
    private readonly List<(EntityModel Entity, string Column, int First, HashSet<int> Items)> _found = [];

    /// <summary>The value that a column holds of an item, or <c>null</c> if its formula fails for that.</summary>
    /// <param name="value">The value; <c>null</c> for none.</param>
    /// <param name="entity">The Entity of the item.</param>
    /// <param name="item">The item's id.</param>
    /// <param name="column">The column.</param>
    public object? LeaveOut(object? value, EntityModel entity, int item, string column)
    {
        if (value is not FailedFormula)
        {
            return value;
        }

        var known = _found.Find(found => found.Entity == entity && found.Column == column).Items;
        if (known is null)
        {
            _found.Add((entity, column, item, known = []));
        }

        known.Add(item);
        return null;
    }

    /// <summary>Writes a line to the log for each column that something was left out of.</summary>
    public void Warn()
    {
        foreach (var (entity, column, first, items) in _found)
        {
            FormulaFails(context.QueryLogger, column, entity.List.ToString(), context.SiteFor(entity.SiteRole), items.Count, first, null);
        }
    }
}
