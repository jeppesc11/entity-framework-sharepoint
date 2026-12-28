using Microsoft.Extensions.Logging;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Execution;

/// <summary>
/// Leaves out the keys of Logical Relationships that no request can carry (<see cref="UnsendableText"/>), such as a number with a control character. Whoever may write an item can give it
/// such a key, so the query does not fail for all others: the item leads to nothing, and nothing leads to it, as if its key were empty. The log warns of it, once for each run of a query.
/// </summary>
/// <param name="context">The List Context that the query runs in.</param>
internal sealed class UnsendableKeys(ListContext context)
{
    private static readonly Action<ILogger, int, string, Uri, string, string, Exception?> LeftOutKey = LoggerMessage.Define<int, string, Uri, string, string>(
        LogLevel.Warning,
        new EventId(20, "LeftOutKey"),
        "Item {Item} of List {List} on Site {Site} counts as one without a key: the text in its column '{Column}' has the character {Character}, " +
        "which no request to SharePoint can carry. Take that character out of the item.");

    /// <summary>The items it has warned of. Many pages may reach the same one, and several Relationships may go by the same column.</summary>
    private readonly HashSet<(EntityModel Entity, int Item, string Column)> _warned = [];

    /// <summary>The key that an item holds, or <c>null</c> if it holds none that can be sent.</summary>
    /// <param name="key">The key; <c>null</c> for none.</param>
    /// <param name="entity">The Entity of the item.</param>
    /// <param name="item">The item's id.</param>
    /// <param name="column">The column with the key.</param>
    public object? LeaveOut(object? key, EntityModel entity, int item, string column)
    {
        if (key is not string text || UnsendableText.In(text) is not { } character)
        {
            return key;
        }

        if (_warned.Add((entity, item, column)))
        {
            LeftOutKey(context.QueryLogger, item, entity.List.ToString(), context.SiteFor(entity.SiteRole), column, UnsendableText.NameOf(character), null);
        }

        return null;
    }
}
