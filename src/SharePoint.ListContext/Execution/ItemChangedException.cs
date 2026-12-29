namespace SharePoint.Lists.Execution;

/// <summary>
/// Somebody changed an item while a query read it, in what the query goes on by from there. What it returned would be of one version of the item, and lead where another does. A query
/// that has shown nobody anything yet starts over (<see cref="QueryAttempts{TEntity}"/>). For any other the caller gets an <see cref="InvalidOperationException"/> with the same message.
/// </summary>
internal sealed class ItemChangedException(string message) : Exception(message);
