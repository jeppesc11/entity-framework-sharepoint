namespace SharePoint.Lists;

/// <summary>
/// The library refuses a change of a <see cref="ListContext.SaveChangesAsync"/> that the application can correct: with another value, or by registering it in another way. Nothing was
/// sent, the other changes neither, and all of them are still registered. A save ends at the first change that is refused.
/// </summary>
/// <remarks>
/// What no value can correct is an <see cref="InvalidOperationException"/> of no more special type: a List Context that is not set up, a save that is running already, an Unknown
/// Outcome that is not resolved, and a model that does not fit the List, such as a column that is not there or that the library does not write. What SharePoint refuses is in a
/// <see cref="SaveChangesException"/>.
/// </remarks>
public sealed class InvalidChangeException : InvalidOperationException
{
    /// <summary>Makes what a save throws, also for an application's own tests: <c>new InvalidChangeException(order, nameof(Order.Stage), "No such stage.")</c>.</summary>
    /// <param name="entity">The Entity the change was registered for.</param>
    /// <param name="propertyName">The property that is wrong, or <c>null</c> if it is none.</param>
    /// <param name="message">What is wrong, and what to do about it.</param>
    public InvalidChangeException(object entity, string? propertyName, string message)
        : base(message)
    {
        ArgumentNullException.ThrowIfNull(entity);
        ArgumentNullException.ThrowIfNull(message);
        Entity = entity;
        PropertyName = propertyName;
    }

    /// <summary>The Entity the change was registered for, as the application has it. Of two changes for one item it is that of the later one.</summary>
    public object Entity { get; }

    /// <summary>
    /// The property of the <see cref="Entity"/> that is wrong, such as <c>Stage</c>; <c>null</c> if it is none, as with two changes for one item. It is the navigation if that does not
    /// point where the id says, and the property mapped with <see cref="EntityTypeBuilder{TEntity}.HasVersion"/>, if there is one, if the version of the item is not known.
    /// </summary>
    public string? PropertyName { get; }
}
