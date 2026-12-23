namespace SharePoint.Lists.Scaffolding;

/// <summary>An Entity as it is about to be written: its List with every name and property type decided.</summary>
/// <param name="List">The List it is generated from.</param>
/// <param name="Name">The class's name.</param>
/// <param name="SetName">The name of its <c>ListSet</c> property on the List Context.</param>
/// <param name="Properties">A property per column of the List that is part of the model.</param>
internal sealed record ScaffoldedEntity(SelectedList List, string Name, string SetName, IReadOnlyList<ScaffoldedProperty> Properties);

/// <summary>A property mapped to a column, or the navigation property that follows a lookup column.</summary>
/// <param name="Column">The column.</param>
/// <param name="Name">The property's name.</param>
/// <param name="Type">The property's type.</param>
internal sealed record ScaffoldedProperty(ColumnSchema Column, string Name, PropertyType Type)
{
    /// <summary>For a navigation, the property next to it that holds the lookup's id or ids; <c>null</c> for any other property.</summary>
    public LookupIds? Ids { get; init; }
}

/// <summary>The property holding the id of the item a lookup column points at, or the ids.</summary>
/// <param name="Name">The property's name.</param>
/// <param name="Type">The property's type.</param>
internal sealed record LookupIds(string Name, PropertyType Type);
