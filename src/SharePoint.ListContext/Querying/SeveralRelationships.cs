using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// What to say of a filter that follows more than one Relationship where no Server Join can. Which that is, the types of the properties tell
/// <see cref="PredicateTranslator"/> of some, and only the schema of the last List tells the planner of the others. What to do instead is the same for a
/// filter across one that a Reverse Walk cannot answer.
/// </summary>
internal static class SeveralRelationships
{
    /// <summary>How far the library goes. Of other columns SharePoint gives wrong answers through a join, and it joins across nothing but lookups of one item.</summary>
    public const string Limit = "the library filters across more than one Relationship only by lookups of one item, and only on a line of text, or the whole of a calculated one";

    /// <summary>
    /// How C# reads the id of the item that a navigation leads to, of an item in a variable. By a lookup it is the one that the lookup holds, in a property of its own if the
    /// Entity has one.
    /// </summary>
    public static string IdBehind(Relationship navigation, string item) =>
        navigation is SingleLookupRelationship { IdProperty: { } id }
            ? $"{item}.{id.Name}{(Nullable.GetUnderlyingType(id.PropertyType) is null ? "" : "!.Value")}"
            : $"{item}.{navigation.Navigation.Name}!.{navigation.Referenced.IdProperty.Name}";

    /// <summary>
    /// What to do instead: filter the List that the first of the Relationships leads to in a query of its own. It is also what to do where a Reverse Walk
    /// across one Relationship finds too much for a query that is ordered.
    /// </summary>
    public static string Instead(Relationship first)
    {
        var (navigation, id) = (first.Navigation.Name, first.Referenced.IdProperty.Name);
        return first switch
        {
            SingleLookupRelationship =>
                $"query {first.Referenced.Name} with that condition first, select the {id} of what it finds, and use ids.Contains({IdBehind(first, "i")}), " +
                $"with || i.{navigation} == null where the condition is also met without one",
            MultiLookupRelationship =>
                $"query {first.Referenced.Name} with that condition first, select the {id} of what it finds, and use i.{navigation}!.Any(one => ids.Contains(one.{id}))",
            LogicalRelationship logical =>
                $"query {first.Referenced.Name} with that condition first, select the {logical.ReferencedKey.Property.Name} of what it finds, without any null, and use " +
                $"keys.Contains(i.{logical.ReferencingKey.Property.Name})",
            _ => throw new InvalidOperationException($"Unknown Relationship {first}."),
        };
    }
}
