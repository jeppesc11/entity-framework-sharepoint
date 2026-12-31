using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// A choice column of which a filter asks for nothing but what is not among its choices, as where <c>Planned</c> is called <c>Planlagt</c> on one of many Sites. SharePoint finds
/// nothing then, without an error. It is no error of the library's either: an item keeps a choice that was taken off its column.
/// </summary>
/// <param name="Property">The property that the filter names.</param>
/// <param name="ColumnName">The column's internal name.</param>
/// <param name="Choices">The choices that it does have.</param>
internal sealed record LackedChoice(string Property, string ColumnName, IReadOnlyList<string> Choices)
{
    /// <summary>The columns that a filter on an Entity's own List asks so of.</summary>
    /// <param name="filter">The filter.</param>
    /// <param name="entity">The Entity.</param>
    /// <param name="schema">The List's schema.</param>
    public static IReadOnlyList<LackedChoice> In(Filter filter, EntityModel entity, ListSchema schema) =>
        [.. filter.Leaves
            .Where(MayBeOfOne)
            .GroupBy(leaf => leaf.Column.ColumnName)
            .Select(asked => Of(asked.Key, asked.SelectMany(leaf => leaf.ComparedWith()), entity, schema))
            .OfType<LackedChoice>()];

    /// <summary>
    /// Whether a condition may ask for a choice, which takes the schema to tell. One that leaves out a choice finds what it should where there is none, and one on a part of a text
    /// names no choice.
    /// </summary>
    public static bool MayBeOfOne(ColumnFilter condition) =>
        condition is InFilter or ComparisonFilter { Operator: ComparisonOperator.Eq } &&
        condition.Column is { Kind: ValueKind.Text or ValueKind.Choice, Via: null };

    /// <summary>
    /// One choice among those asked for is enough. An enum may keep the name of a choice from before it was renamed (<see cref="EnumChoices"/>), and code for many Sites may ask for
    /// what each of them calls it.
    /// </summary>
    private static LackedChoice? Of(string columnName, IEnumerable<object> asked, EntityModel entity, ListSchema schema)
    {
        if (schema.FindColumn(columnName) is not { Type: FieldType.Choice or FieldType.MultiChoice, Choices: { Count: > 0 } choices, FillInChoice: false })
        {
            return null;
        }

        // What SharePoint may take for a choice on some Site is not said to be none.
        var held = choices.ToHashSet<object>(KeyComparer.ButForIgnored);
        return asked.Any(held.Contains) ? null : new(entity.Columns.First(column => column.ColumnName == columnName).Property.Name, columnName, choices);
    }
}
