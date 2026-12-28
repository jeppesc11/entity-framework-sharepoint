using System.Xml.Linq;
using PnP.Core;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Refuses a query with more conditions than SharePoint takes, and says of one that SharePoint refused that it may have been. How many it takes, it does not document. On a
/// tenant it answered 1,000 that compare with a value, if they were not nested too deep (<see cref="CamlWhere.NotTooDeep"/>), and refused 1,500. What <c>In</c>s hold counts too:
/// it answered <see cref="Most"/> conditions beside 1,500 values, and refused 1,000 beside them. A condition on an id that a column holds several of costs more: it answered 308, and
/// refused 312. What was sent once is not refused for that: the error to it says so.
/// </summary>
internal static class ConditionLimit
{
    /// <summary>The most conditions that a query is sent with.</summary>
    public const int Most = 500;

    /// <summary>
    /// The most conditions that SharePoint takes in any query, so that an error to one with more may come of them.
    /// </summary>
    private const int Few = 100;

    /// <summary>What to write instead of many conditions, to end an error with.</summary>
    private static readonly string Instead =
        $"For \"one of these\", use Contains on a collection of the values, which is one condition for each {CamlWhere.MaxInValues} of them. " +
        "For \"none of these\", read the columns you need, and leave the items out in memory.";

    /// <summary>What to write instead where it is days that make the conditions many.</summary>
    private const string InsteadOfDays =
        "Most are of days. Days that follow each other are two conditions together, also in a Contains on a list of them, and each other day is two of its own. Ask for all " +
        "from the first day to the last, as in o.Due >= first && o.Due <= last, and leave out in memory those that you do not want, or ask for fewer days at a time.";

    /// <summary>How many conditions SharePoint takes on ids of a column that holds several.</summary>
    private const string FewOfSeveralIds = "SharePoint takes some 300 conditions on ids of such a column in one query. ";

    /// <summary>What to write instead where it is the values that a column with several is to hold none of.</summary>
    private static string InsteadOfNoneOfSeveral(string column, bool byId) =>
        $"Most are values of which column '{column}', which holds several, is to hold none. {(byId ? FewOfSeveralIds : "")}Read the columns you need, and leave the items out in memory.";

    /// <summary>
    /// What to write instead where it is the values that a column with several is asked for one of. A <c>Contains</c> on a collection of them is there already, but only one such
    /// <c>In</c> may be sent, and only beside conditions that must all hold (<see cref="CamlWhere"/>).
    /// </summary>
    private static string InsteadOfSeveral(string column, bool byId) =>
        $"Most are values that column '{column}', which holds several, is asked for one of. Each is a condition: of choices always, and of ids beside ||, beside a condition on " +
        $"another related item, or where a related item is asked for one of more than {CamlWhere.MaxInValues}. {(byId ? FewOfSeveralIds : "")}Ask for fewer values at a time, or for the ids in a query of their own.";

    /// <summary>
    /// Refuses a filter that has too many conditions already as it is translated, before anything is sent for it, and before anything goes down into those that
    /// are nested in each other, which would use up the stack.
    /// </summary>
    public static void ThrowIfPassed(EntityModel entity, Filter filter)
    {
        if (filter.Leaves.Count() is > Most and var conditions)
        {
            throw Passed(entity, conditions);
        }
    }

    /// <summary>
    /// Refuses a step whose request has too many conditions, once it is planned. Some are sent as several, as a day is that a date is compared with, or one of some
    /// choices, and only the CAML tells of all.
    /// </summary>
    public static void ThrowIfPassed(QueryPlanStep step)
    {
        if (ConditionsIn(step.Caml) is > Most and var conditions)
        {
            throw Passed(step.Entity, conditions, InsteadOf(step.Entity, step.Caml, conditions));
        }
    }

    /// <summary>
    /// The error for a request that SharePoint refused, if it may be for its conditions, or for the values that they name; <c>null</c> if it has too few for that, or if the error is
    /// not about the query.
    /// </summary>
    public static NotSupportedException? MayBeWhy(PnPException error, QueryPlanStep step, string caml) =>
        PnPCoreQueryRefusals.IsOfTheQuery(error) && TooMuchIn(step.Entity, caml) is { } why
            ? new NotSupportedException(
                $"SharePoint refused a query on List {step.List} on Site {step.Site} (Entity '{step.Entity.Name}'). {why} SharePoint's own error is the inner exception.",
                error)
            : null;

    /// <summary>What may be more in a request than SharePoint takes, and what to do about it; <c>null</c> for nothing.</summary>
    private static string? TooMuchIn(EntityModel entity, string caml)
    {
        var where = XElement.Parse(caml).Descendants("Where").Elements().SingleOrDefault();
        if (where is not null && CamlWhere.DepthOf(where) + 1 is > CamlWhere.Deepest and var deep)
        {
            return $"Its conditions are nested {deep} deep, more than the {CamlWhere.Deepest} that SharePoint takes: && and || are joined by turns there. A chain of one of them may be " +
                "longer. Join the filter otherwise, as (a && b) || (a && c) in place of a && (b || c), or ask in several queries, and put together what they find in memory.";
        }

        if (where?.Descendants("Value").Count() is > CamlWhere.MostValues and var values)
        {
            return $"It names {values} values, which may be more than SharePoint takes: SharePoint takes some 1,500 texts or 2,000 ids in one query. Ask for fewer in each of several " +
                "queries, and put together, and in order, what they find in memory.";
        }

        return ConditionsIn(caml) is > Few and var conditions
            ? $"It has {conditions} conditions, which may be more than SharePoint takes. {InsteadOf(entity, caml, conditions)}"
            : null;
    }

    /// <summary>How many conditions a request has as it is sent: each names one column.</summary>
    private static int ConditionsIn(string caml) => XElement.Parse(caml).Descendants("Where").Descendants("FieldRef").Count();

    /// <summary>What to write instead of a request with many conditions, by what most of them are.</summary>
    private static string InsteadOf(EntityModel entity, string caml, int conditions)
    {
        if (2 * RangesIn(caml) > conditions / 2)
        {
            return InsteadOfDays;
        }

        return SeveralAskedForOneOf(entity, caml, conditions) switch
        {
            ("Neq", var column, var byId) => InsteadOfNoneOfSeveral(column, byId),
            (_, var column, var byId) => InsteadOfSeveral(column, byId),
            null => Instead,
        };
    }

    /// <summary>The column with several values that more than half of the conditions ask for one, or for all but one, and whether by its ids; <c>null</c> for none.</summary>
    private static (string Operator, string Column, bool ById)? SeveralAskedForOneOf(EntityModel entity, string caml, int conditions) =>
        XElement.Parse(caml).Descendants("Where").Descendants("FieldRef")
            .Select(field => (Operator: field.Parent!.Name.LocalName, Column: field.Attribute("Name")!.Value, ById: field.Attribute("LookupId") is not null))
            .Where(asked => asked.Operator is "Eq" or "Neq" && HoldsSeveral(entity, asked.Column))
            .GroupBy(asked => asked)
            .Where(asked => asked.Count() > conditions / 2)
            .Select(asked => ((string, string, bool)?)asked.Key)
            .FirstOrDefault();

    private static bool HoldsSeveral(EntityModel entity, string columnName) =>
        entity.Lookups.Any(lookup => lookup.HoldsSeveral && lookup.LookupColumn == columnName)
        || entity.Columns.Any(column => column.ColumnName == columnName && (PropertyTypes.IsTextList(column.Property.PropertyType) || PropertyTypes.IsIdList(column.Property.PropertyType)));

    /// <summary>How often a request asks for the time from one instant up to another, which is how it asks for days (<see cref="SchemaTypes"/>).</summary>
    private static int RangesIn(string caml) =>
        XElement.Parse(caml).Descendants("Where").Descendants("And").Count(and =>
            and.Elements().ToList() is [{ Name.LocalName: "Geq" } from, { Name.LocalName: "Lt" } to]
            && from.Element("Value")?.Attribute("Type")?.Value == nameof(ValueKind.DateTime)
            && XNode.DeepEquals(from.Element("FieldRef"), to.Element("FieldRef")));

    /// <summary>The refusal of a filter with more conditions than the limit. It leaves the filter out, whose text would be as long.</summary>
    public static NotSupportedException Passed(EntityModel entity, int conditions) => Passed(entity, conditions, Instead);

    private static NotSupportedException Passed(EntityModel entity, int conditions, string instead) =>
        new($"The filter on Entity '{entity.Name}' has {conditions} conditions. SharePoint takes a limited number in one query, so one with more than {Most} is not sent. " +
            instead);
}
