using System.Xml.Linq;
using PnP.Core;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Refuses a query with more conditions than SharePoint takes, and says of one that SharePoint refused that it may have been. How many it takes, it does not document:
/// between 150 and 300 <c>!=</c> on a text (tried on a tenant), each of which is two, and nobody is known to have been answered with more than <see cref="Most"/>.
/// </summary>
internal static class ConditionLimit
{
    /// <summary>The most conditions that a query is sent with.</summary>
    public const int Most = 500;

    /// <summary>The most conditions that SharePoint is known to take in any query, so that an error to one with more may come of them.</summary>
    private const int Few = 100;

    /// <summary>What to write instead of many conditions, to end an error with.</summary>
    private static readonly string Instead =
        $"For \"one of these\", use Contains on a collection of the values, which is one condition for each {CamlWhere.MaxInValues} of them. " +
        "For \"none of these\", read the columns you need, and leave the items out in memory.";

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
            throw Passed(step.Entity, conditions);
        }
    }

    /// <summary>
    /// The error for a request that SharePoint refused, if it may be for its conditions; <c>null</c> if it has too few for that, or if the error is not about the query.
    /// </summary>
    public static NotSupportedException? MayBeWhy(PnPException error, QueryPlanStep step, string caml) =>
        PnPCoreQueryRefusals.IsOfTheQuery(error) && ConditionsIn(caml) is > Few and var conditions
            ? new NotSupportedException(
                $"SharePoint refused a query on List {step.List} on Site {step.Site} (Entity '{step.Entity.Name}'). It has {conditions} conditions, which may be more than " +
                $"SharePoint takes. {Instead} SharePoint's own error is the inner exception.",
                error)
            : null;

    /// <summary>How many conditions a request has as it is sent: each names one column.</summary>
    private static int ConditionsIn(string caml) => XElement.Parse(caml).Descendants("Where").Descendants("FieldRef").Count();

    /// <summary>The refusal of a filter with more conditions than the limit. It leaves the filter out, whose text would be as long.</summary>
    public static NotSupportedException Passed(EntityModel entity, int conditions) =>
        new($"The filter on Entity '{entity.Name}' has {conditions} conditions. SharePoint takes only some hundreds in one query, so one with more than {Most} is not sent. " +
            Instead);
}
