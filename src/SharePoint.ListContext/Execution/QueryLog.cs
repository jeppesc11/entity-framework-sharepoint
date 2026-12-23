using Microsoft.Extensions.Logging;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// What a query writes to the log once it has run, however its run ended. At Information level that is a line with the requests it took, what
/// SharePoint joined in them, and what the library fetched or filtered separately, with why (ADR 0008). At Debug level it is the Query Plan, which
/// alone has the values that the query filters on.
/// </summary>
/// <param name="logger">The logger.</param>
/// <param name="listContext">The name of the List Context.</param>
internal sealed class QueryLog(ILogger logger, string listContext)
{
    private static readonly Action<ILogger, string, string, Exception?> RanQuery = LoggerMessage.Define<string, string>(
        LogLevel.Debug,
        new EventId(1, "RanQuery"),
        "Ran a query of List Context {ListContext} with Query Plan:" + Environment.NewLine + "{QueryPlan}");

    private static readonly Action<ILogger, string, int, string, Exception?> SentRequests = LoggerMessage.Define<string, int, string>(
        LogLevel.Information,
        new EventId(8, "SentRequests"),
        "Ran a query on List {List}. Requests sent: {Requests}.{How}");

    /// <summary>Writes what a query came to. The text of a message is only built when it is written.</summary>
    /// <param name="plan">Its plan as it ran.</param>
    public void Ran(QueryPlan plan)
    {
        // One that asks for no items, or fails before it asks for any, sends nothing to tell of.
        if (plan.Requests is { } requests and > 0 && logger.IsEnabled(LogLevel.Information))
        {
            SentRequests(logger, plan.Root.List.ToString(), requests, How(plan), null);
        }

        if (logger.IsEnabled(LogLevel.Debug))
        {
            RanQuery(logger, listContext, plan.ToString(), null);
        }
    }

    /// <summary>What SharePoint joined, and what took requests of its own; empty for a query on one List alone.</summary>
    private static string How(QueryPlan plan)
    {
        // A step fetched by key sends nothing if the items before it hold no key.
        var steps = plan.Steps.Where(step => step.Chunks is not 0).ToList();
        var joined = steps.SelectMany(step => step.Joins).Select(join => join.Navigation).ToList();
        return (joined.Count == 0 ? "" : $" Joined by SharePoint: {string.Join(", ", joined)}.") +
            Separately("Fetched", steps.OfType<KeyedStep>().SelectMany(step => step.Fills.Filled.Select(what => (what, step.Fills.Why))).Concat(steps.SelectMany(FetchedApart))) +
            Separately("Filtered", steps.OfType<ReverseWalkStep>().Select(walk => (walk.Navigation, walk.Why)));
    }

    /// <summary>What was done separately, together with whatever has the same reason; empty for nothing.</summary>
    private static string Separately(string done, IEnumerable<(string What, string Why)> parts)
    {
        var reasons = parts.GroupBy(part => part.Why, part => part.What).Select(same => $"{string.Join(", ", same)} ({same.Key})").ToList();
        return reasons.Count == 0 ? "" : $" {done} separately: {string.Join("; ", reasons)}.";
    }

    /// <summary>What a step fetched by the ids of its items, by property, and why.</summary>
    private static IEnumerable<(string What, string Why)> FetchedApart(QueryPlanStep step)
    {
        return step.HasFetchedApart
            ? [.. Named(step.ShownApart, CamlWhere.OnlyIdOfEmpty), .. Named(step.LookupSplit?.Apart ?? [], LookupColumnThreshold.OnlySoMany)]
            : [];

        IEnumerable<(string What, string Why)> Named(IEnumerable<string> columns, string why) =>
            columns.SelectMany(step.Entity.PropertiesOf).Select(property => (step.Navigation is { } path ? $"{path}.{property.Name}" : property.Name, why));
    }
}
