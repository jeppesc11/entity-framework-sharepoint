using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Modeling;
using SharePoint.Lists.Planning;

namespace SharePoint.Lists.Execution;

/// <summary>
/// What a query writes to the log once it has run, however its run ended. At Information level that is a line with the requests it took, what
/// SharePoint joined in them, and what the library fetched or filtered separately, with why (ADR 0008). At Debug level it is the Query Plan, which
/// alone has the values that the query filters on. A query whose order SharePoint will refuse once its List has grown is
/// warned of once (<see cref="GivenWarnings"/>), and so is one that finds nothing and asks for a choice that its column does not have.
/// </summary>
/// <param name="context">The List Context that the query runs in.</param>
/// <param name="root">The Entity that it starts from, whose List and Site the line names.</param>
internal sealed class QueryLog(ListContext context, EntityModel root)
{
    /// <summary>The part of the guide to querying that says what helps a query on a large List.</summary>
    internal const string LargeLists = "https://github.com/jeppesc11/sharepoint-listcontext/blob/main/docs/querying.md#large-lists";

    /// <summary>The part of the guide to several Sites that says what they must have alike.</summary>
    internal const string OtherChoices = "https://github.com/jeppesc11/sharepoint-listcontext/blob/main/docs/sites.md#one-model-many-sites";

    /// <summary>
    /// How many items a List may have before the log warns of an order that SharePoint refuses past 5,000: half of those. Most Lists never have so many, and a warning
    /// that nobody needs is soon read by nobody.
    /// </summary>
    private const int ManyItems = 2_500;

    private static readonly Action<ILogger, string, string, Exception?> RanQuery = LoggerMessage.Define<string, string>(
        LogLevel.Debug,
        new EventId(1, "RanQuery"),
        "Ran a query of List Context {ListContext} with Query Plan:" + Environment.NewLine + "{QueryPlan}");

    private static readonly Action<ILogger, string, Uri, long, int, int, string, Exception?> SentRequests = LoggerMessage.Define<string, Uri, long, int, int, string>(
        LogLevel.Information,
        new EventId(8, "SentRequests"),
        "Ran a query on List {List} on Site {Site} in {ElapsedMilliseconds} ms. Requests sent: {Requests}. Items: {Items}.{How}");

    private static readonly Action<ILogger, string, Uri, long, int, int, string, Exception?> SentManyRequests = LoggerMessage.Define<string, Uri, long, int, int, string>(
        LogLevel.Warning,
        new EventId(10, "SentManyRequests"),
        "Ran a query on List {List} on Site {Site} in {ElapsedMilliseconds} ms. Requests sent: {Requests}. Items: {Items}.{How} An index may be missing: " + LargeLists);

    private static readonly Action<ILogger, string, Uri, long, string, int, string, Exception?> FailedQuery = LoggerMessage.Define<string, Uri, long, string, int, string>(
        LogLevel.Error,
        new EventId(11, "FailedQuery"),
        "A query on List {List} on Site {Site} failed after {ElapsedMilliseconds} ms: {Error}. Requests sent: {Requests}.{Answer}");

    private static readonly Action<ILogger, string, Uri, long, int, int, Exception?> CancelledQuery = LoggerMessage.Define<string, Uri, long, int, int>(
        LogLevel.Information,
        new EventId(12, "CancelledQuery"),
        "A query on List {List} on Site {Site} was cancelled after {ElapsedMilliseconds} ms. Requests sent: {Requests}. Items until then: {Items}.");

    private static readonly Action<ILogger, string, Uri, long, int, int, Exception?> LeftQuery = LoggerMessage.Define<string, Uri, long, int, int>(
        LogLevel.Information,
        new EventId(13, "LeftQuery"),
        "A query on List {List} on Site {Site} was left half-way after {ElapsedMilliseconds} ms. Requests sent: {Requests}. Items until then: {Items}.");

    private static readonly EventId OrderNotForLongId = new(21, "OrderNotForLong");

    private static readonly EventId NoSuchChoiceId = new(23, "NoSuchChoice");

    private static readonly Action<ILogger, string, Uri, string, string, int, string, Exception?> OrderNotForLong = LoggerMessage.Define<string, Uri, string, string, int, string>(
        LogLevel.Warning,
        OrderNotForLongId,
        "A query on List {List} on Site {Site} is ordered by {Properties}. SharePoint refuses that once the List has more than 5,000 items, since {Why}. The List has {Items}. {Instead} See " +
        LargeLists);

    private static readonly Action<ILogger, string, string, string, Uri, string, Exception?> NoSuchChoice = LoggerMessage.Define<string, string, string, Uri, string>(
        LogLevel.Warning,
        NoSuchChoiceId,
        "A query found nothing. Its filter on {Property} asks for no choice that column '{Column}' of List {List} on Site {Site} has. Those are: {Choices}. See " + OtherChoices);

    private readonly ILogger _logger = context.QueryLogger;

    /// <summary>Writes what a query came to. The text of a message is only built when it is written.</summary>
    /// <param name="end">How it has ended.</param>
    /// <param name="waited">How long the caller has waited for it.</param>
    /// <param name="plan">Its plan as it ran; <c>null</c> if it could not be planned.</param>
    public void Ended(QueryEnd end, TimeSpan waited, QueryPlan? plan)
    {
        var requests = plan?.Requests ?? 0;
        if (requests == 0 && end is QueryEnd.Failed { Error: var error } && IsRefusal(error))
        {
            return; // It never ran.
        }

        // One that asks for no items, with Take(0), needs no request, and there is nothing to tell of it.
        if (plan is not { Query: null })
        {
            Tell(end, waited, requests, plan);
        }

        if (plan?.Query?.RefusedOrder is { ItemCount: > ManyItems } order)
        {
            WarnOf(order);
        }

        // One that finds items may well ask for a choice that was taken off the column, which they still hold.
        if (end is QueryEnd.Ran { Items: 0 } && plan is not null)
        {
            WarnOfChoices(plan);
        }

        if (plan is not null && _logger.IsEnabled(LogLevel.Debug))
        {
            RanQuery(_logger, context.GetType().Name, plan.ToString(), null);
        }
    }

    /// <summary>
    /// Whether the library has refused a query, since SharePoint cannot carry it out exactly (ADR 0002). That goes by who has thrown the exception: .NET throws the same if it does not
    /// support a proxy, and what signs in may do so too. Then the Site has not opened, and the query has failed.
    /// </summary>
    private static bool IsRefusal(Exception error) =>
        error is NotSupportedException && error.Source == typeof(QueryLog).Assembly.GetName().Name;

    private void Tell(QueryEnd end, TimeSpan waited, int requests, QueryPlan? plan)
    {
        var (list, site, milliseconds) = (root.List.ToString(), context.SiteFor(root.SiteRole), (long)waited.TotalMilliseconds);
        switch (end)
        {
            case QueryEnd.Failed { Error: var error }:
                FailedQuery(_logger, list, site, milliseconds, error.GetType().Name, requests, Answer(error), null);
                break;
            case QueryEnd.Cancelled { Items: var items }:
                CancelledQuery(_logger, list, site, milliseconds, requests, items, null);
                break;
            case QueryEnd.Left { Items: var items }:
                LeftQuery(_logger, list, site, milliseconds, requests, items, null);
                break;
            case QueryEnd.Ran { Items: var items }:
                var ran = requests > context.MostRequests ? SentManyRequests : SentRequests;
                ran(_logger, list, site, milliseconds, requests, items, How(plan!), null);
                break;
        }
    }

    /// <summary>Warns of an order once. One that no log takes is not counted: another List Context may have a log that does.</summary>
    private void WarnOf(RefusedOrder order)
    {
        var site = context.SiteFor(root.SiteRole);
        if (_logger.IsEnabled(LogLevel.Warning) && GivenWarnings.For(context.Metadata.Scope).IsFirst(OrderNotForLongId, site, root.List, order.By))
        {
            OrderNotForLong(_logger, root.List.ToString(), site, order.By, order.Why, order.ItemCount, order.Instead, null);
        }
    }

    /// <summary>Warns once of each column that a filter asks for no choice of, on whichever List a step filters.</summary>
    private void WarnOfChoices(QueryPlan plan)
    {
        if (!_logger.IsEnabled(LogLevel.Warning))
        {
            return;
        }

        foreach (var (step, lacked) in plan.Steps.SelectMany(step => step.LackedChoices.Select(lacked => (step, lacked))))
        {
            if (GivenWarnings.For(context.Metadata.Scope).IsFirst(NoSuchChoiceId, step.Site, step.Entity.List, lacked.Property))
            {
                NoSuchChoice(_logger, lacked.Property, lacked.ColumnName, step.List, step.Site, string.Join(", ", lacked.Choices), null);
            }
        }
    }

    /// <summary>What SharePoint has answered to a query that failed; empty if it has not, or if PnP.Core does not tell.</summary>
    private static string Answer(Exception error)
    {
        var answer = SharePointAnswer.In(error);
        List<string> parts = [];
        if (answer?.Status is { } status)
        {
            parts.Add($"status {status}");
        }

        if (answer?.RequestId is { } id)
        {
            parts.Add($"request id {id}");
        }

        return parts.Count == 0 ? "" : $" SharePoint answered with {string.Join(", ", parts)}.";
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
