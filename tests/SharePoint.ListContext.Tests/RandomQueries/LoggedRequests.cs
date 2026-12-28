using System.Globalization;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Logging;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Tests.RandomQueries;

/// <summary>
/// Holds the line that each query logs against what the simulated SharePoint was asked, and against what the query returned: it counts every request and every item, and
/// tells of every navigation that leads to an item whether SharePoint joined it or the library fetched it separately.
/// </summary>
internal sealed partial class LoggedRequests(SimulatedSharePoint sharePoint) : ILoggerFactory, ILogger
{
    private readonly List<string> _lines = [];
    private int _counted;

    /// <summary>Checks the lines of the queries that ran since the last check.</summary>
    /// <param name="root">The Entity that the last of them started from.</param>
    /// <param name="items">How many items it returned.</param>
    /// <param name="found">The Entities it returned; none, if the caller has changed them, or a <c>Select</c> made something else of them.</param>
    /// <param name="included">The paths it included.</param>
    public void Check(EntityModel root, int items, IReadOnlyList<object> found, IReadOnlyList<IReadOnlyList<Relationship>> included)
    {
        Assert.Equal(sharePoint.Requests - _counted, _lines.Sum(line => Number(line, "requests")));
        Assert.Equal(items, _lines.Count == 0 ? 0 : Number(_lines[^1], "items")); // One that asks for no items writes no line.
        if (found.Count > 0)
        {
            CheckNames(_lines[^1], root, found, included);
        }

        _counted = sharePoint.Requests;
        _lines.Clear();
    }

    public ILogger CreateLogger(string categoryName) => this;

    public bool IsEnabled(LogLevel logLevel) => logLevel >= LogLevel.Information;

    public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;

    public void Log<TState>(LogLevel logLevel, EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter) =>
        _lines.Add(formatter(state, exception));

    public void AddProvider(ILoggerProvider provider) => throw new NotSupportedException();

    public void Dispose()
    {
    }

    private static int Number(string line, string of) => int.Parse(Sent().Match(line).Groups[of].Value, CultureInfo.InvariantCulture);

    private static void CheckNames(string line, EntityModel root, IReadOnlyList<object> found, IReadOnlyList<IReadOnlyList<Relationship>> included)
    {
        var (joined, fetched) = (NamesIn(Joined().Match(line)), NamesIn(Fetched().Match(line)));
        var reached = new Dictionary<string, (Relationship? By, IReadOnlyList<object> Items)> { [""] = (null, found) };
        foreach (var path in included)
        {
            Reach(path, reached);
        }

        foreach (var (path, (by, items)) in reached.Where(to => to.Value.By is not null && to.Value.Items.Count > 0))
        {
            if (by is SingleLookupRelationship)
            {
                Assert.Contains(path, joined);
                Assert.DoesNotContain(path, fetched);
                continue;
            }

            // An item that the query has met already takes no request.
            Assert.DoesNotContain(path, joined);
            var met = reached.Where(other => other.Key != path).SelectMany(other => other.Value.Items).ToHashSet(ReferenceEqualityComparer.Instance);
            Assert.True(fetched.Contains(path) || items.All(met.Contains), $"'{line}' says nothing of {path}.");
        }

        // Nothing is named that is not there: each is a property of what a path leads to, whether the query includes that or joins it for the filter alone.
        Assert.All(joined.Concat(fetched), name =>
        {
            var (path, property) = name.LastIndexOf('.') is > 0 and var dot ? (name[..dot], name[(dot + 1)..]) : ("", name);
            Assert.True(reached.ContainsKey(path) || joined.Contains(path), $"'{line}' names {name}, but the query does not go to {path}.");
            var entity = path.Split('.', StringSplitOptions.RemoveEmptyEntries).Aggregate(root, (from, navigation) => from.FindRelationship(navigation)!.Referenced);
            Assert.NotNull(entity.ClrType.GetProperty(property));
        });
    }

    /// <summary>Adds what every part of a path leads to, by its name.</summary>
    private static void Reach(IReadOnlyList<Relationship> path, Dictionary<string, (Relationship? By, IReadOnlyList<object> Items)> reached)
    {
        var name = "";
        foreach (var relationship in path)
        {
            var items = reached[name].Items.SelectMany(entity => ReturnedEntities.In(relationship.Navigation.GetValue(entity))).ToHashSet(ReferenceEqualityComparer.Instance);
            name = name.Length == 0 ? relationship.Navigation.Name : $"{name}.{relationship.Navigation.Name}";
            reached[name] = (relationship, [.. items]);
        }
    }

    /// <summary>The names of a part of the line, without the reasons in parentheses.</summary>
    private static HashSet<string> NamesIn(Match part) =>
        [.. Reasons().Replace(part.Groups[1].Value, "").Split([", ", "; "], StringSplitOptions.RemoveEmptyEntries)];

    [GeneratedRegex(@"^Ran a query on List Lists/\w+ on Site \S+ in \d+ ms\. Requests sent: (?<requests>\d+)\. Items: (?<items>\d+)\.")]
    private static partial Regex Sent();

    [GeneratedRegex(@" Joined by SharePoint: ([\w., ]+)\.( |$)")]
    private static partial Regex Joined();

    [GeneratedRegex(@" Fetched separately: (.+?\))\.( |$)")]
    private static partial Regex Fetched();

    [GeneratedRegex(@" \([^)]+\)")]
    private static partial Regex Reasons();
}
