using System.Text.RegularExpressions;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Lists of dates of which some are local and some in UTC. .NET takes two of the same digits for equal, though they are two instants, and SharePoint keeps instants. Where the machine is in
/// UTC they are one, so the build runs these on a machine that is not.
/// </summary>
public sealed partial class DatesInSeveralKindsTests
{
    private static readonly DateTime Local = new(2027, 1, 15, 12, 0, 0, DateTimeKind.Local);
    private static readonly DateTime Utc = new(2027, 1, 15, 12, 0, 0, DateTimeKind.Utc);

    public static TheoryData<string, Func<ProjectsContext, DateTime[], IListQueryable<ProjectRequest>>> Ways => new()
    {
        { "Contains", (context, dates) => context.ProjectRequests.Where(p => dates.Contains(p.Deadline)) },
        { "not Contains", (context, dates) => context.ProjectRequests.Where(p => !dates.Contains(p.Deadline)) },
        { "Any", (context, dates) => context.ProjectRequests.Where(p => dates.Any(date => date == p.Deadline)) },
        { "All", (context, dates) => context.ProjectRequests.Where(p => dates.All(date => date != p.Deadline)) },
    };

    [Theory]
    [MemberData(nameof(Ways))]
    public async Task A_local_time_and_one_in_UTC_of_the_same_digits_are_both_asked_for(string way, Func<ProjectsContext, DateTime[], IListQueryable<ProjectRequest>> query)
    {
        _ = way;
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var due = new[] { Local.ToUniversalTime(), Utc }.Distinct().Select(instant => $"{instant:HH\\:mm}").Order();

        foreach (var dates in new DateTime[][] { [Local, Utc], [Utc, Local], [Utc, Local, Utc, Local.ToUniversalTime()] })
        {
            var caml = Assert.Single((await query(context, dates).ToQueryPlanAsync()).Steps).Caml;

            Assert.Equal(due, Time().Matches(caml).Select(match => match.Groups[1].Value).Distinct().Order());
        }
    }

    /// <summary>It could be any of several instants, so it is not one of those beside it either.</summary>
    [Theory]
    [MemberData(nameof(Ways))]
    public async Task One_that_does_not_say_which_it_is_is_refused_beside_one_of_the_same_digits(string way, Func<ProjectsContext, DateTime[], IListQueryable<ProjectRequest>> query)
    {
        _ = way;
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => query(context, [Utc, DateTime.SpecifyKind(Utc, DateTimeKind.Unspecified)]).ToListAsync());

        Assert.Contains("DateTimeKind.Unspecified", error.Message);
    }

    [GeneratedRegex(@"2027-01-15T(\d\d:\d\d):00Z")]
    private static partial Regex Time();
}
