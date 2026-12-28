using System.Linq.Expressions;

namespace SharePoint.Lists.Tests;

/// <summary>Anything CAML cannot express throws before any request is sent, instead of being evaluated in memory (ADR 0002).</summary>
public sealed class UntranslatableQueryTests
{
    [Fact]
    public Task Skip_throws_a_translation_error() =>
        AssertUntranslatable(c => c.ProjectRequests.Where(r => r.Budget > 1000).AsQueryable().Skip(10), "Skip");

    [Fact]
    public Task Skip_before_Where_throws_a_translation_error() =>
        AssertUntranslatable(c => c.ProjectRequests.AsQueryable().Skip(10).Where(r => r.Budget > 1000), "Skip");

    [Fact]
    public Task GroupBy_throws_a_translation_error() =>
        AssertUntranslatable(c => c.ProjectRequests.Where(r => r.Approved).AsQueryable().GroupBy(r => r.Budget), "GroupBy");

    [Fact]
    public Task Join_throws_a_translation_error() =>
        AssertUntranslatable(
            c => c.ProjectRequests.AsQueryable().Join(c.ProjectRequests, a => a.Id, b => b.Budget, (a, _) => a).Where(r => r.Approved),
            "Join");

    [Fact]
    public Task Where_after_Take_throws_because_CAML_filters_before_limiting() =>
        AssertUntranslatable(c => c.ProjectRequests.Take(5).Where(r => r.Approved), "Where");

    [Fact]
    public Task The_indexed_Where_overload_throws_a_translation_error() =>
        AssertUntranslatable(c => c.ProjectRequests.Where((r, i) => i > 3), "Where");

    public static TheoryData<string, Expression<Func<ProjectRequest, bool>>> UntranslatablePredicates => new()
    {
        { "EndsWith", r => r.Title!.EndsWith("net") },
        { "a method call on a column", r => r.Title!.ToUpper() == "A" },
        { "a member of a column", r => r.Title!.Length > 3 },
        { "StartsWith with a StringComparison", r => r.Title!.StartsWith("A", StringComparison.OrdinalIgnoreCase) },
        { "two columns compared", r => r.Budget == r.Cost },
        { "arithmetic on a column", r => r.Budget * 2 > 1000 },
        { "a narrowing cast of a column", r => (int)r.Cost! == 5 },
        { "a negated Contains", r => !r.Title!.Contains("A") },
        { "a negated collection Contains", r => !new[] { 1, 2 }.Contains(r.Budget) },
        { "Contains with null", r => r.Title!.Contains(null!) },
        { "Contains with another column", r => r.Title!.Contains(r.Title!) },
        { "Contains with a character", r => r.Title!.Contains('A') },
    };

    [Theory]
    [MemberData(nameof(UntranslatablePredicates))]
    public async Task A_predicate_that_cannot_be_translated_throws_instead_of_being_evaluated_in_memory(
        string shape, Expression<Func<ProjectRequest, bool>> predicate)
    {
        _ = shape;
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", "New intranet"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        await using var context = Projects.Context(gateway);
        var query = context.ProjectRequests.Where(predicate);

        var planError = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToQueryPlanAsync());
        var runError = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync());

        Assert.Contains("ProjectRequest", planError.Message);
        Assert.Equal(planError.Message, runError.Message);
        Assert.Empty(gateway.Requests);
    }

    private static async Task AssertUntranslatable<T>(Func<ProjectsContext, IQueryable<T>> build, string @operator)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var query = build(context).AsListQueryable();

        var planError = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToQueryPlanAsync());
        var runError = await Assert.ThrowsAsync<NotSupportedException>(() => query.ToListAsync());

        foreach (var error in new[] { planError, runError })
        {
            Assert.Contains($"'{@operator}'", error.Message);
            Assert.Contains("ProjectRequest", error.Message);
        }

        Assert.Empty(gateway.Requests);
    }
}
