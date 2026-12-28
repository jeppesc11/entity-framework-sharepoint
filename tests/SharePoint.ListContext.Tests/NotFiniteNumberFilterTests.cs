namespace SharePoint.Lists.Tests;

/// <summary>A filter that compares with NaN or infinity, which no column holds. C# finds nothing for most of them, but nobody knows what SharePoint would.</summary>
public sealed class NotFiniteNumberFilterTests
{
    /// <summary>Each way a filter compares a number, and the column that it compares.</summary>
    public static TheoryData<string, string, Func<TypedContext, double, IListQueryable<TypedItem>>> Ways => new()
    {
        { "<", "Amount", (context, number) => context.Items.Where(t => t.Amount < number) },
        { ">", "Amount", (context, number) => context.Items.Where(t => t.Amount > number) },
        { "==", "Amount", (context, number) => context.Items.Where(t => t.Amount == number) },
        { "!=", "Amount", (context, number) => context.Items.Where(t => t.Amount != number) },
        { "a float", "Amount", (context, number) => context.Items.Where(t => t.Amount <= (float)number) },
        { "one of several values", "Amount", (context, number) => context.Items.Where(t => new double?[] { 1, number }.Contains(t.Amount)) },
        { "one of several conditions", "Amount", (context, number) => context.Items.Where(t => t.Title == "a" || t.Amount > number) },
        { "a whole number", "Quantity", (context, number) => context.Items.Where(t => t.Quantity < number) },
        { "the id", "ID", (context, number) => context.Items.Where(t => t.Id < number) },
        { "a related item's id", "itEngagement", (context, number) => context.Items.Where(t => t.Engagement!.Id < number) },
        { "one of several ids", "itEngagements", (context, number) => context.Items.Where(t => t.EngagementIds!.Any(id => id == number)) },
        { "the id of one of several related items", "ID", (context, number) => context.Items.Where(t => t.Engagements!.Any(e => e.Id < number)) },
    };

    [Theory]
    [MemberData(nameof(Ways))]
    public async Task A_comparison_with_NaN_or_infinity_is_refused_and_nothing_is_sent(string way, string column, Func<TypedContext, double, IListQueryable<TypedItem>> query)
    {
        _ = way;
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        foreach (var number in new[] { double.NaN, double.PositiveInfinity, double.NegativeInfinity })
        {
            var planError = await Assert.ThrowsAsync<NotSupportedException>(() => query(context, number).ToQueryPlanAsync());
            var runError = await Assert.ThrowsAsync<NotSupportedException>(() => query(context, number).ToListAsync());

            Assert.Contains($"compares column '{column}' with NaN or infinity", runError.Message);
            Assert.Equal(runError.Message, planError.Message);
        }

        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_condition_that_a_guard_decides_against_is_not_refused()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        var limit = double.PositiveInfinity;

        await context.Items.Where(t => t.Quantity == 1 && (double.IsInfinity(limit) || t.Amount < limit)).ToListAsync();

        Assert.DoesNotContain("Amount\" /><Value", Assert.Single(gateway.CamlRequests).ViewXml);
    }
}
