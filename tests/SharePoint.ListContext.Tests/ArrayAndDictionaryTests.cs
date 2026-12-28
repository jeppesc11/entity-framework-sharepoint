namespace SharePoint.Lists.Tests;

/// <summary><c>ToArrayAsync</c> and <c>ToDictionaryAsync</c> give what <c>ToListAsync</c> does, and throw where Entity Framework's do.</summary>
public sealed class ArrayAndDictionaryTests
{
    [Fact]
    public async Task ToArrayAsync_gives_what_ToListAsync_does_by_the_same_request()
    {
        var (gateway, _) = Two("New intranet", "Website");
        await using var context = Projects.Context(gateway);
        var query = context.ProjectRequests.Where(r => r.Id > 0).OrderBy(r => r.Title).Take(5);

        var list = await query.ToListAsync();
        var array = await query.ToArrayAsync();

        Assert.Equal(["New intranet", "Website"], array.Select(r => r.Title));
        Assert.Equal(list.Select(r => r.Id), array.Select(r => r.Id));
        Assert.Single(gateway.CamlRequests.Select(r => r.ViewXml).Distinct());
    }

    [Fact]
    public async Task ToDictionaryAsync_gives_what_ToListAsync_does_by_the_key()
    {
        var (gateway, _) = Two("New intranet", "Website");
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.ToDictionaryAsync(r => r.Id);
        var titles = await context.ProjectRequests.ToDictionaryAsync(r => r.Id, r => r.Title);

        Assert.Equal([(1, "New intranet"), (2, "Website")], requests.Select(r => (r.Key, r.Value.Title)));
        Assert.Equal([(1, "New intranet"), (2, "Website")], titles.Select(r => (r.Key, r.Value)));
    }

    [Fact]
    public async Task ToDictionaryAsync_compares_the_keys_as_it_is_told()
    {
        var (gateway, _) = Two("New intranet", "Website");
        await using var context = Projects.Context(gateway);

        var requests = await context.ProjectRequests.ToDictionaryAsync(r => r.Title!, StringComparer.OrdinalIgnoreCase);
        var ids = await context.ProjectRequests.ToDictionaryAsync(r => r.Title!, r => r.Id, StringComparer.OrdinalIgnoreCase);

        Assert.Equal(2, requests["WEBSITE"].Id);
        Assert.Equal(2, ids["WEBSITE"]);
    }

    [Fact]
    public async Task No_items_give_an_empty_array_and_an_empty_dictionary()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        Assert.Empty(await context.ProjectRequests.ToArrayAsync());
        Assert.Empty(await context.ProjectRequests.ToDictionaryAsync(r => r.Id));
    }

    /// <summary>As in .NET and Entity Framework: to keep one of them would lose the other without a word.</summary>
    [Fact]
    public async Task A_key_that_two_items_share_throws_and_names_the_key()
    {
        var (gateway, _) = Two("Website", "WEBSITE");
        await using var context = Projects.Context(gateway);

        Assert.Equal(2, (await context.ProjectRequests.ToDictionaryAsync(r => r.Title!)).Count);
        var error = await Assert.ThrowsAsync<ArgumentException>(() => context.ProjectRequests.ToDictionaryAsync(r => r.Title!, StringComparer.OrdinalIgnoreCase));

        Assert.Contains("WEBSITE", error.Message);
    }

    [Fact]
    public async Task A_selector_that_is_missing_throws_before_anything_is_sent()
    {
        var (gateway, _) = Two("New intranet", "Website");
        await using var context = Projects.Context(gateway);

        await Assert.ThrowsAsync<ArgumentNullException>("keySelector", () => context.ProjectRequests.ToDictionaryAsync((Func<ProjectRequest, int>)null!));
        await Assert.ThrowsAsync<ArgumentNullException>("elementSelector", () => context.ProjectRequests.ToDictionaryAsync(r => r.Id, (Func<ProjectRequest, string>)null!));

        Assert.Empty(gateway.Requests);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Two(string first, string second)
    {
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", first), ("Budget", 1d), ("Deadline", DateTime.UtcNow), ("Approved", true))
            .Row(2, ("Title", second), ("Budget", 2d), ("Deadline", DateTime.UtcNow), ("Approved", true));
        return (gateway, list);
    }
}
