using Microsoft.EntityFrameworkCore;
using SharePoint.Lists;
using SharePoint.Lists.Tests;

// An application's namespace: inside SharePoint.Lists the library's operators would win whatever else is imported.
namespace Contoso.Portal.Data.Tests;

/// <summary>
/// The library's operators in a file that uses Entity Framework Core's too: this file is the test, for it compiles for .NET 8 with Entity Framework Core 8 and for
/// .NET 10 with 10. <see cref="UnsupportedOperatorTests"/> has the operators that the library does not support.
/// </summary>
public sealed class OperatorsBesideEntityFrameworkCoreTests
{
    [Fact]
    public async Task Every_operator_of_a_ListSet_query_is_the_librarys()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var requests = context.ProjectRequests;

        await requests.ToListAsync();
        await requests.ToArrayAsync();
        await requests.ToDictionaryAsync(r => r.Id);
        await requests.ToDictionaryAsync(r => r.Title!, StringComparer.Ordinal);
        await requests.ToDictionaryAsync(r => r.Id, r => r.Title);
        await requests.ToDictionaryAsync(r => r.Title!, r => r.Id, StringComparer.Ordinal);
        await requests.Where(r => r.Budget > 1).OrderBy(r => r.Title).ThenByDescending(r => r.Budget).Take(5).ToListAsync();
        await requests.OrderByDescending(r => r.Title).ThenBy(r => r.Budget).Select(r => new { r.Title }).ToListAsync();
        await requests.AllowIncrementalResults().FirstOrDefaultAsync();
        await requests.WithoutIncrementalResults().FirstOrDefaultAsync(r => r.Id == 1);
        await requests.SingleOrDefaultAsync();
        await requests.SingleOrDefaultAsync(r => r.Id == 1);
        await requests.AnyAsync();
        await requests.AnyAsync(r => r.Id == 1);
        await Assert.ThrowsAsync<InvalidOperationException>(() => requests.FirstAsync());
        await Assert.ThrowsAsync<InvalidOperationException>(() => requests.FirstAsync(r => r.Id == 1));
        await Assert.ThrowsAsync<InvalidOperationException>(() => requests.SingleAsync());
        await Assert.ThrowsAsync<InvalidOperationException>(() => requests.SingleAsync(r => r.Id == 1));
        await requests.Where(r => r.Id == 1).ToQueryPlanAsync();
        await foreach (var _ in requests.Where(r => r.Id == 1).AsAsyncEnumerable())
        {
        }

        Assert.Equal(19, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task Includes_are_the_librarys()
    {
        var (gateway, _) = Chains.Fake();
        await using var context = Chains.Context(gateway);

        await context.Expenses.Include(e => e.Employee).ThenInclude(s => s!.Office).ToListAsync();

        Assert.Contains("<Joins>", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    /// <summary>What the guides quote, so that a search finds them.</summary>
    [Fact]
    public async Task On_an_IQueryable_Entity_Frameworks_run_and_say_that_the_provider_is_not_its_own()
    {
        await using var context = Projects.Context(Projects.Fake().Gateway);
        IQueryable<ProjectRequest> query = context.ProjectRequests;

        foreach (var run in new Func<Task>[] { () => query.CountAsync(), () => query.FirstAsync(), () => query.AnyAsync() })
        {
            var one = await Assert.ThrowsAsync<InvalidOperationException>(run);
            Assert.StartsWith("The provider for the source 'IQueryable' doesn't implement 'IAsyncQueryProvider'. Only providers that implement 'IAsyncQueryProvider' can be used for Entity Framework asynchronous operations.", one.Message);
        }

        var list = await Assert.ThrowsAsync<InvalidOperationException>(() => query.ToListAsync());
        Assert.StartsWith("The source 'IQueryable' doesn't implement 'IAsyncEnumerable<SharePoint.Lists.Tests.ProjectRequest>'. Only sources that implement 'IAsyncEnumerable' can be used for Entity Framework asynchronous operations.", list.Message);
        Assert.Empty(await query.AsListQueryable().ToListAsync());
    }

    [Fact]
    public async Task On_an_IQueryable_Entity_Frameworks_Include_by_a_text_does_nothing_and_says_nothing()
    {
        await using var context = Projects.Context(Projects.Fake().Gateway);
        IQueryable<ProjectRequest> query = context.ProjectRequests;

        Assert.Same(query, query.Include("Customer"));
    }

    [Fact]
    public async Task On_an_IQueryable_Entity_Frameworks_Include_by_a_lambda_is_refused_with_the_librarys_own_unless_another_operator_follows()
    {
        var (gateway, _) = Chains.Fake();
        await using var context = Chains.Context(gateway);
        IQueryable<Expense> query = context.Expenses;

        foreach (var wrapped in new IQueryable<Expense>[] { query.Include(e => e.Employee), query.Where(e => e.Id > 1).Include(e => e.Employee).ThenInclude(s => s!.Office) })
        {
            var error = Assert.Throws<InvalidOperationException>(() => wrapped.AsListQueryable());
            Assert.Contains("The query of Expense starts from a ListSet<Expense>, but another library has wrapped it, as Include of Entity Framework Core does", error.Message);
            Assert.Contains("AsListQueryable().Include(", error.Message);
        }

        // The operator goes on from the query inside, which knows nothing of the Include.
        await query.Include(e => e.Employee).Where(e => e.Id > 1).AsListQueryable().ToListAsync();
        Assert.DoesNotContain("<Joins>", Assert.Single(gateway.CamlRequests).ViewXml);
    }
}
