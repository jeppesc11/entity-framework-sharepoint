using System.Reflection;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;
using SharePoint.Lists;
using SharePoint.Lists.Tests;

// An application's namespace: inside SharePoint.Lists the library's operators would win whatever else is imported.
namespace Contoso.Portal.Tests;

/// <summary>
/// The library's operators in a file that uses PnP.Core's too: this file is the test, for it compiles for .NET 8
/// and .NET 10, where <c>System.Linq</c> has operators of the same names as well.
/// </summary>
public sealed class OperatorsBesidePnPCoreTests
{
    [Fact]
    public async Task Every_operator_of_a_ListSet_query_is_the_librarys()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var requests = context.ProjectRequests;

        await requests.ToListAsync();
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

        Assert.Equal(14, gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task Includes_and_query_syntax_keep_the_librarys_type()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        IListQueryable<string?> query =
            from request in context.ProjectRequests
            where request.Budget > 1
            orderby request.Title, request.Budget descending
            select request.Title;
        await query.ToListAsync();

        Assert.Contains("<OrderBy><FieldRef Name=\"Title\" /><FieldRef Name=\"Budget\" Ascending=\"FALSE\" /></OrderBy>", Assert.Single(gateway.CamlRequests).ViewXml);
        _ = (RelationsQuery)(relations => relations.Include(r => r.Customer).Where(r => r.Id > 1).Include(r => r.Customer).ToListAsync());
    }

    private delegate Task<List<UserCustomerRelation>> RelationsQuery(ListSet<UserCustomerRelation> relations);

    /// <summary>Compiled, never run: which operator each call binds to is settled then.</summary>
    private static async Task PnPCoresOperatorsStayPnPCores(PnPContext context)
    {
        IList orders = await context.Web.Lists.GetByTitleAsync("Orders", l => l.Fields.QueryProperties(f => f.InternalName));
        await context.Web.Lists.QueryProperties(l => l.Title).ToListAsync();
        await context.Web.Lists.AsQueryable().Where(l => l.Title == "Orders").ToListAsync(); // As the guide to files says, since the last ones here clash.
        _ = orders.Items.AsRequested().First();
#if !NET10_0_OR_GREATER
        // Since .NET 10 these clash with System.Linq.AsyncEnumerable, with or without this library: PnP.Core's collections are
        // both an IQueryable and an IAsyncEnumerable.
        await context.Web.Lists.FirstAsync(l => l.Title == "Orders");
        await context.Web.Lists.Where(l => l.Title == "Orders").FirstOrDefaultAsync();
        await orders.Items.Take(5).ToListAsync();
#endif
    }

#if NET10_0_OR_GREATER
    [Fact]
    public async Task What_AsAsyncEnumerable_gives_is_counted_by_NET_itself_since_NET_10()
    {
        var (gateway, requests) = Projects.Fake();
        requests.Row(1, ("Title", "A")).Row(2, ("Title", "B"));
        await using var context = Projects.Context(gateway);

        Assert.Equal(2, await context.ProjectRequests.Select(r => r.Title).AsAsyncEnumerable().CountAsync());
    }
#endif

    [Fact]
    public void Only_AsListQueryable_is_offered_on_a_query_of_another_library()
    {
        var offered = typeof(ListQueryableExtensions).GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Where(m => !typeof(IListQueryableBase<object>).IsAssignableFrom(ReceiverOf(m)));

        Assert.Equal([nameof(ListQueryableExtensions.AsListQueryable)], offered.Select(m => m.Name));
        Assert.NotNull((Func<PnPContext, Task>)PnPCoresOperatorsStayPnPCores);
    }

    [Fact]
    public async Task A_query_held_as_an_IQueryable_runs_through_AsListQueryable()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        IQueryable<ProjectRequest> query = context.ProjectRequests;
        query = query.Where(r => r.Budget > 1).OrderBy(r => r.Title);

        Assert.Same(query, query.AsListQueryable());
        await query.AsListQueryable().ToListAsync();

        Assert.Contains("Budget", Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public void AsListQueryable_on_a_query_of_another_library_names_the_using_to_add()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new[] { new ProjectRequest() }.AsQueryable().AsListQueryable());

        Assert.Contains("ListSet<ProjectRequest>", error.Message);
        Assert.Contains("PnP.Core.QueryModel", error.Message);
    }

    private static Type ReceiverOf(MethodInfo method)
    {
        var generic = method.MakeGenericMethod(Enumerable.Repeat(typeof(object), method.GetGenericArguments().Length).ToArray());
        return generic.GetParameters()[0].ParameterType;
    }
}
