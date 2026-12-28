using System.Linq.Expressions;
using SharePoint.Lists.Tests.RandomQueries;

namespace SharePoint.Lists.Tests;

/// <summary>Filters on a related item that more of them meet than one <c>In</c> takes, so that the items which lead to them take more than one.</summary>
public sealed class ManyRelatedItemsTests
{
    public static TheoryData<Expression<Func<SalesOrder, bool>>> OnTheTierOrTheId() =>
    [
        o => o.Account!.Tier != AccountTier.Bronze || o.AccountId == 601,
        o => new[] { 601, 7 }.Contains(o.AccountId!.Value) || !(o.Account!.Tier == AccountTier.Bronze),
        o => o.Account!.Tier == AccountTier.Gold || o.AccountId == 601 || o.AccountId > 600,
        o => o.Account!.Tier == AccountTier.Gold || o.Account!.Id == 601 || o.Account == null,
    ];

    /// <summary>One request asks for the orders without an account, and another for those of the ids that the filter names, whether there is such an account or not.</summary>
    [Theory]
    [MemberData(nameof(OnTheTierOrTheId))]
    public async Task An_order_whose_account_is_gone_comes_once(Expression<Func<SalesOrder, bool>> condition)
    {
        await using var context = With600Accounts(ordersOf: [1, 601]);

        Assert.Equal([1, 2], (await context.Orders.Where(condition).ToListAsync()).Select(o => o.Id));
        Assert.Equal(2, (await context.Orders.Where(condition).SingleAsync(o => o.Title == "O2")).Id);
    }

    public static TheoryData<Expression<Func<SalesOrder, bool>>> OnTheTierOrTheIdAsAnotherNumber() =>
    [
        o => o.Account!.Tier == AccountTier.Gold || (decimal?)o.AccountId == 1.0m,
        o => o.Account!.Tier == AccountTier.Gold || (double?)o.AccountId == 1.0,
        o => o.Account!.Tier == AccountTier.Gold || (long?)o.AccountId == 1L,
        o => o.Account!.Tier == AccountTier.Gold || new List<decimal> { 1m, 3.0m }.Contains(o.AccountId!.Value),
        o => o.Account!.Tier == AccountTier.Gold || new List<double> { 1, 3.5 }.Any(id => id == o.AccountId),
    ];

    [Theory]
    [MemberData(nameof(OnTheTierOrTheIdAsAnotherNumber))]
    public async Task An_id_that_comes_as_another_number_is_the_id_that_the_library_finds(Expression<Func<SalesOrder, bool>> condition)
    {
        await using var context = With600Accounts(ordersOf: [1]);

        Assert.Equal([1], (await context.Orders.Where(condition).ToListAsync()).Select(o => o.Id));
    }

    /// <summary>A context of the accounts 1 to 600, each of them Gold, and of an order for each of some accounts, whether that is there or not.</summary>
    private static AccountsContext With600Accounts(params int?[] ordersOf)
    {
        var sharePoint = new SimulatedSharePoint();
        var context = new AccountsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Accounts.CustomerSiteUrl)).UseGateway(sharePoint));
        sharePoint.Hold(context.Model, context.SiteFor, entity => entity.Name switch
        {
            nameof(Account) => Enumerable.Range(1, 600).Select(id => new SimulatedItem(id, 1, new Dictionary<string, object?> { ["Title"] = $"A{id}", ["Tier"] = "Gold" })),
            nameof(SalesOrder) => ordersOf.Select((account, i) => new SimulatedItem(i + 1, 1, new Dictionary<string, object?> { ["Title"] = $"O{i + 1}", ["OrderAccount"] = account })),
            _ => [],
        });
        return context;
    }
}
