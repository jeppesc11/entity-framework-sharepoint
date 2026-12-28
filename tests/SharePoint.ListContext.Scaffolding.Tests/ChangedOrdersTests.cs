using System.Net;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The sample of the guide to files that reads only what has changed since last time. It is PnP.Core's own part that asks for the changes here, over a stubbed
/// connection, and the library that reads the orders, on a fake SharePoint. <c>GuideTests</c> does the same on a tenant.
/// </summary>
public sealed class ChangedOrdersTests
{
    /// <summary>Not the Site that the model was scaffolded from, whose orders have the same ids.</summary>
    private static readonly Uri Site = new("https://contoso.sharepoint.com/sites/customer-2");

    private static readonly SelectedList Orders = Selected.List("Sales", "Lists/Orders", [new("Title", "Title", "Text")]) with { EntityName = "Order" };

    [Fact]
    public async Task What_is_there_is_new_or_changed_and_what_is_not_is_gone_whatever_happened_to_it_in_between()
    {
        await using var sales = new Sales();
        var (kept, changed, recycled, removed, restored) = (sales.Add(), sales.Add(), sales.Add(), sales.Add(), sales.Add());
        var token = sales.Token;
        var added = sales.Add();
        sales.Change(changed);
        sales.Remove(recycled);
        sales.Remove(restored);
        sales.Change(changed);
        sales.Remove(removed);
        sales.Restore(restored);
        var briefly = sales.Add();
        sales.Remove(briefly);

        var changes = await sales.ChangedSinceAsync(token);

        Assert.Equal([changed, restored, added], changes.NewOrChanged);
        Assert.Equal([recycled, removed, briefly], changes.Gone);
        Assert.DoesNotContain(kept, changes.NewOrChanged);
        Assert.Equal(sales.Token, changes.Token);
    }

    [Fact]
    public async Task The_changes_of_every_part_count_when_SharePoint_gives_them_in_several()
    {
        await using var sales = new Sales { MostInOneAnswer = 2 };
        var (first, second, third) = (sales.Add(), sales.Add(), sales.Add());
        var token = sales.Token;
        sales.Change(first);
        sales.Change(first);
        sales.Change(second);
        sales.Remove(first);
        sales.Remove(third);

        var changes = await sales.ChangedSinceAsync(token);

        Assert.Equal([second], changes.NewOrChanged);
        Assert.Equal([first, third], changes.Gone);
        Assert.Equal(sales.Token, changes.Token);
    }

    [Fact]
    public async Task There_are_no_orders_and_the_same_token_when_nothing_has_changed()
    {
        await using var sales = new Sales();
        sales.Remove(sales.Add());
        sales.Add();

        var changes = await sales.ChangedSinceAsync(sales.Token);

        Assert.Empty(changes.NewOrChanged);
        Assert.Empty(changes.Gone);
        Assert.Equal(sales.Token, changes.Token);
    }

    private sealed record Changes(IReadOnlyList<int> NewOrChanged, IReadOnlyList<int> Gone, string Token);

    /// <summary>A Site with a List of orders, which SharePoint keeps a log of changes to.</summary>
    private sealed class Sales : IAsyncDisposable
    {
        private readonly HttpSharePoint _sharePoint = HttpSharePoint.ForListContexts();
        private readonly GeneratedAssembly _assembly = Compile();
        private readonly ServiceProvider _application;
        private readonly FakeSharePointGateway.FakeList _orders;
        private readonly Guid _listId = Guid.NewGuid();
        private readonly List<(int Id, string Kind)> _log = [];

        public Sales()
        {
            var gateway = new FakeSharePointGateway();
            gateway.AddList($"{Orders.Site}", Orders.Schema);
            _orders = gateway.AddList($"{Site}", Orders.Schema);
            var services = new ServiceCollection().AddLogging();
            typeof(ListContextServiceCollectionExtensions)
                .GetMethods(BindingFlags.Public | BindingFlags.Static)
                .Single(m => m.Name == nameof(ListContextServiceCollectionExtensions.AddListContext) && m.GetParameters().Length == 2)
                .MakeGenericMethod(_assembly.Type("Contoso.Sales.SalesContext"))
                .Invoke(null, [services, (Action<ListContextOptions>)(options => options.UseGateway(gateway.ForAnotherListContext))]);
            _application = services.BuildServiceProvider();

            _sharePoint.AnswerAlone = path =>
                path.EndsWith("/getchanges", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, ChangesFor(_sharePoint.SentAs.Last().Body))
                : path.Contains("/_api/web/", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, HttpSharePoint.ListOf(_listId))
                : null;
        }

        /// <summary>The most changes that SharePoint gives in one answer.</summary>
        public int MostInOneAnswer { get; set; } = 1000;

        /// <summary>That of the last change.</summary>
        public string Token => TokenOf(_log.Count);

        public int Add()
        {
            var id = _log.Select(change => change.Id).DefaultIfEmpty().Max() + 1;
            _log.Add((id, "Add"));
            _orders.Rows.Add(Row(id));
            return id;
        }

        public void Change(int id) => _log.Add((id, "Update"));

        /// <summary>Recycles it or deletes it for good.</summary>
        public void Remove(int id)
        {
            _log.Add((id, "DeleteObject"));
            _orders.Rows.RemoveAll(row => row.Id == id);
        }

        public void Restore(int id)
        {
            _log.Add((id, "Restore"));
            _orders.Rows.Add(Row(id));
        }

        /// <summary>What the sample gives, with the ids of the orders in place of the orders, all in the order of the ids.</summary>
        public async Task<Changes> ChangedSinceAsync(string token)
        {
            var contexts = _application.GetRequiredService(typeof(IListContextFactory<>).MakeGenericType(_assembly.Type("Contoso.Sales.SalesContext")));
            dynamic sample = Activator.CreateInstance(_assembly.Type("Contoso.Sales.ChangedOrders"), _sharePoint.Services.GetRequiredService<IPnPContextFactory>(), contexts)!;
            var changes = JsonSerializer.SerializeToNode((object)await sample.SinceAsync(Site, token))!;
            return new(
                changes["NewOrChanged"]!.AsArray().Select(order => (int)order!["Id"]!).Order().ToList(),
                changes["Gone"]!.AsArray().Select(id => (int)id!).Order().ToList(),
                (string)changes["Token"]!);
        }

        public async ValueTask DisposeAsync()
        {
            await _application.DisposeAsync();
            await _sharePoint.DisposeAsync();
        }

        private static SharePointRow Row(int id) => new(id, new Dictionary<string, object?> { ["Title"] = $"Order {id}", ["owshiddenversion"] = 1 });

        private string TokenOf(int change) => $"1;3;{_listId};639000000000000000;{change}";

        /// <summary>The changes after the token of a query, the first of them first, of the kinds that it asks for, and no more than it or SharePoint sets for one answer.</summary>
        private string ChangesFor(string body)
        {
            var query = JsonNode.Parse(body)!["query"]!;
            var after = int.Parse(((string)query["ChangeTokenStart"]!["StringValue"]!).Split(';')[^1]);
            var most = Math.Min(MostInOneAnswer, int.Parse((string)query["FetchLimit"]!));
            var changes = _log.Select((change, i) => (change.Id, change.Kind, Token: TokenOf(i + 1)))
                .Skip(after)
                .Where(change => (bool)query["Item"]! && (bool)query[change.Kind]!)
                .Take(most)
                .Select(change => new
                {
                    __metadata = new { type = "SP.ChangeItem" },
                    ChangeToken = new { __metadata = new { type = "SP.ChangeToken" }, StringValue = change.Token },
                    ChangeType = (int)Enum.Parse<PnP.Core.Model.SharePoint.ChangeType>(change.Kind),
                    ItemId = change.Id,
                });
            return JsonSerializer.Serialize(new { d = new { results = changes } });
        }

        private static GeneratedAssembly Compile()
        {
            const string implicitUsings = "global using System; global using System.Collections.Generic; global using System.Linq; global using System.Threading.Tasks;";
            const string noComments = "#pragma warning disable CS1591"; // A sample need not have the XML comments that the generated files are checked for.
            var sample = Guides.Samples(Guides.Files, "csharp").Single(s => s.Contains("class ChangedOrders", StringComparison.Ordinal));
            return GeneratedAssembly.Compile(
                CodeGenerator.Generate([Orders], new ScaffoldOptions("SalesContext", "Contoso.Sales")).Files, implicitUsings, $"{noComments}\n{sample}");
        }
    }
}
