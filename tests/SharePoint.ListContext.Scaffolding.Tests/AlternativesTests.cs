using System.Net;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The task that the guide to alternatives does twice: with PnP.Core alone, which is the real one here, over a stubbed connection, and with this library, on a fake
/// SharePoint. If one of these goes red with another version of PnP.Core, the guide has to follow. <c>GuideTests</c> does the task on a tenant.
/// </summary>
public sealed partial class AlternativesTests
{
    private static readonly Guid Customers = Guid.NewGuid();

    /// <summary>The two Lists of the task, with the columns that it needs.</summary>
    private static readonly SelectedList[] Lists =
    [
        Selected.List(
            "Sales",
            "Lists/Orders",
            [
                new("Title", "Title", "Text"),
                new("Due_x0020_Date", "Due Date", "DateTime"),
                new("Stage", "Stage", "Choice") { Choices = ["Planned", "In progress", "Closed"] },
                new("Customer", "Customer", "Lookup") { LookupList = Customers },
            ]),
        Selected.List("Sales", "Lists/Customers", [new("Title", "Title", "Text"), new("City", "City", "Text")], Customers),
    ];

    /// <summary>Their views have the same parts in the same order, too: SharePoint gives an answer in parts only if the <c>Query</c> comes first.</summary>
    [Fact]
    public async Task Both_versions_ask_for_the_same_orders()
    {
        await using var sharePoint = await SharePointWithAsync([1]);
        await StartWithPnPCoreAsync(sharePoint);
        var query = Assert.Single(QueriesTo(sharePoint));
        var here = await QueryOfThisLibraryAsync();

        Assert.Equal(("true", true), (query["AllowIncrementalResults"], here.AllowIncrementalResults));
        var (view, viewHere) = (XElement.Parse(query["ViewXml"]), XElement.Parse(here.ViewXml));
        var (fields, fieldsHere) = (TakeFields(view), TakeFields(viewHere));
        Assert.Equal($"{viewHere}", $"{view}");
        Assert.Subset(fieldsHere, fields); // This library reads all columns of the orders and their customers.

        // Takes the fields that a view reads and projects out of it, and gives them.
        static HashSet<string> TakeFields(XElement view)
        {
            var fields = view.Elements("ViewFields").Concat(view.Elements("ProjectedFields")).Elements().ToList();
            fields.ForEach(field => field.Remove());
            return fields.Select(field => $"{field}").ToHashSet();
        }
    }

    /// <summary>A page may have fewer orders than the query asks for, or none, though there are more: SharePoint has looked through 5,000 items by then.</summary>
    [Fact]
    public async Task The_version_for_PnP_Core_goes_on_until_it_has_ten_orders_and_starts_no_more()
    {
        await using var sharePoint = await SharePointWithAsync([1, 2, 3, 4], [], [5, 6, 7, 8, 9, 10, 11, 12], [13]);

        await StartWithPnPCoreAsync(sharePoint);

        Assert.Equal(3, QueriesTo(sharePoint).Count);
        Assert.Equal(["1", "2", "3", "4", "5", "6", "7", "8", "9", "10"], sharePoint.Batched.Select(update => ItemInUrl().Match(update.Url).Groups[1].Value));
        Assert.All(sharePoint.Batched, update => Assert.Contains("\"FieldValue\": \"In progress\"", update.Body));
    }

    [Fact]
    public async Task The_version_for_PnP_Core_saves_nothing_when_it_finds_no_order()
    {
        await using var sharePoint = await SharePointWithAsync([]);

        await StartWithPnPCoreAsync(sharePoint);

        Assert.DoesNotContain("_api/$batch", sharePoint.Sent);
    }

    /// <summary>So nothing tells SharePoint that somebody else has changed the order since. <c>StatementTests</c> tries on a tenant that their change is overwritten.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task An_update_of_PnP_Core_has_what_was_changed_and_not_the_version_that_was_read(bool inBatch)
    {
        await using var sharePoint = await SharePointWithAsync([1]);
        using var context = await sharePoint.CreatePnPContextAsync();
        var list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{HttpSharePoint.Site.AbsolutePath}/Lists/Orders", l => l.Id);
        var order = (await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions { ViewXml = "<View />" })).Items.Single();
        Assert.Equal(7, order["owshiddenversion"]);

        order["Stage"] = "In progress";
        await (inBatch ? order.UpdateBatchAsync() : order.UpdateAsync());
        await context.ExecuteAsync();

        var update = Assert.Single(sharePoint.SentAs, sent => sent.Body.Contains("In progress", StringComparison.Ordinal)).Body;
        Assert.Equal("Stage", Assert.Single(ColumnInUpdate().Matches(update)).Groups[1].Value);
        Assert.All(sharePoint.Batched, request => Assert.Equal(["*"], request.IfMatch)); // That is whichever version it has by then.
    }

    /// <summary>A SharePoint whose answer to every query has these orders on its pages. Each is there in version 7.</summary>
    /// <param name="page">The ids of the orders on the first page.</param>
    /// <param name="nextPages">Those on each page after it.</param>
    private static async Task<HttpSharePoint> SharePointWithAsync(int[] page, params int[][] nextPages)
    {
        const string updated = """{"value":[{"ErrorCode":0,"ErrorMessage":null,"FieldName":"Stage","FieldValue":"In progress","HasException":false}]}""";
        var list = HttpSharePoint.ListOf(Guid.NewGuid());
        var sharePoint = await HttpSharePoint.ConnectAsync(withListContext: false);
        sharePoint.AnswerAlone = path =>
            path.EndsWith("/ValidateUpdateListItem", StringComparison.Ordinal) ? (HttpStatusCode.OK, updated)
            : path.Contains("/_api/web/", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, list)
            : null;
        sharePoint.Answer = _ => (HttpStatusCode.OK, updated);
        sharePoint.Items = Items(page);
        sharePoint.NextPages = [.. nextPages.Select(Items)];
        return sharePoint;

        static string Items(int[] ids) => string.Join(',', ids.Select(id => $$"""{"_ObjectType_":"SP.ListItem","Id":{{id}},"Stage":"Planned","owshiddenversion":7}"""));
    }

    private static async Task StartWithPnPCoreAsync(HttpSharePoint sharePoint)
    {
        dynamic orders = Activator.CreateInstance(Compile().Type("Contoso.Sales.PlannedOrders"), sharePoint.Services.GetRequiredService<IPnPContextFactory>())!;
        await (Task)orders.StartAsync(HttpSharePoint.Site);
    }

    /// <summary>What each query had set, by the names that CSOM has for it.</summary>
    private static List<Dictionary<string, string>> QueriesTo(HttpSharePoint sharePoint) =>
        sharePoint.SentAs.Where(sent => sent.Body.StartsWith("<Request ", StringComparison.Ordinal)).Select(sent => PropertiesIn(XElement.Parse(sent.Body))).ToList();

    private static Dictionary<string, string> PropertiesIn(XElement request) =>
        request.Descendants().Where(element => element.Name.LocalName == "Property").ToDictionary(p => p.Attribute("Name")!.Value, p => p.Value);

    private static async Task<CamlQueryRequest> QueryOfThisLibraryAsync()
    {
        var gateway = new FakeSharePointGateway();
        Array.ForEach(Lists, list => gateway.AddList($"{list.Site}", list.Schema));
        var assembly = Compile();
        await using var context = assembly.CreateContext("Contoso.Sales.SalesContext", new ListContextOptions().BindSiteRole("Sales", Selected.Site).UseGateway(gateway));

        await assembly.RunAsync(context);

        return Assert.Single(gateway.CamlRequests);
    }

    /// <summary>The model that the tool writes of the Lists, with both versions of the guide.</summary>
    private static GeneratedAssembly Compile()
    {
        const string implicitUsings = "global using System; global using System.Collections.Generic; global using System.Linq; global using System.Threading.Tasks;";
        const string noComments = "#pragma warning disable CS1591"; // A sample need not have the XML comments that the generated files are checked for.
        return GeneratedAssembly.Compile(
            CodeGenerator.Generate(Lists, new ScaffoldOptions("SalesContext", "Contoso.Sales")).Files,
            implicitUsings,
            $"{noComments}\n{SampleWith("IPnPContextFactory")}",
            $$"""
            using Contoso.Sales;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(SalesContext context)
                {
                    {{SampleWith("context.SaveChangesAsync()")}}
                    return orders;
                }
            }
            """);
    }

    private static string SampleWith(string words) => Guides.Samples(Guides.Alternatives, "csharp").Single(sample => sample.Contains(words, StringComparison.Ordinal));

    [GeneratedRegex(@"/items\((\d+)\)/")]
    private static partial Regex ItemInUrl();

    [GeneratedRegex(@"""FieldName"": ""(\w+)""")]
    private static partial Regex ColumnInUpdate();
}
