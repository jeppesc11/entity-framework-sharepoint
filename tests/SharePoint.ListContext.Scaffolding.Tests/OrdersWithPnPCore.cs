using System.Net;
using System.Xml.Linq;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>The orders of the guides' example for their samples that use PnP.Core, which is the real one here, over a stubbed connection.</summary>
internal static class OrdersWithPnPCore
{
    private static readonly Guid Customers = Guid.NewGuid();

    /// <summary>The two Lists, with the columns that the samples need.</summary>
    public static readonly SelectedList[] Lists =
    [
        Selected.List(
            "Sales",
            "Lists/Orders",
            [
                new("Title", "Title", "Text"),
                new("Due_x0020_Date", "Due Date", "DateTime"),
                new("Stage", "Stage", "Choice") { Choices = ["Planned", "In progress", "Closed"] },
                new("ProductNumber", "Product number", "Text"),
                new("Customer", "Customer", "Lookup") { LookupList = Customers },
            ]) with { EntityName = "Order" },
        Selected.List("Sales", "Lists/Customers", [new("Title", "Title", "Text"), new("City", "City", "Text")], Customers) with { EntityName = "Customer" },
    ];

    /// <summary>A SharePoint whose answer to every query has these orders on its pages. Each is there in version 7.</summary>
    /// <param name="page">The ids of the orders on the first page.</param>
    /// <param name="nextPages">Those on each page after it.</param>
    public static async Task<HttpSharePoint> SharePointWithAsync(int[] page, params int[][] nextPages)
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

        static string Items(int[] ids) => string.Join(',', ids.Select(id => $$"""{"_ObjectType_":"SP.ListItem","Id":{{id}},"Title":"Chairs","Due_x0020_Date":null,"Stage":"Planned","ProductNumber":null,"Customer":null,"owshiddenversion":7}"""));
    }

    /// <summary>What each query had set, by the names that CSOM has for it.</summary>
    public static List<Dictionary<string, string>> QueriesTo(HttpSharePoint sharePoint) =>
        sharePoint.SentAs.Where(sent => sent.Body.StartsWith("<Request ", StringComparison.Ordinal)).Select(sent => PropertiesIn(XElement.Parse(sent.Body))).ToList();

    private static Dictionary<string, string> PropertiesIn(XElement request) =>
        request.Descendants().Where(element => element.Name.LocalName == "Property").ToDictionary(p => p.Attribute("Name")!.Value, p => p.Value);

    /// <summary>The model that the tool writes of the two Lists, with samples that are files, and with code of a test's own.</summary>
    public static GeneratedAssembly Compile(IReadOnlyList<string> samples, string code)
    {
        const string implicitUsings = "global using System; global using System.Collections.Generic; global using System.Linq; global using System.Threading.Tasks;";
        const string noComments = "#pragma warning disable CS1591"; // A sample need not have the XML comments that the generated files are checked for.
        return GeneratedAssembly.Compile(
            CodeGenerator.Generate(Lists, new ScaffoldOptions("SalesContext", "Contoso.Sales")).Files, [implicitUsings, .. samples.Select(sample => $"{noComments}\n{sample}"), code]);
    }
}
