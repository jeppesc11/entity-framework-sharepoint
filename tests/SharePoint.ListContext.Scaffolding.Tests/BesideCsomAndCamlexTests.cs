using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using CamlexNET;
using Microsoft.SharePoint.Client;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The library in one project with Microsoft's CSOM and Camlex, which much code for SharePoint Lists is written with: so an application can begin with one List,
/// and leave the rest as it is.
/// </summary>
public sealed partial class BesideCsomAndCamlexTests
{
    [Fact]
    public async Task A_query_of_the_library_and_one_that_Camlex_writes_and_CSOM_sends_run_beside_each_other_with_the_same_filter()
    {
        var (gateway, list) = Notes.Fake();
        list.Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Chairs", ["owshiddenversion"] = 1 }));
        await using var context = Notes.Context(gateway);
        var sharePoint = new CsomAnswers("""{"_ObjectType_":"SP.ListItem","Id":1,"Title":"Chairs"}""");
        using var csom = new ClientContext("https://contoso.sharepoint.com/sites/a") { WebRequestExecutorFactory = sharePoint };

        var note = Assert.Single(await context.Notes.Where(n => n.Title == "Chairs").ToListAsync());
        var items = csom.Web.GetList("/sites/a/Lists/Notes").GetItems(Camlex.Query().Where(x => (string)x["Title"] == "Chairs").ToCamlQuery());
        csom.Load(items);
        await csom.ExecuteQueryAsync();

        Assert.Equal((note.Id, note.Title), (Assert.Single(items).Id, (string)items[0]["Title"]));
        Assert.Equal(WhereIn(Assert.Single(gateway.CamlRequests).ViewXml), WhereIn(SentView(Assert.Single(sharePoint.Sent))));

        static string WhereIn(string view) => XElement.Parse(view).Descendants("Where").Single().ToString();
        static string SentView(string request) =>
            XElement.Parse(request).Descendants().Single(element => element.Name.LocalName == "Property" && element.Attribute("Name")?.Value == "ViewXml").Value;
    }

    [Fact]
    public void The_guide_names_the_versions_that_this_is_tried_with()
    {
        var project = Guides.Text("tests/SharePoint.ListContext.Scaffolding.Tests/SharePoint.ListContext.Scaffolding.Tests.csproj");
        var guide = Guides.Prose(Guides.Alternatives);

        Assert.All(["Microsoft.SharePointOnline.CSOM", "Camlex.Client.dll"], package =>
            Assert.Matches($"`{Regex.Escape(package)}`,? {Regex.Escape(VersionOf(package))}", guide));

        string VersionOf(string package) =>
            XElement.Parse(project).Descendants("PackageReference").Single(reference => reference.Attribute("Include")!.Value == package).Attribute("Version")!.Value;
    }

    /// <summary>A SharePoint that answers each request of CSOM with these items, over no connection.</summary>
    private sealed class CsomAnswers(string items) : WebRequestExecutorFactory
    {
        public List<string> Sent { get; } = [];

        public override WebRequestExecutor CreateWebRequestExecutor(ClientRuntimeContext context, string requestUrl) => new Answer(this, items);
    }

    private sealed class Answer(CsomAnswers sharePoint, string items) : WebRequestExecutor
    {
        private readonly MemoryStream _request = new();
        private string _answer = "";

        public override string RequestContentType { get; set; } = "";

        public override string RequestMethod { get; set; } = "";

        public override bool RequestKeepAlive { get; set; }

        public override WebHeaderCollection RequestHeaders { get; } = [];

        public override HttpStatusCode StatusCode => HttpStatusCode.OK;

        public override string ResponseContentType => "application/json";

        public override WebHeaderCollection ResponseHeaders { get; } = [];

        public override Stream GetRequestStream() => _request;

        public override Stream GetResponseStream() => new MemoryStream(Encoding.UTF8.GetBytes(_answer));

        public override void Execute()
        {
            var request = Encoding.UTF8.GetString(_request.ToArray());
            sharePoint.Sent.Add(request);
            _answer = $$"""
                [{"SchemaVersion":"15.0.0.0","LibraryVersion":"16.0.0.0","ErrorInfo":null},
                 {{QueryId().Match(request).Groups[1].Value}},{"_ObjectType_":"SP.ListItemCollection","_Child_Items_":[{{items}}]}]
                """;
        }

        public override Task ExecuteAsync()
        {
            Execute();
            return Task.CompletedTask;
        }
    }

    [GeneratedRegex(@"<Query Id=""(\d+)""")]
    private static partial Regex QueryId();
}
