using System.Globalization;
using System.Net;
using System.Reflection;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Tests;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// What the scaffolding asks SharePoint for, and what it makes of the answers, with PnP.Core over a stubbed connection. That includes the errors that the tenant tests
/// cannot provoke: the app they run as can read every Site.
/// </summary>
public sealed partial class PnPCoreSchemaReaderTests
{
    private static readonly Uri Site = HttpSharePoint.Site;
    private static readonly SiteList Orders = new(Guid.NewGuid(), "Lists/Orders");
    private static readonly SiteList Customers = new(Guid.NewGuid(), "Lists/Customers");
    private static readonly SiteList Suppliers = new(Guid.NewGuid(), "Lists/Suppliers");
    private static readonly SiteList Everything = new(Guid.NewGuid(), "Lists/Everything");

    /// <summary>The columns of each row in the guide's table of column types, by what the row says. The suppliers are not scaffolded.</summary>
    private static readonly (string Row, HttpSharePoint.Field[] Columns)[] OfEachType =
    [
        ("A line of text, multiple lines, Choice", [new("Line", FieldType.Text), new("Lines", FieldType.Note), new("Stage", FieldType.Choice)]),
        ("Choice with several values", [new("Tags", FieldType.MultiChoice)]),
        ("Number, Currency, Integer, Yes/No", [new("Amount", FieldType.Number), new("Price", FieldType.Currency), new("Pieces", FieldType.Integer), new("Done", FieldType.Boolean)]),
        ("Date and time, date only", [new("Due", FieldType.DateTime) { DisplayFormat = 1 }, new("Day", FieldType.DateTime) { DisplayFormat = 0 }]),
        (
            "Calculated, that gives text or a number",
            [new("Label", FieldType.Calculated) { OutputType = FieldType.Text }, new("Total", FieldType.Calculated) { OutputType = FieldType.Number }]
        ),
        ("Person, several people", [new("Seller", FieldType.User), new("Reviewers", FieldType.User, "UserMulti")]),
        ("Hyperlink", [new("Link", FieldType.URL)]),
        ("Managed metadata, with several terms", [new("Category", FieldType.Invalid, "TaxonomyFieldType"), new("Topics", FieldType.Invalid, "TaxonomyFieldTypeMulti")]),
        ("Lookup to a scaffolded List", [new("Customer", FieldType.Lookup) { LookupList = $"{Customers.Id:B}" }]),
        ("The same, with several values", [new("Orders", FieldType.Lookup, "LookupMulti") { LookupList = $"{Orders.Id:B}" }]),
        (
            "Lookup to a List that is not scaffolded, with several values",
            [new("Supplier", FieldType.Lookup) { LookupList = $"{Suppliers.Id:B}" }, new("Suppliers", FieldType.Lookup, "LookupMulti") { LookupList = $"{Suppliers.Id:B}" }]
        ),
    ];

    [Theory]
    [InlineData(404, "was not found")]
    [InlineData(401, "is not accessible")]
    [InlineData(403, "is not accessible")]
    [InlineData(403, "The app registration needs permission to read it, and so does the user who signed in, if any.")]
    [InlineData(500, "SharePoint answered 500")]
    public async Task A_Site_that_cannot_be_opened_gives_an_error_naming_it(int status, string says)
    {
        var refused = new SharePointRestServiceException(ErrorType.SharePointRestServiceError, status, "", null);
        var reader = new PnPCoreSchemaReader(FailingFactory.With(refused));

        var error = await Assert.ThrowsAsync<ScaffoldingException>(() => reader.FindListsAsync(Site, CancellationToken.None));

        Assert.Contains($"Site {Site} ", error.Message);
        Assert.Contains(says, error.Message);
    }

    [Theory]
    [InlineData("https://contoso.sharepoint.com/sites/hub", "/sites/hub/")]
    [InlineData("https://contoso.sharepoint.com/sites/it%20department", "/sites/it department/")]
    [InlineData("https://contoso.sharepoint.com/", "/")]
    public async Task The_Lists_of_a_Site_are_found_with_their_URLs_on_it_and_what_tells_which_can_be_scaffolded(string site, string folder)
    {
        var ids = Enumerable.Range(0, 5).Select(_ => Guid.NewGuid()).ToList();
        await using var sharePoint = HttpSharePoint.ForPnPCoreAlone();
        sharePoint.AnswerAlone = asked => WebOf(asked,
            ListAt($"{folder}Lists/It orders", ids[0]),
            ListAt($"{folder}Lists/Internal", ids[1], hidden: true),
            ListAt($"{folder}SitePages", ids[2], isSystemList: true, isLibrary: true),
            ListAt($"{folder}_catalogs/users", ids[3], isCatalog: true),
            ListAt($"{folder}Shared Documents", ids[4], isLibrary: true));

        var found = await ReaderOf(sharePoint).FindListsAsync(new Uri(site), CancellationToken.None);

        Assert.Equal(
            [
                new SiteList(ids[0], "Lists/It orders"),
                new SiteList(ids[1], "Lists/Internal") { Hidden = true },
                new SiteList(ids[2], "SitePages") { IsSystem = true, IsDocumentLibrary = true },
                new SiteList(ids[3], "_catalogs/users") { IsSystem = true },
                new SiteList(ids[4], "Shared Documents") { IsDocumentLibrary = true },
            ],
            found);
    }

    /// <summary>SharePoint gives the <c>Title</c> of a column in the language of whoever signs in (verified on a tenant), so two developers would get different files.</summary>
    [Fact]
    public async Task A_column_is_called_what_it_is_in_the_language_of_the_Site_which_is_not_asked_for_a_hidden_one()
    {
        var title = new HttpSharePoint.Field("Title", FieldType.Text) { Title = "Title" };
        await using var sharePoint = Serving(title, new("Secret", FieldType.Text) { Title = "Secret", Hidden = true });
        sharePoint.Answer = _ => (HttpStatusCode.OK, """{"value":"Titel"}""");

        var columns = await ReadAsync(sharePoint);

        Assert.Equal(["Titel", "Secret"], columns.Select(column => column.DisplayName));
        Assert.Equal(
            [$"_api/web/lists(guid'{Orders.Id}')/fields(guid'{title.Id}')/TitleResource/GetValueForUICulture('da-DK')"],
            sharePoint.Batched.Select(asked => asked.Url));
    }

    /// <summary>
    /// The names of the columns come with a batch. By the rules of Thai, PnP.Core finds no <c>/_api</c> in its address, and would send it to a wrong one.
    /// </summary>
    [Theory]
    [InlineData("sv-SE")]
    [InlineData("ar-SA")]
    [InlineData("th-TH")]
    public async Task Lists_are_found_and_read_the_same_in_every_culture_which_the_caller_keeps(string name)
    {
        var culture = CultureInfo.CurrentCulture = new CultureInfo(name);
        await using var sharePoint = Serving(new HttpSharePoint.Field("Title", FieldType.Text));

        Assert.Equal([Orders], await ReaderOf(sharePoint).FindListsAsync(Site, CancellationToken.None));
        Assert.Same(culture, CultureInfo.CurrentCulture);
        Assert.Equal([new ColumnSchema("Title", "Title", "Text")], await ReadAsync(sharePoint));
        Assert.Same(culture, CultureInfo.CurrentCulture);
    }

    [Fact]
    public async Task A_column_has_the_type_that_SharePoint_gives_and_is_required_read_only_hidden_or_of_the_type_of_List_where_it_says_so()
    {
        await using var sharePoint = Serving(
            new("Title", FieldType.Text) { Required = true, FromBaseType = true },
            new("Created", FieldType.DateTime) { ReadOnlyField = true },
            new("Secret", FieldType.Note) { Hidden = true },
            new("Reviewers", FieldType.User, "UserMulti"));

        Assert.Equal(
            [
                new ColumnSchema("Title", "Title", "Text") { Required = true, FromBaseType = true },
                new ColumnSchema("Created", "Created", "DateTime") { ReadOnly = true },
                new ColumnSchema("Secret", "Secret", "Note") { Hidden = true },
                new ColumnSchema("Reviewers", "Reviewers", "UserMulti"),
            ],
            await ReadAsync(sharePoint));
    }

    [Fact]
    public async Task A_Choice_column_has_its_choices_in_the_order_they_have()
    {
        await using var sharePoint = Serving(
            new("Stage", FieldType.Choice) { Choices = ["Planned", "In progress", "Closed"] },
            new("Tags", FieldType.MultiChoice) { Choices = ["Red"] },
            new("Title", FieldType.Text));

        Assert.Equal(["Planned, In progress, Closed", "Red", ""], (await ReadAsync(sharePoint)).Select(column => string.Join(", ", column.Choices)));
    }

    /// <summary>SharePoint has the format of a column in one property. For a number, 0 says that it has no decimals.</summary>
    [Fact]
    public async Task A_DateTime_column_holds_only_a_date_if_SharePoint_shows_it_without_a_time()
    {
        await using var sharePoint = Serving(
            new("Day", FieldType.DateTime) { DisplayFormat = 0 },
            new("Due", FieldType.DateTime) { DisplayFormat = 1 },
            new("Pieces", FieldType.Number) { DisplayFormat = 0 });

        Assert.Equal(["Day"], (await ReadAsync(sharePoint)).Where(column => column.IsDateOnly).Select(column => column.InternalName));
    }

    /// <summary>SharePoint gives it in the format that the column was made with (verified on a tenant). For some columns of its own it gives nothing, or a name.</summary>
    [Theory]
    [InlineData("{422c4ab8-9291-4e0f-9010-7b82464bf3dc}", true)]
    [InlineData("422c4ab8-9291-4e0f-9010-7b82464bf3dc", true)]
    [InlineData("", false)]
    [InlineData("Docs", false)]
    public async Task A_lookup_points_at_the_List_whose_id_it_has_with_or_without_braces_and_at_none_if_it_has_no_id(string lookupList, bool isId)
    {
        await using var sharePoint = Serving(
            new("Customer", FieldType.Lookup) { LookupList = lookupList },
            new("Customers", FieldType.Lookup, "LookupMulti") { LookupList = lookupList },
            new("Title", FieldType.Text));

        Guid? points = isId ? new Guid("422c4ab8-9291-4e0f-9010-7b82464bf3dc") : null;
        Assert.Equal([points, points, null], (await ReadAsync(sharePoint)).Select(column => column.LookupList));
    }

    [Fact]
    public async Task An_extra_column_that_a_lookup_shows_is_told_from_the_lookup()
    {
        await using var sharePoint = Serving(
            new("Customer", FieldType.Lookup),
            new("Customer_x003a_City", FieldType.Lookup) { IsDependentLookup = true },
            new("Title", FieldType.Text));

        Assert.Equal(["Customer_x003a_City"], (await ReadAsync(sharePoint)).Where(column => column.IsDependentLookup).Select(column => column.InternalName));
    }

    /// <summary>
    /// Every List has the column with the status of its items, whether it requires approval or not. Its name is in the language of whoever signs in, as that of any other is, so it is
    /// asked for in the Site's also if the column is hidden.
    /// </summary>
    [Theory]
    [InlineData(true, "Godkendelsesstatus")]
    [InlineData(false, "Approval Status")]
    public async Task A_List_requires_approval_if_SharePoint_says_so_and_then_the_status_is_called_what_it_is_in_the_language_of_the_Site(bool requiresApproval, string statusName)
    {
        var status = new HttpSharePoint.Field("_ModerationStatus", FieldType.ModStat) { Title = "Approval Status", Hidden = true, ReadOnlyField = true, FromBaseType = true };
        await using var sharePoint = Serving(status);
        sharePoint.Lists[Orders.Id] = HttpSharePoint.ListThatMayRequireApproval(Orders.Id, requiresApproval, status);
        sharePoint.Answer = _ => (HttpStatusCode.OK, """{"value":"Godkendelsesstatus"}""");

        var list = Assert.Single(await ReaderOf(sharePoint).ReadListsAsync(Site, [Orders], CancellationToken.None));

        Assert.Equal(requiresApproval, list.RequiresApproval);
        Assert.Equal([new ColumnSchema("_ModerationStatus", statusName, "ModStat") { Hidden = true, ReadOnly = true, FromBaseType = true }], list.Columns);
    }

    /// <summary>The table names a property only where a column becomes two.</summary>
    [Fact]
    public async Task A_column_of_each_type_in_the_guides_table_becomes_what_the_table_says()
    {
        await using var sharePoint = ServingLists((Everything, [.. OfEachType.SelectMany(row => row.Columns)]), (Customers, []), (Orders, []), (Suppliers, []));

        var code = await new Scaffolder(FactoryOf(sharePoint)).ScaffoldAsync(
            [new RequestedSite("Sales", Site, [new(Everything.Url), new(Customers.Url, "Customer"), new(Orders.Url, "Order")])],
            new ScaffoldOptions("SalesContext", "Contoso.Sales"));

        var properties = Property().Matches(code.Files.Single(file => file.Name == "Everything.cs").Content).ToDictionary(p => p.Groups["name"].Value, p => p.Groups["type"].Value);
        Assert.Equal(TableOfColumnTypes(), OfEachType.Select(row => (row.Row, string.Join(", ", row.Columns.SelectMany(column => PropertiesOf(column.InternalName)).Distinct()))));

        IEnumerable<string> PropertiesOf(string column) =>
            new[] { $"{column}Id", $"{column}Ids", column }.Where(properties.ContainsKey).ToList() is [var ids, var items]
                ? [$"{properties[ids]} {ids}", $"{properties[items]} {items}"]
                : [properties[column]];
    }

    /// <summary>What each row of the guide's table says of a column, and the code that it has for it.</summary>
    private static IEnumerable<(string Row, string Properties)> TableOfColumnTypes() =>
        Guides.Text(Guides.Scaffolding).Split('\n')
            .SkipWhile(line => !line.StartsWith("| SharePoint column |", StringComparison.Ordinal))
            .Skip(2)
            .TakeWhile(line => line.StartsWith('|'))
            .Select(line => line.Split('|', StringSplitOptions.TrimEntries))
            .Select(cells => (cells[1], string.Join(", ", Code().Matches(cells[2]).Select(code => code.Groups[1].Value))));

    [GeneratedRegex(@"public (?<type>\S+) (?<name>\w+) \{ get; set; \}")]
    private static partial Regex Property();

    [GeneratedRegex("`([^`]+)`")]
    private static partial Regex Code();

    /// <summary>As when somebody deletes a column while the tool runs. The List is there all the same.</summary>
    [Fact]
    public async Task Each_column_that_SharePoint_has_no_name_for_is_named_in_the_error_with_its_List()
    {
        HttpSharePoint.Field stage = new("Stage", FieldType.Text), price = new("Price", FieldType.Currency);
        await using var sharePoint = Serving(new("Title", FieldType.Text), stage, price, new("City", FieldType.Text));
        var names = sharePoint.Answer;
        sharePoint.Answer = asked =>
            asked.Url.Contains($"{stage.Id}", StringComparison.Ordinal) ? (HttpStatusCode.NotFound, HttpSharePoint.Error("-2147024809, System.ArgumentException", "Kolonnen findes ikke."))
            : asked.Url.Contains($"{price.Id}", StringComparison.Ordinal) ? (HttpStatusCode.InternalServerError, HttpSharePoint.Error("-1, Microsoft.SharePoint.SPException", "Der opstod en fejl."))
            : names(asked);

        var error = await Assert.ThrowsAsync<ScaffoldingException>(() => ReadAsync(sharePoint));

        Assert.Equal(
            [
                $"Column 'Stage' of List Lists/Orders on Site {Site} was not found.",
                $"Column 'Price' of List Lists/Orders on Site {Site} could not be read: SharePoint answered 500.",
            ],
            error.Problems);
    }

    /// <summary>PnP.Core keeps a request that has failed in the batch of its context, and would send it again along with that for the next List.</summary>
    [Fact]
    public async Task A_List_that_cannot_be_read_does_not_keep_the_next_from_being_read()
    {
        await using var sharePoint = ServingLists((Orders, []), (Customers, [new("Title", FieldType.Text)]));
        var (alone, names, loaded) = (sharePoint.AnswerAlone, sharePoint.Answer, 0);
        var refusal = (HttpStatusCode.InternalServerError, HttpSharePoint.Error("-1, Microsoft.SharePoint.SPException", "Der opstod en fejl."));
        sharePoint.AnswerAlone = asked => asked.EndsWith("/_api/web/lists", StringComparison.Ordinal) && ++loaded == 1 ? refusal : alone(asked);
        sharePoint.Answer = asked =>
            asked.Url.Contains("/fields(", StringComparison.Ordinal) ? names(asked)
            : asked.Url.Contains($"{Orders.Id}", StringComparison.Ordinal) ? refusal
            : (HttpStatusCode.OK, $$"""{"value":[{{sharePoint.Lists[Customers.Id]}}]}""");

        var error = await Assert.ThrowsAsync<ScaffoldingException>(() => ReaderOf(sharePoint).ReadListsAsync(Site, [Orders, Customers], CancellationToken.None));

        Assert.Equal([$"List Lists/Orders on Site {Site} could not be read: SharePoint answered 500."], error.Problems);
        Assert.DoesNotContain(sharePoint.Batched, asked => asked.Url.Contains("$filter=", StringComparison.Ordinal));
    }

    /// <summary>
    /// As when a firewall drops the connection without a word. PnP.Core 1.18 and 1.19 read the answer to a <c>$batch</c>, which the names of columns come with, outside their
    /// time limit.
    /// </summary>
    [Theory]
    [InlineData("_api/web", "Site https://contoso.sharepoint.com/sites/a")]
    [InlineData("_api/web/lists", "List Lists/Orders on Site https://contoso.sharepoint.com/sites/a")]
    [InlineData("_api/$batch", "List Lists/Orders on Site https://contoso.sharepoint.com/sites/a")]
    public async Task The_tool_gives_up_an_answer_that_stalls_and_says_what_it_was_reading(string stalls, string reading)
    {
        await using var sharePoint = Serving(new HttpSharePoint.Field("Title", FieldType.Text));
        sharePoint.Arrives = url => url == stalls ? Arrival.Stalls : Arrival.Whole;
        var scaffolder = SharePointSignIn.ScaffolderWith(new SignedIn(), services => services
            .AddPnPCore(options => options.HttpRequests.Timeout = 1)
            .Services.AddHttpClient(nameof(SharePointRestClient)).ConfigurePrimaryHttpMessageHandler(() => sharePoint));

        var error = await Assert.ThrowsAsync<ScaffoldingException>(() => scaffolder
            .ScaffoldAsync([new RequestedSite("Sales", Site, [new(Orders.Url)])], new ScaffoldOptions("SalesContext", "Contoso.Sales"))
            .WaitAsync(TimeSpan.FromMinutes(3))); // It takes a second, but a machine of GitHub's has stood still for more than 30.

        Assert.Equal([$"{reading} could not be read: SharePoint did not answer in time. Run the tool again."], error.Problems);
    }

    /// <summary>What the reader makes of the columns of <see cref="Orders"/>.</summary>
    private static async Task<IReadOnlyList<ColumnSchema>> ReadAsync(HttpSharePoint sharePoint)
    {
        var read = Assert.Single(await ReaderOf(sharePoint).ReadListsAsync(Site, [Orders], CancellationToken.None));
        Assert.Equal((Orders.Id, Orders.Url), (read.Id, read.Url));
        return read.Columns;
    }

    /// <summary>A Danish Site whose <see cref="Orders"/> have these columns, each called by its internal name there.</summary>
    private static HttpSharePoint Serving(params HttpSharePoint.Field[] columns) => ServingLists((Orders, columns));

    /// <summary>The same with these Lists.</summary>
    private static HttpSharePoint ServingLists(params (SiteList List, HttpSharePoint.Field[] Columns)[] lists)
    {
        var sharePoint = HttpSharePoint.ForPnPCoreAlone();
        sharePoint.AnswerAlone = asked => WebOf(asked, [.. lists.Select(served => ListAt($"{Site.AbsolutePath}/{served.List.Url}", served.List.Id))]);
        sharePoint.Answer = asked =>
            (HttpStatusCode.OK, $$"""{"value":"{{lists.SelectMany(served => served.Columns).Single(column => asked.Url.Contains($"{column.Id}", StringComparison.Ordinal)).InternalName}}"}""");
        foreach (var (list, columns) in lists)
        {
            sharePoint.Lists[list.Id] = HttpSharePoint.ListOf(list.Id, columns);
        }

        return sharePoint;
    }

    private static PnPCoreSchemaReader ReaderOf(HttpSharePoint sharePoint) => new(FactoryOf(sharePoint));

    private static IPnPContextFactory FactoryOf(HttpSharePoint sharePoint) => sharePoint.Services.GetRequiredService<IPnPContextFactory>();

    /// <summary>What SharePoint says of a Danish Site with these Lists, to whoever asks for that; <c>null</c> for another request.</summary>
    private static (HttpStatusCode, string)? WebOf(string asked, params JsonObject[] lists) =>
        asked.EndsWith("/_api/web", StringComparison.Ordinal)
            ? (HttpStatusCode.OK, new JsonObject { ["Id"] = Guid.NewGuid(), ["Language"] = 1030, ["Lists"] = new JsonArray([.. lists]) }.ToJsonString())
            : null;

    /// <summary>A List as SharePoint has it among those of its Site.</summary>
    private static JsonObject ListAt(string folder, Guid id, bool hidden = false, bool isSystemList = false, bool isCatalog = false, bool isLibrary = false) =>
        new()
        {
            ["Id"] = id,
            ["Hidden"] = hidden,
            ["IsSystemList"] = isSystemList,
            ["IsCatalog"] = isCatalog,
            ["BaseType"] = isLibrary ? 1 : 0,
            ["RootFolder"] = new JsonObject { ["ServerRelativeUrl"] = folder },
        };

    private sealed class SignedIn : IAuthenticationProvider
    {
        public Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request) => Task.CompletedTask;

        public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) => Task.FromResult("");

        public Task<string> GetAccessTokenAsync(Uri resource) => Task.FromResult("");
    }

    public class FailingFactory : DispatchProxy
    {
        private Exception _error = null!;

        public static IPnPContextFactory With(Exception error)
        {
            var factory = Create<IPnPContextFactory, FailingFactory>();
            ((FailingFactory)(object)factory)._error = error;
            return factory;
        }

        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args) => throw _error;
    }
}
