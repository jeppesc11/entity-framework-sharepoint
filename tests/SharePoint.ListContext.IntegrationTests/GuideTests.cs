using System.Globalization;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;
using SharePoint.Lists.Scaffolding.Tests;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// The samples of the guides, on the Lists and the items of the Playground's templates, with the model that the guides' own command scaffolds of them. The unit
/// tests run the samples over a fake, which answers most filters with all the items it holds: these tell whether what they find is right.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class GuideTests(CrossSites sites, ITestOutputHelper log) : IDisposable
{
    /// <summary>
    /// By words that only one sample has: statements to run after it, which print what it found or did, and all that is printed then. Those that are not here
    /// have to run without an error.
    /// </summary>
    private static readonly (string Words, string AndThen, string Printed)[] Results =
    [
        ("var contracts =", "Print(contracts.Select(c => c.FileName));", "contract.txt"),
        ("string? stage = \"Planned\";", "Print(found.Select(o => o.Title));",
            "Cabinets, Chairs, Lamps, Shelves, Curtains, Chairs for the canteen, Tables for the meeting room"),
        ("var planned =", "Print(planned.Select(o => o.Title));", "Cabinets, Chairs, Lamps, Shelves, Curtains, Chairs for the canteen, Tables for the meeting room"),
        ("var either =", "Print(either.Select(o => o.Id).Order());", "1, 2, 3, 4, 5, 8, 9, 11, 12"),
        ("open.GroupBy(", "", "Planned: 7\nIn progress: 4"),
        ("var lastId = 0;", "Print(page.Select(o => o.Id));", "1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14"),
        ("var last = new {", "Print(next.Select(o => o.Title));", "Chairs for the canteen, Tables for the meeting room"),
        ("var withAnyWord =", "Print(withAnyWord.Select(o => o.Id).Order()); Print([withEveryWord.Count]);", "1, 3, 11\n0"),
        ("var untouched =", "Print(untouched.Select(o => o.Id).Order());", "1, 3, 5, 7, 8, 11, 12"),
        ("var orders = await context.Orders\n    .Include(o => o.Customer)\n    .Where(o => o.Customer!.City == \"Aarhus\")",
            "Print(orders.OrderBy(o => o.Id).Select(o => $\"{o.Id} {o.Customer!.Title}\"));",
            "1 Fabrikam, 3 Adventure Works, 4 Fabrikam, 5 Litware, 8 Adventure Works, 9 Fabrikam, 11 Litware"),
        ("var dearest =", "Print(dearest.Select(o => o.Title));", "Cabinets, Tables, Desks, Tables for the meeting room"),
        ("var rows = await context.Orders.Select(", "Print(rows.Where(r => r.City == null).Select(r => r.Title).Append($\"{rows.Count}\"));",
            "From the old catalogue, Samples, 14"),
        ("var cards =",
            "Print(cards.Where(c => c.City == null).Select(c => c.Title)); Print(cards.Where(c => c.DueYear == null).Select(c => c.Title)); Print([cards.Count, cards.Count(c => c.IsInAarhus)]);",
            "From the old catalogue, Samples\nCabinets, Samples\n14, 7"),
        ("var withCustomer =", "Print(withCustomer.OrderBy(o => o.Id).Select(o => o.Customer!.Title).Distinct().Append($\"{withCustomer.Count}\"));",
            "Fabrikam, Northwind, Adventure Works, Litware, Tailspin Toys, Wingtip Toys, Proseware, 12"),
        ("var ordersOf =", "",
            "Fabrikam: 3\nNorthwind: 2\nAdventure Works: 2\nTailspin Toys: 1\nWingtip Toys: 1\nLitware: 2\nProseware: 1\nCoho Vineyard: 0"),
        ("var shipments =", "Print(shipments.Select(s => $\"{s.Title}: {string.Join('+', s.Orders!.Select(o => o.Customer!.Title))}\"));"
            + "Print(cities.Select(s => $\"{s.Title}: {string.Join('+', s.Cities)}\"));",
            "Aarhus: Fabrikam+Adventure Works, Copenhagen: Northwind+Northwind, Jutland: Litware+Wingtip Toys+Fabrikam, Nothing packed yet: \n" +
            "Aarhus: Aarhus+Aarhus, Copenhagen: Copenhagen+Copenhagen, Jutland: Aarhus+Aalborg+Aarhus, Nothing packed yet: "),
        ("var withOne =",
            "foreach (var some in new[] { withOne, withAnyOfThese, withNoneOfThese, withPlanned, withNothing }) Print(some.OrderBy(s => s.Id).Select(s => s.Title));",
            "Jutland\nAarhus, Jutland\nCopenhagen, Nothing packed yet\nAarhus, Copenhagen, Jutland\nNothing packed yet"),
        ("await context.Orders.FindAsync(5); // null", "Print([one!.Title, .. many.OrderBy(o => o.Id).Select(o => o.Title)]);", "Shelves, Shelves, Cabinets, From the old catalogue"),

        // From here on the samples write.
        ("var order = new Order { Title = \"Chairs\"",
            "await using var other = factory.Create(); var saved = await other.Orders.Include(o => o.Customer).SingleAsync(o => o.Id == order.Id); Print([saved.Title, saved.Stage, saved.Customer!.Title]);",
            "Chairs, In progress, Fabrikam"),
        ("var customer = new Customer {",
            "var lamps = await context.Orders.Include(o => o.Customer).OrderByDescending(o => o.Id).FirstAsync(); Print([lamps.Title, lamps.Customer!.City]);",
            "Lamps, Odense"),
        ("var shipment = await context.Shipments.FirstAsync(", "Print((await context.Shipments.FindAsync(shipment.Id))!.OrdersIds!);", "1, 3, 8"),
        ("OrdersIds = [desks.Id, lamps.Id]",
            "var odense = await context.Shipments.Include(s => s.Orders).SingleAsync(s => s.Title == \"Odense\"); Print(odense.Orders!.OrderBy(o => o.Id).Select(o => o.Title));",
            "Desks, Lamps"),
        ("late.ForEach(",
            "Print([$\"{await context.Orders.AnyAsync(o => o.Stage == \"Planned\" && o.DueDate < DateTime.UtcNow)}\", .. (await context.Orders.OrderByDescending(o => o.Id).Take(2).ToListAsync()).Select(o => o.Title)]);",
            "False, Lamps, Tables"),
        ("context.DiscardPendingChange(order); // It is still registered", "Print([(await context.Orders.FindAsync(order.Id))!.Stage]);", "Closed"),
        ("overwrite: true);", "await context.SaveChangesAsync(); var five = await context.Orders.FindAsync(5); Print([five!.Title, five.Stage]);", "Shelves, Closed"),
        ("context.EnsureUsersAsync(", "Print([ids.Count]);", "0"),
        ("var packed =", "Print(packed.Where(s => s.Title == \"Aarhus\").Select(s => string.Join('+', s.OrdersIds!))); Print(titles.Order());",
            "1+3+8\nAarhus: Chairs, Lamps, Cabinets, Copenhagen: Tables, Tables for the meeting room, Jutland: Shelves, Curtains, Chairs, Nothing packed yet: , Odense: Desks, Lamps"),
        ("Uri[] countries =", "Print(open.Single(o => o.country == countries[1]).orders.OrderBy(o => o.DueDate).Select(o => o.Title));", "Chairs, Lamps, Benches"),
        ("overview.AddRange(", "Print([overview.Count]);", "0"),
    ];

    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"listcontext-it-{Guid.NewGuid():N}");

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    [TenantFact]
    public async Task Every_sample_of_the_guides_finds_and_saves_what_it_says()
    {
        var recorded = new RecordingOutput(log);
        await using (var tenant = new Tenant(output: null))
        {
            await ProvisionAsync(tenant, "hub", sites.Hub);
            await ProvisionAsync(tenant, "sales-denmark", sites.Customer1);
            await ProvisionAsync(tenant, "sales-sweden", sites.Customer2);
        }

        var (files, warnings) = await ScaffoldAsync(HereInsteadOfContoso(Guides.Commands(Guides.Scaffolding).First()));
        Assert.Empty(warnings);
        Assert.Equal(3, Guides.SamplesUsing(Guides.Scaffolding).Count(s => GuideSamples.IsGenerated(HereInsteadOfContoso(s), files)));

        // The one left out signs in in the browser.
        var samples = GuideSamples.Compile(
            Guides.Scaffolding,
            files,
            Guides.SamplesUsing(Guides.Scaffolding).Where(s => !s.Contains("new InteractiveAuthenticationProvider(", StringComparison.Ordinal)).Select(HereInsteadOfContoso).ToList(),
            sample => ResultOf(sample)?.AndThen is { Length: > 0 } andThen
                ? $"{andThen}\nstatic void Print<T>(IEnumerable<T> found) => Console.WriteLine(string.Join(\", \", found));"
                : "");
        Assert.All(Results, result => samples.StatementsWith(result.Words));

        var contextType = samples.Assembly.Type("Contoso.Sales.SalesContext");
        await using var sales = new Tenant(recorded, services => ScaffoldTests.AddListContext(services, contextType, []));
        await using var scope = sales.Scope();
        var factory = (IListContextFactory<ListContext>)scope.ServiceProvider.GetRequiredService(typeof(IListContextFactory<>).MakeGenericType(contextType));

        dynamic contracts = Activator.CreateInstance(samples.Assembly.Type("Contoso.Sales.ContractFiles"), scope.ServiceProvider.GetRequiredService<IPnPContextFactory>())!;
        using (var content = new MemoryStream(Encoding.UTF8.GetBytes("Five desks, please.")))
        {
            await (Task)contracts.SaveAsync(sites.Customer1, 5, "contract.txt", content);
        }

        await FindsWithCamlOfItsOwnAsync(samples.Assembly.Type("Contoso.Sales.OrdersByTitle"), scope.ServiceProvider.GetRequiredService<IPnPContextFactory>(), factory);

        var wrong = new List<string>();
        foreach (var statements in samples.Statements)
        {
            var printed = (await samples.RunAsync(statements, factory)).TrimEnd('\n');
            log.WriteLine($"{statements}\n--> {printed}\n");
            if (ResultOf(statements) is { } result && printed != result.Printed)
            {
                wrong.Add($"{statements}\nprinted:\n{printed}\ninstead of:\n{result.Printed}");
            }
        }

        Assert.True(wrong.Count == 0, string.Join("\n\n", wrong));

        // The two orders and their shipment once more, with a title that is too long for SharePoint.
        var halfway = GuideSamples.Compile(Guides.Scaffolding, files, [GuideSamples.StoppedHalfway()]);
        await using (var again = new Tenant(log, services => ScaffoldTests.AddListContext(services, halfway.Assembly.Type("Contoso.Sales.SalesContext"), [])))
        {
            await using var scopeAgain = again.Scope();
            var factoryAgain = (IListContextFactory<ListContext>)scopeAgain.ServiceProvider.GetRequiredService(
                typeof(IListContextFactory<>).MakeGenericType(halfway.Assembly.Type("Contoso.Sales.SalesContext")));
            Assert.Equal(GuideSamples.PrintedByStoppedHalfway, await halfway.RunAsync(halfway.Statements.Single(), factoryAgain));
        }

        // Last, since the other samples look for the stages that the orders have.
        dynamic corrections = Activator.CreateInstance(samples.Assembly.Type("Contoso.Sales.OrderCorrections"), scope.ServiceProvider.GetRequiredService<IPnPContextFactory>())!;
        await (Task)corrections.SetStageAsync(sites.Customer1, new[] { 1, 2, 1_000_000 }, "Closed"); // The last one is not there.
        using var denmark = await sales.PnPContextAsync(sites.Customer1);
        var orders = await denmark.Web.Lists.GetByTitleAsync("Orders", l => l.Id);
        Assert.Equal(["Closed", "Closed"], [(await orders.Items.GetByIdAsync(1))["Stage"], (await orders.Items.GetByIdAsync(2))["Stage"]]);

        // What the guides show of the log and of a Query Plan is what they give here too, but for the time that a query takes and the items that it finds.
        var shown = Guides.All.SelectMany(guide => Guides.Samples(guide, "text")).ToList();
        var logged = recorded.Lines.Select(Guides.WithoutFigures).ToList();
        Assert.All(Guides.LinesOfQueriesThatRan.Select(HereInsteadOfContoso).Select(Guides.WithoutFigures), line => Assert.Contains(logged, l => l.EndsWith(line, StringComparison.Ordinal)));
        var plan = await samples.RunAsync(samples.StatementsWith("ToQueryPlanAsync"), factory);
        Assert.Contains(HereInsteadOfContoso(shown.Single(s => s.StartsWith("1. ", StringComparison.Ordinal))), plan);
    }

    /// <summary>The sample with CAML of its own: orders with their customers in the order of their titles, which can be saved, and none after the last. What it saves is what was there.</summary>
    private static async Task FindsWithCamlOfItsOwnAsync(Type ordersByTitle, IPnPContextFactory sites, IListContextFactory<ListContext> factory)
    {
        await using var context = factory.Create();
        dynamic sample = Activator.CreateInstance(ordersByTitle, sites, context)!;

        dynamic orders = await sample.AfterAsync("Curtains", 7);
        var found = new List<string>();
        foreach (var order in orders)
        {
            found.Add($"{order.Id} {order.Title}: {order.Customer?.Title}");
        }

        Assert.Equal(
            [
                "4 Desks: Fabrikam", "13 From the old catalogue: ", "3 Lamps: Adventure Works", "14 Samples: ", "5 Shelves: Litware", "9 Stools: Fabrikam", "2 Tables: Northwind",
                "12 Tables for the meeting room: Northwind",
            ],
            found);
        Assert.Equal(7, (await sample.AfterAsync("Curtains", 6))[0].Id); // The same title, and a higher id.
        Assert.Equal(0, (await sample.AfterAsync("Tables for the meeting room", 12)).Count);

        ((dynamic)context).Orders.Update(orders[0]);
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    /// <summary>
    /// What the guide shows as JSON, on Lists of its own, since the Playground's have no such columns. They are on the Site that has
    /// terms. One product has a value in every column, and one in none.
    /// </summary>
    [TenantFact]
    public async Task A_product_is_written_as_JSON_with_the_parts_of_each_value_and_null_or_an_empty_list_where_there_is_none_and_read_back()
    {
        await using (var tenant = new Tenant(output: null))
        {
            await ProvisionProductsAsync(tenant);
        }

        var (files, _) = await ScaffoldAsync(
            $"dotnet listcontext scaffold --site Sales={sites.Customer1} --list Lists/Products=Product --context SalesContext --namespace Contoso.Sales --output Model");
        var assembly = GeneratedAssembly.Compile(files, GuideSamples.AsProgram("return await context.Products.OrderBy(p => p.Title).ToListAsync();"));
        var contextType = assembly.Type("Contoso.Sales.SalesContext");
        await using var sales = new Tenant(log, services => ScaffoldTests.AddListContext(services, contextType, []));
        await using var scope = sales.Scope();

        var products = (IReadOnlyList<object>)await assembly.RunAsync((ListContext)scope.ServiceProvider.GetRequiredService(contextType));

        var terms = sites.Terms!.Terms;
        Assert.Equal(
            [
                $$"""{"id":1,"title":"Chairs","link":{"url":"https://contoso.com/chairs","description":"Our chairs"},"category":{"termId":"{{terms["Cloud"]}}","label":"Cloud"},"topics":[{"termId":"{{terms["AI"]}}","label":"AI"},{"termId":"{{terms["Cloud"]}}","label":"Cloud"}],"supplier":{"lookupId":1,"lookupValue":"Fabrikam"},"suppliers":[{"lookupId":1,"lookupValue":"Fabrikam"},{"lookupId":2,"lookupValue":"Northwind"}]}""",
                """{"id":2,"title":"Samples","link":null,"category":null,"topics":[],"supplier":null,"suppliers":[]}""",
            ],
            products.Select(Written));
        Assert.All(products, product => Assert.Equal(Written(product), Written(JsonSerializer.Deserialize(Written(product), product.GetType(), JsonSerializerOptions.Web)!)));

        static string Written(object product) => JsonSerializer.Serialize(product, JsonSerializerOptions.Web);
    }

    /// <summary>
    /// The task that the guide to alternatives does twice: with PnP.Core alone, and as the README does it. It changes the orders that the other samples look for, so
    /// it has Lists of its own, on the hub. Of the planned orders in them, twelve are for customers in Aarhus: two more than the task takes. First, while nothing is
    /// changed, the guide's example of leaving the library reads the ten that the query finds, into the same classes.
    /// </summary>
    [TenantFact]
    public async Task The_guide_to_alternatives_reads_the_same_ten_orders_without_the_library_and_both_its_versions_start_them()
    {
        const string prepare = """
            var begun = await context.Orders.Where(o => o.Stage == "In progress").ToListAsync();
            begun.ForEach(o => o.Stage = "Closed");
            context.Orders.UpdateRange(begun, o => o.Stage);
            context.Orders.AddRange(Enumerable.Range(1, 7).Select(day =>
                new Order { Title = $"Due {day} January", Stage = "Planned", CustomerId = 1, DueDate = new DateTime(2027, 1, day, 9, 0, 0, DateTimeKind.Utc) }));
            context.Orders.Add(new Order { Title = "For nobody", Stage = "Planned" });
            await context.SaveChangesAsync();
            """;
        const string printAndPutBack = """
            var started = await context.Orders.Where(o => o.Stage == "In progress").OrderBy(o => o.DueDate).ToListAsync();
            Console.WriteLine(string.Join(", ", started.Select(o => o.Title)));
            started.ForEach(o => o.Stage = "Planned");
            context.Orders.UpdateRange(started, o => o.Stage);
            await context.SaveChangesAsync();
            """;
        var printFound = $"{GuideSamples.FirstQueryOfTheReadme}.ToListAsync();\nConsole.WriteLine(System.Text.Json.JsonSerializer.Serialize(orders));";
        var printPlan = $"{GuideSamples.FirstQueryOfTheReadme}.ToQueryPlanAsync());".Replace("var orders = ", "Console.WriteLine(");
        await using (var tenant = new Tenant(output: null))
        {
            await ProvisionAsync(tenant, "sales-denmark", sites.Hub);
        }

        var command = Guides.Commands(Guides.Readme).First().Replace("https://contoso.sharepoint.com/sites/sales-denmark", $"{sites.Hub}");
        var (files, _) = await ScaffoldAsync($"{command} --list Lists/Orders=Order --list Lists/Customers=Customer");
        var samples = GuideSamples.Compile(Guides.Readme, files, [.. Guides.Samples(Guides.Alternatives, "csharp"), prepare, printPlan, printFound, printAndPutBack]);
        var contextType = samples.Assembly.Type("Contoso.Sales.SalesContext");
        await using var sales = new Tenant(log, services => ScaffoldTests.AddListContext(services, contextType, []));
        await using var scope = sales.Scope();
        var factory = (IListContextFactory<ListContext>)scope.ServiceProvider.GetRequiredService(typeof(IListContextFactory<>).MakeGenericType(contextType));
        await samples.RunAsync(prepare, factory);

        var view = (await samples.RunAsync(printPlan, factory)).Split('\n').Select(line => line.Trim()).Single(line => line.StartsWith("<View ", StringComparison.Ordinal));
        Assert.Contains(view, Guides.Text(Guides.Alternatives), StringComparison.Ordinal); // The columns of the real Lists give the CAML that the guide shows.
        dynamic afterLeaving = Activator.CreateInstance(samples.Assembly.Type("Contoso.Sales.OrdersByCaml"), scope.ServiceProvider.GetRequiredService<IPnPContextFactory>())!;
        var readWithoutTheLibrary = JsonSerializer.Serialize((object)await afterLeaving.PlannedInAarhusAsync(sites.Hub));
        log.WriteLine(readWithoutTheLibrary);
        Assert.Equal((await samples.RunAsync(printFound, factory)).TrimEnd('\n'), readWithoutTheLibrary);
        Assert.Contains("\"Customer\":{\"Id\":1,", readWithoutTheLibrary);
        Assert.Contains("\"DueDate\":\"2027-01-06T09:00:00Z\"", readWithoutTheLibrary);

        dynamic withPnPCore = Activator.CreateInstance(samples.Assembly.Type("Contoso.Sales.PlannedOrders"), scope.ServiceProvider.GetRequiredService<IPnPContextFactory>())!;
        await (Task)withPnPCore.StartAsync(sites.Hub);
        var startedWithPnPCore = await samples.RunAsync(printAndPutBack, factory);
        await samples.RunAsync(samples.StatementsWith("context.Orders.Update(order, o => o.Stage);"), factory);
        var startedHere = await samples.RunAsync(printAndPutBack, factory);

        const string dueFirst = "Cabinets, Chairs, Lamps, Shelves, Due 1 January, Due 2 January, Due 3 January, Due 4 January, Due 5 January, Due 6 January\n";
        Assert.Equal((dueFirst, dueFirst), (startedWithPnPCore, startedHere));
    }

    /// <summary>
    /// The class of the guide to several Sites, on Lists as those of its example, but with the addresses, the columns and the choice called what the guide's class and text call them. No other test has
    /// Lists at these addresses.
    /// </summary>
    [TenantFact]
    public async Task The_class_for_Sites_whose_Lists_are_called_something_else_reads_and_saves_orders_there_and_a_choice_it_cannot_map_is_not_found()
    {
        const string countByChoice = """
            Console.WriteLine($"{(await context.Orders.Where(o => o.Stage == "Planned").ToListAsync()).Count} Planned");
            Console.WriteLine($"{await context.Orders.AnyAsync(o => o.Stage == "Planlagt")}");
            """;
        await using (var tenant = new Tenant(output: null))
        {
            await ProvisionAsync(tenant, Guides.ListsOf("sales-denmark").Where(list => list.Attribute("Title")!.Value is "Customers" or "Orders").Select(CalledSomethingElse), sites.Customer1);
        }

        // The Lists it would be scaffolded from need not be there: the Playground has the files that the command gives.
        var files = Directory.GetFiles(Path.Combine(Guides.Repository, Guides.Playground, "Model"), "*.cs").Where(path => !path.EndsWith(".Own.cs", StringComparison.Ordinal))
            .Select(path => new Scaffolding.ScaffoldedFile(Path.GetFileName(path), File.ReadAllText(path)))
            .ToList();
        var samples = GuideSamples.Compile(
            Guides.Scaffolding,
            files,
            [.. Guides.Samples("docs/sites.md", "csharp").Where(s => s.Contains("class ImportedSalesContext", StringComparison.Ordinal)), GuideSamples.ReadsAndSavesOrders, countByChoice]);
        var contextType = samples.Assembly.Type("Contoso.Sales.ImportedSalesContext");
        await using var sales = new Tenant(log, services => ScaffoldTests.AddListContext(services, contextType, [("Hub", sites.Hub), ("Sales", sites.Customer1)]));
        await using var scope = sales.Scope();
        var factory = (IListContextFactory<ListContext>)scope.ServiceProvider.GetRequiredService(typeof(IListContextFactory<>).MakeGenericType(contextType));

        Assert.Equal("0 Planned\nTrue\n", await samples.RunAsync(countByChoice, factory));
        Assert.Equal("Chairs for Fabrikam, due 2026-03-02\nChairs, due 2027-03-01\nLamps, due 2027-04-01\n", await samples.RunAsync(GuideSamples.ReadsAndSavesOrders, factory));
    }

    /// <summary>Customer Site 2 was made in Danish, and the other in English.</summary>
    [TenantFact]
    public async Task The_library_that_a_Site_comes_with_is_only_called_Shared_Documents_on_a_Site_in_English()
    {
        await using var tenant = new Tenant(log);

        Assert.Equal("Shared Documents", await LibraryOfAsync(sites.Customer1));
        Assert.NotEqual("Shared Documents", await LibraryOfAsync(sites.Customer2));

        async Task<string> LibraryOfAsync(Uri site)
        {
            using var context = await tenant.PnPContextAsync(site);
            var headers = new Dictionary<string, string> { ["Accept"] = "application/json;odata=nometadata" };
            var folder = await context.Web.ExecuteRequestAsync(
                new ApiRequest(HttpMethod.Get, ApiRequestType.SPORest, "_api/web/DefaultDocumentLibrary/RootFolder?$select=ServerRelativeUrl", "", headers));
            var url = JsonDocument.Parse(folder.Response).RootElement.GetProperty("ServerRelativeUrl").GetString()!;
            log.WriteLine(url);
            return url[(site.AbsolutePath.Length + 1)..];
        }
    }

    /// <summary>A List of the Playground's templates as the guide to several Sites has it on a Site whose Lists were made by hand.</summary>
    private static XElement CalledSomethingElse(XElement list)
    {
        var other = new XElement(list);
        foreach (var attribute in other.DescendantsAndSelf().Attributes())
        {
            attribute.Value = attribute.Value switch
            {
                "Customers" => "Kunder",
                "Orders" => "Ordrer",
                "{listid:Customers}" => "{listid:Kunder}",
                "Customer" => "Kunde",
                "Due_x0020_Date" => "field_7",
                var same => same,
            };
        }

        foreach (var planned in other.Descendants().Where(element => !element.HasElements && element.Value == "Planned"))
        {
            planned.Value = "Planlagt";
        }

        return other;
    }

    /// <summary>The sample of the guide to files that reads only what has changed, on Lists of its own, on the hub: it counts every change to them.</summary>
    [TenantFact]
    public async Task Only_what_has_changed_since_last_time_is_read_whatever_happened_to_it_and_what_is_gone_is_told()
    {
        await using var tenant = new Tenant(output: null);
        using var site = await tenant.PnPContextAsync(sites.Hub);
        var customers = await site.Web.Lists.AddAsync("ChangingCustomers", ListTemplateType.GenericList);
        var customer = await customers.Items.AddAsync(Titled("Fabrikam"));
        var list = await site.Web.Lists.AddAsync("ChangingOrders", ListTemplateType.GenericList);
        await list.Fields.AddLookupAsync("Customer", new FieldLookupOptions { LookupListId = customers.Id, LookupFieldName = "Title" });

        var (files, _) = await ScaffoldAsync(
            $"dotnet listcontext scaffold --site Sales={sites.Hub} --list Lists/ChangingOrders=Order --list Lists/ChangingCustomers=Customer --context SalesContext --namespace Contoso.Sales --output Model");
        var sample = Assert.Single(Guides.Samples(Guides.Files, "csharp"), s => s.Contains("class ChangedOrders", StringComparison.Ordinal));
        var assembly = GuideSamples.Compile(Guides.Scaffolding, files, [sample.Replace("/Lists/Orders", "/Lists/ChangingOrders").Replace("sales.Orders", "sales.ChangingOrders")]).Assembly;
        var contextType = assembly.Type("Contoso.Sales.SalesContext");
        await using var sales = new Tenant(log, services => ScaffoldTests.AddListContext(services, contextType, []));
        await using var scope = sales.Scope();
        dynamic changed = Activator.CreateInstance(
            assembly.Type("Contoso.Sales.ChangedOrders"),
            scope.ServiceProvider.GetRequiredService<IPnPContextFactory>(),
            scope.ServiceProvider.GetRequiredService(typeof(IListContextFactory<>).MakeGenericType(contextType)))!;

        // The token of the first time is made as the guide says.
        var first = $"1;3;{list.Id};{DateTime.UtcNow.AddMinutes(-5).Ticks};-1";
        var kept = await AddAsync("Kept");
        var (edited, recycled, deleted, restored) = (await AddAsync("Edited"), await AddAsync("Recycled"), await AddAsync("Deleted"), await AddAsync("Restored"));
        var (keptId, editedId, recycledId, deletedId, restoredId) = (kept.Id, edited.Id, recycled.Id, deleted.Id, restored.Id); // PnP.Core gives none for an item once it has removed it.
        var token = await ChangedAsync(first, [keptId, editedId, recycledId, deletedId, restoredId], []);

        var added = await AddAsync("Added");
        var addedId = added.Id;
        await EditAsync(edited, "Edited once");
        await recycled.RecycleAsync();
        var inBin = await restored.RecycleAsync();
        await EditAsync(edited, "Edited twice");
        await deleted.DeleteAsync();
        await (await site.Web.RecycleBin.GetByIdAsync(inBin)).RestoreAsync();
        var briefly = await AddAsync("Added and removed again");
        var brieflyId = briefly.Id;
        await briefly.DeleteAsync();
        token = await ChangedAsync(token, [editedId, restoredId, addedId], [recycledId, deletedId, brieflyId]);

        Assert.Equal(token, await ChangedAsync(token, [], []));

        await EditAsync(customer, "Fabrikam, renamed");
        Assert.Equal(token, await ChangedAsync(token, [], []));

        // More than one answer holds, with something to find on either side of where the first one ends.
        await EditAsync(kept, "Kept, edited");
        foreach (var number in Enumerable.Range(1, 1001))
        {
            await list.Items.AddBatchAsync(Titled($"One of many, {number}"));
        }

        await site.ExecuteAsync();
        await added.DeleteAsync();
        var many = Enumerable.Range(brieflyId + 1, 1001);
        token = await ChangedAsync(token, [keptId, .. many], [addedId]);
        Assert.Equal(token, await ChangedAsync(token, [], []));

        async Task<string> ChangedAsync(string since, IEnumerable<int> newOrChanged, IEnumerable<int> gone)
        {
            var changes = JsonSerializer.SerializeToElement((object)await changed.SinceAsync(sites.Hub, since));
            Assert.Equal(newOrChanged.Order(), changes.GetProperty("NewOrChanged").EnumerateArray().Select(order => order.GetProperty("Id").GetInt32()).Order());
            Assert.Equal(gone.Order(), changes.GetProperty("Gone").EnumerateArray().Select(id => id.GetInt32()).Order());
            return changes.GetProperty("Token").GetString()!;
        }

        Task<IListItem> AddAsync(string title) => list.Items.AddAsync(Titled(title));

        static Task EditAsync(IListItem item, string title)
        {
            item["Title"] = title;
            return item.UpdateAsync();
        }

        static Dictionary<string, object> Titled(string title) => new() { ["Title"] = title };
    }

    private static (string Words, string AndThen, string Printed)? ResultOf(string sample) =>
        Results.Where(r => sample.Contains(r.Words, StringComparison.Ordinal)).Select(r => ((string, string, string)?)r).SingleOrDefault();

    /// <summary>A text of the guides, with the Sites of this run for those of the example.</summary>
    private string HereInsteadOfContoso(string text) =>
        text.Replace("https://contoso.sharepoint.com/sites/hub", $"{sites.Hub}")
            .Replace("https://contoso.sharepoint.com/sites/sales-denmark", $"{sites.Customer1}")
            .Replace("https://contoso.sharepoint.com/sites/sales-sweden", $"{sites.Customer2}");

    /// <summary>The files that a command writes, signed in with the certificate of <see cref="TenantSettings"/>, and what it warns of.</summary>
    private async Task<(IReadOnlyList<Scaffolding.ScaffoldedFile> Files, string Warnings)> ScaffoldAsync(string command)
    {
        await using var tenant = new Tenant(output: null);
        var signIn = tenant.Configuration.GetSection("SignIn");
        var (printed, error) = (new StringWriter(), new StringWriter());
        var exitCode = await ScaffoldCommand.RunAsync(
            [
                .. Guides.ArgumentsOf(command, _folder),
                "--tenant-id", signIn["TenantId"]!,
                "--client-id", signIn["ClientId"]!,
                "--certificate-thumbprint", signIn["CertificateThumbprint"]!,
            ],
            printed,
            error,
            _ => null,
            SharePointSignIn.With);
        log.WriteLine($"{printed}{error}");
        Assert.Equal(0, exitCode);
        return (Directory.GetFiles(_folder).Select(f => new Scaffolding.ScaffoldedFile(Path.GetFileName(f), File.ReadAllText(f))).ToList(), error.ToString());
    }

    /// <summary>Makes products with a column of each type that is read as a value of several parts, and the suppliers that two of them look up.</summary>
    private async Task ProvisionProductsAsync(Tenant tenant)
    {
        using var site = await tenant.PnPContextAsync(sites.Customer1);
        var suppliers = await site.Web.Lists.AddAsync("Suppliers", ListTemplateType.GenericList);
        foreach (var title in new[] { "Fabrikam", "Northwind" })
        {
            await suppliers.Items.AddAsync(new Dictionary<string, object> { ["Title"] = title });
        }

        var products = await site.Web.Lists.AddAsync("Products", ListTemplateType.GenericList);
        await products.Fields.AddUrlAsync("Link", new FieldUrlOptions { DisplayFormat = UrlFieldFormatType.Hyperlink });
        var (termStore, termSet, terms) = (sites.Terms!.TermStoreId, sites.Terms.TermSetId, sites.Terms.Terms);
        await products.Fields.AddTaxonomyAsync("Category", new FieldTaxonomyOptions { TermStoreId = termStore, TermSetId = termSet });
        await products.Fields.AddTaxonomyMultiAsync("Topics", new FieldTaxonomyOptions { TermStoreId = termStore, TermSetId = termSet });
        await products.Fields.AddLookupAsync("Supplier", new FieldLookupOptions { LookupListId = suppliers.Id, LookupFieldName = "Title" });
        await products.Fields.AddLookupMultiAsync("Suppliers", new FieldLookupOptions { LookupListId = suppliers.Id, LookupFieldName = "Title" });
        await products.Items.AddAsync(new Dictionary<string, object>
        {
            ["Title"] = "Chairs",
            ["Link"] = new FieldUrlValue("https://contoso.com/chairs", "Our chairs"),
            ["Category"] = new FieldTaxonomyValue(terms["Cloud"], "Cloud"),
            ["Topics"] = new FieldValueCollection(new[] { "AI", "Cloud" }.Select(label => new FieldTaxonomyValue(terms[label], label))),
            ["Supplier"] = new FieldLookupValue(1),
            ["Suppliers"] = new FieldValueCollection(new[] { 1, 2 }.Select(id => new FieldLookupValue(id))),
        });
        await products.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "Samples" });
    }

    /// <summary>Makes the Lists of one of the Playground's templates, with their columns and their items.</summary>
    private static Task ProvisionAsync(Tenant tenant, string template, Uri site) => ProvisionAsync(tenant, Guides.ListsOf(template), site);

    /// <summary>Makes Lists as a template defines them, those that others look up first.</summary>
    private static async Task ProvisionAsync(Tenant tenant, IEnumerable<XElement> lists, Uri site)
    {
        using var context = await tenant.PnPContextAsync(site);
        var made = new Dictionary<string, Guid>();
        foreach (var definition in lists)
        {
            var title = definition.Attribute("Title")!.Value;
            var list = definition.Attribute("TemplateType")!.Value == "101" ? await LibraryAsync(context) : await context.Web.Lists.AddAsync(title, ListTemplateType.GenericList);
            made.Add(title, list.Id);
            var columns = definition.Descendants("Field").ToDictionary(field => field.Attribute("Name")!.Value);
            foreach (var column in columns.Values)
            {
                var xml = new XElement(column);
                if (xml.Attribute("List") is { } looksUp)
                {
                    looksUp.Value = made[looksUp.Value["{listid:".Length..^1]].ToString("B");
                }

                await list.Fields.AddFieldAsXmlAsync(xml.ToString(), options: AddFieldOptionsFlags.AddFieldInternalNameHint);
            }

            foreach (var row in definition.Descendants().Where(element => element.Name.LocalName == "DataRow"))
            {
                await list.Items.AddAsync(row.Elements().ToDictionary(
                    value => value.Attribute("FieldName")!.Value,
                    value => ValueOf(value.Value, columns.GetValueOrDefault(value.Attribute("FieldName")!.Value)?.Attribute("Type")!.Value)));
            }
        }
    }

    /// <summary>The library that a Site in English comes with. In another language it has another address, so there one is made at this one.</summary>
    private static async Task<IList> LibraryAsync(PnPContext site)
    {
        var url = $"{site.Uri.AbsolutePath}/Shared Documents";
        await site.Web.LoadAsync(w => w.Lists.QueryProperties(l => l.Id, l => l.RootFolder.QueryProperties(f => f.ServerRelativeUrl)));
        return site.Web.Lists.AsRequested().FirstOrDefault(l => l.RootFolder.ServerRelativeUrl == url) is not null
            ? await site.Web.Lists.GetByServerRelativeUrlAsync(url, l => l.Id)
            : await site.Web.Lists.AddAsync("Shared Documents", ListTemplateType.DocumentLibrary);
    }

    private static object ValueOf(string text, string? type) =>
        type switch
        {
            "DateTime" => DateTime.Parse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal),
            "Currency" => double.Parse(text, CultureInfo.InvariantCulture),
            "Lookup" => new FieldLookupValue(int.Parse(text, CultureInfo.InvariantCulture)),
            "LookupMulti" => new FieldValueCollection(text.Split(',').Select(id => new FieldLookupValue(int.Parse(id, CultureInfo.InvariantCulture)))),
            _ => text,
        };

    /// <summary>Keeps what is logged, besides writing it to the output of the test.</summary>
    private sealed class RecordingOutput(ITestOutputHelper output) : ITestOutputHelper
    {
        public System.Collections.Concurrent.ConcurrentQueue<string> Lines { get; } = [];

        public void WriteLine(string message)
        {
            Lines.Enqueue(message);
            output.WriteLine(message);
        }

        public void WriteLine(string format, params object[] args) => WriteLine(string.Format(CultureInfo.InvariantCulture, format, args));
    }
}
