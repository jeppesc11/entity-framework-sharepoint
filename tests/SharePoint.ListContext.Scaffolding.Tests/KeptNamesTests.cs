using System.Text.RegularExpressions;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// Running <c>dotnet listcontext scaffold --force</c> after Lists, columns or the command changed: every name that a developer's code uses goes on standing for
/// the List or the column that it stood for.
/// </summary>
public sealed class KeptNamesTests : IDisposable
{
    private const string Sales = "https://contoso.sharepoint.com/sites/sales-denmark";
    private const string Archive = "https://contoso.sharepoint.com/sites/archive";
    private const string SalesSite = $"Sales={Sales}";
    private const string ArchiveSite = $"Archive={Archive}";

    private readonly string _folder = Directory.CreateTempSubdirectory("listcontext-").FullName;
    private readonly ChangingSites _sites = new();

    /// <summary>What the last run warned of.</summary>
    private IReadOnlyList<string> _warnings = [];

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    /// <summary>In an empty folder, the one with the space has the name in both cases, since it comes first in the alphabet.</summary>
    [Theory]
    [InlineData("Lists/SupportCases", "Lists/Support Cases")]
    [InlineData("Lists/Support Cases", "Lists/SupportCases")]
    public async Task Code_that_uses_a_List_goes_on_reading_and_saving_it_when_somebody_makes_one_that_gives_the_same_name(string wasThere, string added)
    {
        _sites.Add(Sales, wasThere);
        await ScaffoldAsync("--site", SalesSite);
        _sites.Add(Sales, added);
        await ScaffoldAsync("--site", SalesSite);

        var gateway = new FakeSharePointGateway();
        var (cases, others) = (gateway.AddList(Sales, _sites.Schema(Sales, wasThere)), gateway.AddList(Sales, _sites.Schema(Sales, added)));
        cases.Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Broken chair" }));
        others.Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Of the other List" }));
        var assembly = GeneratedAssembly.Compile(Files(), """
            using System.Threading.Tasks;
            using Contoso.Sales;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(SalesContext context)
                {
                    SupportCases found = await context.SupportCases.SingleAsync();
                    context.SupportCases.Add(new SupportCases { Title = "Broken desk" });
                    await context.SaveChangesAsync();
                    return found.Title!;
                }
            }
            """);
        await using var context = assembly.CreateContext("Contoso.Sales.SalesContext", new ListContextOptions().UseGateway(gateway));

        Assert.Equal("Broken chair", await assembly.RunAsync(context));
        Assert.Equal(["Broken chair", "Broken desk"], cases.Rows.Select(row => row.Values["Title"]));
        Assert.Single(others.Rows);
    }

    /// <summary>The library decodes an address, since the browser gives it encoded. One that has a <c>%20</c> of its own is another List than the one with a space.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_List_whose_own_address_looks_encoded_is_the_one_that_is_read_and_keeps_its_names(bool isWrittenBy011)
    {
        _sites.Add(Sales, "Lists/A%20B");
        await ScaffoldAsync("--site", SalesSite, "--context", "SalesContext");
        var names = NamesIn("SalesContext");
        if (isWrittenBy011) // It wrote the address as it is.
        {
            var file = Path.Combine(_folder, "SalesContext.cs");
            await File.WriteAllTextAsync(file, (await File.ReadAllTextAsync(file)).Replace("%2520", "%20", StringComparison.Ordinal));
        }

        foreach (var url in new[] { "Lists/A B", "Lists/A 20B" })
        {
            _sites.Add(Sales, url);
        }

        await ScaffoldAsync("--site", SalesSite, "--context", "SalesContext");

        Assert.Superset(names.ToHashSet(), NamesIn("SalesContext").ToHashSet());
        var gateway = new FakeSharePointGateway();
        foreach (var url in new[] { "Lists/A%20B", "Lists/A B", "Lists/A 20B" })
        {
            gateway.AddList(Sales, _sites.Schema(Sales, url)).Rows.Add(new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = url }));
        }

        var assembly = GeneratedAssembly.Compile(Files(), """
            using System.Threading.Tasks;
            using Contoso.Sales;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(SalesContext context) => (await context.A20B.SingleAsync()).Title!;
            }
            """);
        await using var context = assembly.CreateContext("Contoso.Sales.SalesContext", new ListContextOptions().UseGateway(gateway));

        Assert.Equal("Lists/A%20B", await assembly.RunAsync(context));
    }

    /// <summary>Without <c>--context</c>, a second Site gives the List Context another name too, and its file is a new one.</summary>
    [Theory]
    [InlineData("SalesContext", "--site", SalesSite, "--site", ArchiveSite, "--context", "SalesContext")]
    [InlineData("SalesContext", "--site", ArchiveSite, "--site", SalesSite, "--context", "SalesContext")]
    [InlineData("ModelContext", "--site", SalesSite, "--site", ArchiveSite)]
    [InlineData("ModelContext", "--site", ArchiveSite, "--site", SalesSite)]
    public async Task A_Site_that_is_added_takes_no_name_from_one_that_was_there(string context, params string[] options)
    {
        _sites.Add(Sales, "Lists/Orders");
        _sites.Add(Archive, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite);

        await ScaffoldAsync(options);

        Assert.Equal(
            new Dictionary<string, string>
            {
                ["Orders"] = "Sales:Lists/Orders",
                ["Orders.Title"] = "Title",
                ["context.Orders"] = "Sales:Lists/Orders",
                ["Orders2"] = "Archive:Lists/Orders",
                ["Orders2.Title"] = "Title",
                ["context.Orders2"] = "Archive:Lists/Orders",
            },
            NamesIn(context));
    }

    [Fact]
    public async Task A_class_gets_the_name_that_the_command_gives_it_and_keeps_that_when_the_command_leaves_it_out_and_the_ListSets_stay()
    {
        string[] both = ["--site", ArchiveSite, "--site", SalesSite, "--context", "SalesContext"];
        _sites.Add(Sales, "Lists/Orders");
        _sites.Add(Archive, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite);

        await ScaffoldAsync([.. both, "--list", "Sales:Lists/Orders=Order", "--list", "Archive:Lists/Orders=ArchivedOrder"]);

        var expected = new Dictionary<string, string>
        {
            ["Order"] = "Sales:Lists/Orders",
            ["Order.Title"] = "Title",
            ["context.Orders"] = "Sales:Lists/Orders",
            ["ArchivedOrder"] = "Archive:Lists/Orders",
            ["ArchivedOrder.Title"] = "Title",
            ["context.Orders2"] = "Archive:Lists/Orders",
        };
        Assert.Equal(expected, NamesIn("SalesContext"));

        await ScaffoldAsync(both);

        Assert.Equal(expected, NamesIn("SalesContext"));
    }

    [Fact]
    public async Task A_column_that_is_added_takes_no_property_from_one_that_was_there()
    {
        var orders = _sites.Add(Sales, "Lists/Orders", new ColumnSchema("Due_x0020_Date", "Due Date", "DateTime"));
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        orders.Add(new ColumnSchema("DueDate", "Due", "DateTime"));
        orders.Add(new ColumnSchema("Due_x002d_Date", "Due-Date", "DateTime"));
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        Assert.Equal(
            [("Title", "Title"), ("DueDate", "Due_x0020_Date"), ("DueDate2", "DueDate"), ("DueDate3", "Due_x002d_Date")],
            PropertiesOf("Order", NamesIn("SalesContext")));

        // As the guide says to have names given anew.
        Files().ForEach(file => File.Delete(Path.Combine(_folder, file.Name)));
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        Assert.Equal(
            [("Title", "Title"), ("DueDate2", "Due_x0020_Date"), ("DueDate", "DueDate"), ("DueDate3", "Due_x002d_Date")],
            PropertiesOf("Order", NamesIn("SalesContext")));
    }

    [Fact]
    public async Task A_name_keeps_its_number_when_what_had_the_name_without_it_is_gone()
    {
        _sites.Add(Sales, "Lists/Support Cases");
        var cases = _sites.Add(Sales, "Lists/SupportCases", new("Due_x0020_Date", "Due Date", "DateTime"), new("DueDate", "Due", "DateTime"));
        await ScaffoldAsync("--site", SalesSite);
        Assert.Equal([("Title", "Title"), ("DueDate2", "Due_x0020_Date"), ("DueDate", "DueDate")], PropertiesOf("SupportCases2", NamesIn("SalesContext")));

        _sites.Remove(Sales, "Lists/Support Cases");
        cases.RemoveAll(column => column.InternalName == "DueDate");
        await ScaffoldAsync("--site", SalesSite);

        var names = NamesIn("SalesContext");
        Assert.Equal(("Sales:Lists/SupportCases", "Sales:Lists/SupportCases"), (names["SupportCases2"], names["context.SupportCases2"]));
        Assert.Equal([("Title", "Title"), ("DueDate2", "Due_x0020_Date")], PropertiesOf("SupportCases2", names));
        Assert.Contains("SupportCases.cs was generated before, but not this time", Assert.Single(_warnings));
    }

    [Fact]
    public async Task A_lookup_keeps_both_its_properties_when_a_column_is_added_that_is_called_like_one_of_them()
    {
        _sites.Add(Sales, "Lists/Customers");
        var customers = _sites.Schema(Sales, "Lists/Customers").Id;
        var orders = _sites.Add(
            Sales,
            "Lists/Orders",
            new ColumnSchema("Customer", "Customer", "Lookup") { LookupList = customers },
            new ColumnSchema("Payers_x0020_", "Payers", "LookupMulti") { LookupList = customers });
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order", "--list", "Lists/Customers=Customer");

        orders.AddRange([new("CustomerId", "Customer id", "Number"), new("Payers", "Payers", "Text"), new("PayersIds", "Ids of payers", "Text")]);
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order", "--list", "Lists/Customers=Customer");

        Assert.Equal(
            [
                ("Title", "Title"), ("CustomerId2", "CustomerId"), ("Payers2", "Payers"), ("PayersIds2", "PayersIds"),
                ("Customer", "the item of Customer"), ("CustomerId", "the id of Customer"), ("Payers", "the items of Payers_x0020_"), ("PayersIds", "the ids of Payers_x0020_"),
            ],
            PropertiesOf("Order", NamesIn("SalesContext")));
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Sales, _sites.Schema(Sales, "Lists/Orders")).Rows.Add(new SharePointRow(1, new Dictionary<string, object?>
        {
            ["Customer"] = new FieldLookupValue(7),
            ["CustomerId"] = 100d,
        }));
        gateway.AddList(Sales, _sites.Schema(Sales, "Lists/Customers"));
        var assembly = GeneratedAssembly.Compile(Files(), """
            using System.Threading.Tasks;
            using Contoso.Sales;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(SalesContext context)
                {
                    Order order = await context.Orders.SingleAsync();
                    return (order.CustomerId, order.CustomerId2);
                }
            }
            """);
        await using var context = assembly.CreateContext("Contoso.Sales.SalesContext", new ListContextOptions().UseGateway(gateway));
        Assert.Equal(((int?)7, (double?)100), await assembly.RunAsync(context));
    }

    [Fact]
    public async Task A_property_that_is_called_after_a_display_name_stays_when_that_changes()
    {
        var orders = _sites.Add(Sales, "Lists/Orders", new ColumnSchema("field_7", "Order no.", "Text"));
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        orders[1] = orders[1] with { DisplayName = "Number" };
        orders.AddRange([new("field_8", "Order no.", "Text"), new("Number", "Number", "Text")]);
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        Assert.Equal([("Title", "Title"), ("OrderNo", "field_7"), ("OrderNo2", "field_8"), ("Number", "Number")], PropertiesOf("Order", NamesIn("SalesContext")));
        Assert.Equal(
            "warning: Order.OrderNo2 is column 'field_8' ('Order no.') of List Lists/Orders in Site Role Sales. It is not called OrderNo, since OrderNo is column 'field_7' ('Number').",
            Assert.Single(_warnings));
    }

    /// <summary>
    /// That version left calculated columns out, so <c>DueDate</c> is new to its files, though it may have been in the List all along. Git gives files another line
    /// ending on Windows.
    /// </summary>
    [Theory]
    [InlineData("\n")]
    [InlineData("\r\n")]
    public async Task Names_stay_in_files_that_0_1_1_wrote(string lineEnding)
    {
        await File.WriteAllTextAsync(Path.Combine(_folder, "SalesContext.cs"), WrittenBy011.Context.ReplaceLineEndings(lineEnding));
        await File.WriteAllTextAsync(Path.Combine(_folder, "SupportCases.cs"), WrittenBy011.Entity.ReplaceLineEndings(lineEnding));
        _sites.Add(Archive, "Lists/SupportCases");
        _sites.Add(Sales, "Lists/Support Cases");
        var cases = _sites.Add(
            Sales,
            "Lists/SupportCases",
            new("Due_x0020_Date", "Due Date", "DateTime"), new("DueDate", "Due", "Calculated") { ResultType = "Text" }, new("field_7", "Number", "Text"), new("PreviousId", "Previous id", "Number"));
        cases.Add(new ColumnSchema("Previous", "Previous", "Lookup") { LookupList = _sites.Schema(Sales, "Lists/SupportCases").Id });

        await ScaffoldAsync("--site", ArchiveSite, "--site", SalesSite);

        var names = NamesIn("ModelContext");
        Assert.Equal(("Sales:Lists/SupportCases", "Sales:Lists/SupportCases"), (names["SupportCases"], names["context.SupportCases"]));
        Assert.Equal(
            [
                ("Title", "Title"), ("DueDate", "Due_x0020_Date"), ("DueDate2", "DueDate"), ("CaseNo", "field_7"), ("PreviousId2", "PreviousId"),
                ("Previous", "the item of Previous"), ("PreviousId", "the id of Previous"),
            ],
            PropertiesOf("SupportCases", names));
    }

    /// <summary>The library's types stand where PnP.Core's were, and the new columns get names that are free.</summary>
    [Theory]
    [InlineData("\n")]
    [InlineData("\r\n")]
    public async Task Names_stay_in_files_of_0_1_1_that_have_PnP_Core_s_types_for_hyperlinks_terms_and_lookups(string lineEnding)
    {
        await File.WriteAllTextAsync(Path.Combine(_folder, "SalesContext.cs"), FieldValuesWrittenBy011.Context.ReplaceLineEndings(lineEnding));
        await File.WriteAllTextAsync(Path.Combine(_folder, "Product.cs"), FieldValuesWrittenBy011.Entity.ReplaceLineEndings(lineEnding));
        const string hub = "https://contoso.sharepoint.com/sites/hub";
        _sites.Add(
            hub,
            "Lists/Products",
            new("Link_x0020_", "Link", "URL"), new("Link", "Link", "URL"), new("Category", "Category", "TaxonomyFieldType"), new("Category_x0020_", "Category", "TaxonomyFieldType"),
            new("Topics", "Topics", "TaxonomyFieldTypeMulti"), new("Supplier", "Supplier", "Lookup") { LookupList = Guid.NewGuid() },
            new("Suppliers", "Suppliers", "LookupMulti") { LookupList = Guid.NewGuid() }, new("Seller", "Seller", "User"));

        await ScaffoldAsync("--site", $"Hub={hub}", "--context", "SalesContext");

        Assert.Equal(["Product.cs", "SalesContext.cs"], Files().Select(file => file.Name));
        Assert.Equal(
            [
                ("Title", "Title"), ("Link", "Link_x0020_"), ("Link2", "Link"), ("Category", "Category"), ("Category2", "Category_x0020_"), ("Topics", "Topics"),
                ("Supplier", "Supplier"), ("Suppliers", "Suppliers"), ("Seller", "Seller"),
            ],
            PropertiesOf("Product", NamesIn("SalesContext")));
        var product = GeneratedAssembly.Compile(Files()).Type("Contoso.Sales.Product");
        Assert.Equal(
            [
                ("Link", typeof(HyperlinkValue)), ("Link2", typeof(HyperlinkValue)), ("Category", typeof(TermValue)), ("Category2", typeof(TermValue)),
                ("Topics", typeof(IReadOnlyList<TermValue>)), ("Supplier", typeof(LookupItemValue)), ("Suppliers", typeof(IReadOnlyList<LookupItemValue>)),
            ],
            product.GetProperties().Where(property => property.Name is not ("Id" or "Title" or "Seller")).Select(property => (property.Name, property.PropertyType)));
    }

    /// <summary>
    /// The library has had a type of this name since the version after 0.1.1, and the files use it. A class of the same name would hide it, so it is one of the few that cannot stay,
    /// and the developer is told, since code that uses the class no longer compiles.
    /// </summary>
    [Fact]
    public async Task A_class_of_0_1_1_that_is_called_as_a_type_the_library_has_now_gets_a_number_and_a_warning()
    {
        await File.WriteAllTextAsync(Path.Combine(_folder, "SalesContext.cs"), Renamed(WrittenBy011.Context));
        await File.WriteAllTextAsync(Path.Combine(_folder, "TermValue.cs"), Renamed(WrittenBy011.Entity));
        _sites.Add(Sales, "Lists/Term value", new("Due_x0020_Date", "Due Date", "DateTime"), new("field_7", "Case no", "Text"), new("Category", "Category", "TaxonomyFieldType"));

        await ScaffoldAsync("--site", SalesSite);

        Assert.Collection(
            _warnings,
            warning => Assert.Equal(
                "warning: TermValue2 is the Entity of List Lists/Term value in Site Role Sales. It is not called TermValue, since TermValue is a type the generated code uses.",
                warning),
            warning => Assert.Contains("TermValue.cs was generated before, but not this time", warning));
        File.Delete(Path.Combine(_folder, "TermValue.cs")); // As the warning says, since it hides the library's type.
        Assert.Equal(["SalesContext.cs", "TermValue2.cs"], Files().Select(file => file.Name));
        var names = NamesIn("SalesContext");
        Assert.Equal(("Sales:Lists/Term value", "Sales:Lists/Term value"), (names["TermValue2"], names["context.TermValue"]));
        Assert.Equal(typeof(TermValue), GeneratedAssembly.Compile(Files()).Type("Contoso.Sales.TermValue2").GetProperty("Category")!.PropertyType);

        static string Renamed(string file) =>
            file.Replace("Lists/SupportCases", "Lists/Term value", StringComparison.Ordinal).Replace("SupportCases", "TermValue", StringComparison.Ordinal);
    }

    /// <summary>The tool made names with these capitals until the compiler on .NET Framework was found to refuse them. Code on .NET uses them.</summary>
    [Fact]
    public async Task A_Georgian_name_keeps_the_capital_that_an_earlier_version_gave_it()
    {
        _sites.Add(Sales, "Lists/სია", new ColumnSchema("_x10d5__x10d0__x10d3__x10d0_", "Due", "DateTime"));
        await ScaffoldAsync("--site", SalesSite);
        foreach (var file in Files())
        {
            File.Delete(Path.Combine(_folder, file.Name));
            await File.WriteAllTextAsync(Path.Combine(_folder, WithCapitals(file.Name)), WithCapitals(file.Content));
        }

        await ScaffoldAsync("--site", SalesSite);

        Assert.Equal(["SalesContext.cs", "\u1CA1ია.cs"], Files().Select(f => f.Name));
        var names = NamesIn("SalesContext");
        Assert.Equal("Sales:Lists/სია", names["context.\u1CA1ია"]);
        Assert.Equal([("Title", "Title"), ("\u1C95ადა", "_x10d5__x10d0__x10d3__x10d0_")], PropertiesOf("\u1CA1ია", names));

        static string WithCapitals(string text) => Regex.Replace(text, "(?<!Lists/)სია", "\u1CA1ია").Replace("ვადა", "\u1C95ადა", StringComparison.Ordinal);
    }

    /// <summary>Names with quotes, backslashes and characters that cannot stand in a file are written to it in a way of their own, and have to be read back.</summary>
    [Fact]
    public async Task The_same_command_twice_gives_the_same_files_and_the_same_warnings()
    {
        string[] options = ["--site", SalesSite, "--site", $"\"Arkiv\" \\ {{0}}={Archive}"];
        foreach (var site in new[] { Sales, Archive })
        {
            _sites.Add(site, "Lists/Customers");
            var customers = _sites.Schema(site, "Lists/Customers").Id;
            foreach (var url in new[] { "Lists/Orders", "Lists/orders ", "Lists/\"); model.Entity<Order>()\r\n\u2028 \\", "Lists/ToString", "Lists/Id", "Lists/SalesContext" })
            {
                _sites.Add(
                    site,
                    url,
                    new("Due_x0020_Date", "Due Date", "DateTime"), new("Due_x002d_Date", "Due-Date", "DateTime"), new("Phase_x0020_1", "Phase 1", "Text"), new("Phase1", "Phase1", "Text"),
                    new("field_7", "Order \"no.\" \\", "Text"), new("field_8", "Order no", "Text"), new("ToString", "Text", "Text"), new("Orders", "Orders", "Text"), new("ID0", "Id", "Text"),
                    new("Customer", "Customer", "Lookup") { LookupList = customers }, new("CustomerId", "Customer id", "Number"),
                    new("Customers", "Customers", "LookupMulti") { LookupList = customers }, new("customers", "customers", "LookupMulti") { LookupList = customers });
            }
        }

        await ScaffoldAsync(options);
        var (files, warnings) = (Files(), _warnings);
        Assert.NotEmpty(warnings);
        await ScaffoldAsync(options);

        Assert.Equal(files, Files());
        Assert.Equal(warnings, _warnings);
    }

    [Fact]
    public async Task A_List_can_get_the_names_of_one_that_is_gone_and_warnings_say_what_they_stood_for()
    {
        _sites.Add(Sales, "Lists/SupportCases");
        _sites.Add(Sales, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite);

        _sites.Remove(Sales, "Lists/SupportCases");
        _sites.Add(Sales, "Lists/Support Cases");
        await ScaffoldAsync("--site", SalesSite);

        const string stoodFor = "Before, it stood for List Lists/SupportCases in Site Role Sales: check the code that uses it, which may still compile.";
        Assert.Equal(
            [
                $"warning: SupportCases is the Entity of List Lists/Support Cases in Site Role Sales. {stoodFor}",
                $"warning: SalesContext.SupportCases is the ListSet of List Lists/Support Cases in Site Role Sales. {stoodFor}",
            ],
            _warnings);
    }

    [Fact]
    public async Task A_class_that_the_command_gives_to_another_List_goes_there_with_a_warning_and_the_List_that_had_it_gets_a_new_one()
    {
        _sites.Add(Sales, "Lists/Orders");
        _sites.Add(Sales, "Lists/Old orders");
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order", "--list", "Lists/Old orders");

        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders", "--list", "Lists/Old orders=ORDER");

        var names = NamesIn("SalesContext");
        Assert.Equal(("Sales:Lists/Orders", "Sales:Lists/Orders"), (names["Orders"], names["context.Orders"]));
        Assert.Equal(("Sales:Lists/Old orders", "Sales:Lists/Old orders"), (names["ORDER"], names["context.OldOrders"]));
        Assert.Equal(
            "warning: ORDER is the Entity of List Lists/Old orders in Site Role Sales. " +
            "Before, it stood for List Lists/Orders in Site Role Sales: check the code that uses it, which may still compile.",
            _warnings[0]);

        // It is the same name in another casing.
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders", "--list", "Lists/Old orders=Order");

        Assert.DoesNotContain(_warnings, warning => warning.Contains("Before, "));
    }

    [Fact]
    public async Task A_column_can_get_the_name_of_one_that_is_gone_and_a_warning_says_what_it_stood_for()
    {
        _sites.Add(Sales, "Lists/Customers");
        var customers = _sites.Schema(Sales, "Lists/Customers").Id;
        var orders = _sites.Add(
            Sales,
            "Lists/Orders",
            new("Due_x0020_Date", "Due Date", "DateTime"), new("Stage", "Stage", "Text"),
            new("Customer", "Customer", "Lookup") { LookupList = customers }, new("Payers", "Payers", "LookupMulti") { LookupList = customers });
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order", "--list", "Lists/Customers=Customer");

        // One that was mapped, one that was called like its property, and two lookups.
        orders.RemoveRange(1, 4);
        orders.AddRange([new("DueDate", "Due", "DateTime"), new("Stage_x0020_", "Stage", "Text"), new("Customer_x0020_", "Customer", "Text"), new("CustomerId", "Customer id", "Integer")]);
        orders.AddRange([new("Payers_x0020_", "Payers", "Text"), new("PayersIds", "Ids of payers", "Text"), new("Country", "Country", "Text")]);
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order", "--list", "Lists/Customers=Customer");

        const string list = "of List Lists/Orders in Site Role Sales";
        const string check = "check the code that uses it, which may still compile.";
        Assert.Equal(
            [
                $"warning: Order.DueDate is column 'DueDate' ('Due') {list}. Before, it stood for column 'Due_x0020_Date': {check}",
                $"warning: Order.Stage is column 'Stage_x0020_' ('Stage') {list}. Before, it stood for column 'Stage': {check}",
                $"warning: Order.Customer is column 'Customer_x0020_' ('Customer') {list}. Before, it stood for column 'Customer': {check}",
                $"warning: Order.CustomerId is column 'CustomerId' ('Customer id') {list}. Before, it stood for column 'Customer': {check}",
                $"warning: Order.Payers is column 'Payers_x0020_' ('Payers') {list}. Before, it stood for column 'Payers': {check}",
                $"warning: Order.PayersIds is column 'PayersIds' ('Ids of payers') {list}. Before, it stood for column 'Payers': {check}",
            ],
            _warnings);

        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order", "--list", "Lists/Customers=Customer");

        Assert.Empty(_warnings);
    }

    [Fact]
    public async Task A_name_with_a_number_that_stood_for_something_else_gives_one_warning_with_both()
    {
        var orders = _sites.Add(Sales, "Lists/Orders", new ColumnSchema("Due_x0020_Date", "Due Date", "DateTime"));
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");
        orders.Add(new ColumnSchema("DueDate", "Due", "DateTime"));
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        orders[2] = new ColumnSchema("Due_x002d_Date", "Due-Date", "DateTime");
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        Assert.Equal(
            "warning: Order.DueDate2 is column 'Due_x002d_Date' ('Due-Date') of List Lists/Orders in Site Role Sales. " +
            "It is not called DueDate, since DueDate is column 'Due_x0020_Date' ('Due Date'). " +
            "Before, it stood for column 'DueDate': check the code that uses it, which may still compile.",
            Assert.Single(_warnings));
    }

    [Fact]
    public async Task A_lookup_keeps_its_names_when_it_allows_several_values_and_when_its_List_is_scaffolded_or_no_longer_is()
    {
        _sites.Add(Sales, "Lists/Customers");
        var lookup = new ColumnSchema("Customer_x0020_", "Customer", "Lookup") { LookupList = _sites.Schema(Sales, "Lists/Customers").Id };
        var orders = _sites.Add(Sales, "Lists/Orders", new("Customer", "Customer name", "Text"), new("CustomerId", "Customer id", "Number"), lookup);
        string[] withoutCustomers = ["--site", SalesSite, "--list", "Lists/Orders=Order"], withCustomers = [.. withoutCustomers, "--list", "Lists/Customers=Customer"];
        await ScaffoldAsync(withoutCustomers);
        orders.RemoveRange(1, 2);

        await ScaffoldAsync(withCustomers);
        Assert.Equal([("Title", "Title"), ("Customer2", "the item of Customer_x0020_"), ("CustomerId", "the id of Customer_x0020_")], PropertiesOf("Order", NamesIn("SalesContext")));

        orders[1] = lookup with { Type = "LookupMulti" };
        await ScaffoldAsync(withCustomers);
        Assert.Equal([("Title", "Title"), ("Customer2", "the items of Customer_x0020_"), ("CustomerId", "the ids of Customer_x0020_")], PropertiesOf("Order", NamesIn("SalesContext")));

        await ScaffoldAsync(withoutCustomers);
        Assert.Equal([("Title", "Title"), ("Customer2", "Customer_x0020_")], PropertiesOf("Order", NamesIn("SalesContext")));
    }

    /// <summary>One that is deleted and made again may get another casing, and so may what a developer types.</summary>
    [Fact]
    public async Task A_List_is_the_same_whatever_the_casing_of_its_URL_and_its_Site_Role()
    {
        _sites.Add(Sales, "Lists/SupportCases");
        await ScaffoldAsync("--site", SalesSite, "--context", "SalesContext");

        _sites.Remove(Sales, "Lists/SupportCases");
        _sites.Add(Sales, "lists/supportcases");
        _sites.Add(Sales, "Lists/Support Cases");
        await ScaffoldAsync("--site", $"sales={Sales}", "--context", "SalesContext");

        Assert.Equal(("sales:lists/supportcases", "sales:lists/supportcases"), (NamesIn("SalesContext")["SupportCases"], NamesIn("SalesContext")["context.SupportCases"]));
        Assert.DoesNotContain(_warnings, warning => warning.Contains("Before, "));
    }

    /// <summary>C# has no class with a property that is called like it.</summary>
    [Fact]
    public async Task A_property_loses_its_name_to_the_class_if_the_command_gives_it_that()
    {
        _sites.Add(Sales, "Lists/Orders", new ColumnSchema("Purchase", "Purchase", "Text"));
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Purchase");

        Assert.Equal([("Title", "Title"), ("Purchase2", "Purchase")], PropertiesOf("Purchase", NamesIn("SalesContext")));
        Assert.Equal(
            "warning: Purchase.Purchase2 is column 'Purchase' ('Purchase') of List Lists/Orders in Site Role Sales. It is not called Purchase, since Purchase is the Entity itself.",
            Assert.Single(_warnings, warning => warning.Contains(" is column ")));
    }

    /// <summary><c>Id</c> cannot be a class, since every Entity has a property of that name, but <c>ID</c> can.</summary>
    [Fact]
    public async Task A_class_keeps_its_name_when_a_List_is_added_that_no_class_can_be_called_after()
    {
        _sites.Add(Sales, "Lists/ID");
        await ScaffoldAsync("--site", SalesSite, "--context", "SalesContext");

        _sites.Add(Archive, "Lists/Id");
        await ScaffoldAsync("--site", SalesSite, "--site", ArchiveSite, "--context", "SalesContext");

        Assert.Equal(("Sales:Lists/ID", "Archive:Lists/Id"), (NamesIn("SalesContext")["ID"], NamesIn("SalesContext")["Id2"]));
    }

    /// <summary>Every new Site has a calendar, <c>Lists/Events</c>, so two List Contexts in one folder soon want a class of that name.</summary>
    [Fact]
    public async Task A_class_of_another_List_Context_in_the_folder_is_not_free_for_a_new_List()
    {
        _sites.Add(Archive, "Lists/Events");
        _sites.Add(Sales, "Lists/Orders");
        await ScaffoldAsync("--site", ArchiveSite);
        await ScaffoldAsync("--site", SalesSite);
        var events = Files().Single(file => file.Name == "Events.cs");

        _sites.Add(Sales, "Lists/Events", new ColumnSchema("Place", "Place", "Text"));
        await ScaffoldAsync("--site", SalesSite);

        Assert.Equal(events, Files().Single(file => file.Name == "Events.cs"));
        Assert.Equal(("Archive:Lists/Events", "Archive:Lists/Events"), (NamesIn("ArchiveContext")["Events"], NamesIn("ArchiveContext")["context.Events"]));
        Assert.Equal(("Sales:Lists/Events", "Sales:Lists/Events"), (NamesIn("SalesContext")["Events2"], NamesIn("SalesContext")["context.Events"]));
        Assert.Equal(
            "warning: Events2 is the Entity of List Lists/Events in Site Role Sales. " +
            "It is not called Events, since Events is the Entity of List Lists/Events in Site Role Archive in ArchiveContext.",
            Assert.Single(_warnings, warning => warning.Contains(" is the ")));

        // Unless the command says so, which has its price.
        await ScaffoldAsync("--site", SalesSite, "--list", "*", "--list", "Lists/Events=Events");

        Assert.Equal("Sales:Lists/Events", NamesIn("SalesContext")["Events"]);
        Assert.Equal(
            "warning: Events is the Entity of List Lists/Events in Site Role Sales. " +
            "Before, it stood for List Lists/Events in Site Role Archive: check the code that uses it, which may still compile.",
            Assert.Single(_warnings, warning => warning.Contains(" is the ")));

        // Both have a class of that name now, and the List Context that is replaced goes on with its own.
        await ScaffoldAsync("--site", ArchiveSite, "--site", SalesSite, "--context", "SalesContext");

        Assert.Equal(("Sales:Lists/Events", "Archive:Lists/Events"), (NamesIn("SalesContext")["Events"], NamesIn("SalesContext")["Events2"]));
    }

    /// <summary>What another List Context calls a ListSet is its own affair.</summary>
    [Fact]
    public async Task A_ListSet_keeps_its_name_when_a_List_is_added_for_which_another_List_Context_has_the_same_name()
    {
        _sites.Add(Archive, "Lists/Orders");
        _sites.Add(Sales, "Lists/Orders");
        await ScaffoldAsync("--site", ArchiveSite, "--list", "Lists/Orders=ArchivedOrder");
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        await ScaffoldAsync(
            "--site", ArchiveSite, "--site", SalesSite, "--context", "SalesContext", "--list", "Archive:Lists/Orders=ArchivedOrder", "--list", "Sales:Lists/Orders=Order");

        Assert.Equal(("Sales:Lists/Orders", "Archive:Lists/Orders"), (NamesIn("SalesContext")["context.Orders"], NamesIn("SalesContext")["context.Orders2"]));
        Assert.Equal("Archive:Lists/Orders", NamesIn("ArchiveContext")["context.Orders"]);
        Assert.DoesNotContain(_warnings, warning => warning.Contains("Before, "));
    }

    [Fact]
    public async Task Of_two_List_Contexts_that_have_a_List_the_one_that_is_replaced_says_what_it_is_called()
    {
        _sites.Add(Sales, "Lists/Orders", new ColumnSchema("Due_x0020_Date", "Due Date", "DateTime"));
        await ScaffoldAsync("--site", SalesSite, "--context", "AContext", "--list", "Lists/Orders=Order");
        await ScaffoldAsync("--site", SalesSite, "--context", "SalesContext", "--list", "Lists/Orders=Purchase");

        await ScaffoldAsync("--site", SalesSite, "--context", "SalesContext");

        Assert.Equal(["Purchase", "Purchase.DueDate", "Purchase.Title", "context.Orders"], NamesIn("SalesContext").Keys.Order(StringComparer.Ordinal));
        Assert.DoesNotContain(_warnings, warning => warning.Contains(" is the "));

        // The class stands for the same List in both, so nothing is to be said of it.
        await ScaffoldAsync("--site", SalesSite, "--context", "AContext", "--list", "Lists/Orders=Purchase");

        Assert.Equal("Sales:Lists/Orders", NamesIn("AContext")["Purchase"]);
        Assert.DoesNotContain(_warnings, warning => warning.Contains(" is the "));
    }

    /// <summary>The file of the old List Context stays where it is, and goes on using its classes.</summary>
    [Fact]
    public async Task A_List_Context_of_another_name_takes_no_class_from_the_one_that_is_left_over()
    {
        _sites.Add(Sales, "Lists/SupportCases");
        await ScaffoldAsync("--site", SalesSite);

        _sites.Remove(Sales, "Lists/SupportCases");
        _sites.Add(Sales, "Lists/Support Cases");
        _sites.Add(Archive, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite, "--site", ArchiveSite);

        Assert.Equal("Sales:Lists/SupportCases", NamesIn("SalesContext")["SupportCases"]);
        Assert.Equal(
            [
                "warning: SupportCases2 is the Entity of List Lists/Support Cases in Site Role Sales. " +
                "It is not called SupportCases, since SupportCases is the Entity of List Lists/SupportCases in Site Role Sales in SalesContext.",
                "warning: ModelContext.SupportCases is the ListSet of List Lists/Support Cases in Site Role Sales. " +
                "Before, it stood for List Lists/SupportCases in Site Role Sales: check the code that uses it, which may still compile.",
            ],
            _warnings.Where(warning => warning.Contains(" is the ")));
    }

    /// <summary>A second List Context beside the first replaces nothing, so what that calls a List is not kept.</summary>
    [Fact]
    public async Task Without_force_names_are_given_as_in_an_empty_folder()
    {
        _sites.Add(Sales, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");
        var error = new StringWriter();

        Assert.Equal(0, await RunAsync(["--site", SalesSite, "--context", "ReportContext"], force: false, error));

        Assert.Equal(["Order.cs", "Orders.cs", "ReportContext.cs", "SalesContext.cs"], Files().Select(file => file.Name));
    }

    [Fact]
    public async Task Names_in_a_developer_s_own_files_count_for_nothing_even_if_those_look_like_generated_ones()
    {
        _sites.Add(Sales, "Lists/Orders", new ColumnSchema("Due_x0020_Date", "Due Date", "DateTime"));
        await File.WriteAllTextAsync(Path.Combine(_folder, "MyContext.cs"), """
            using SharePoint.Lists;

            namespace Contoso.Sales;

            public partial class MyContext(ListContextOptions options) : ListContext(options)
            {
                public ListSet<MyOrder> MyOrders { get; set; } = null!;

                protected override void OnModelCreating(ListModelBuilder model)
                {
                    model.Entity<MyOrder>()
                        .ToList("Lists/Orders")
                        .InSiteRole("Sales")
                        .HasColumnName(e => e.Deadline, "Due_x0020_Date");
                }
            }
            """);

        await ScaffoldAsync("--site", SalesSite);

        Assert.Equal(["MyContext.cs", "Orders.cs", "SalesContext.cs"], Files().Select(file => file.Name));
        Assert.Contains(" DueDate ", Files().Single(file => file.Name == "Orders.cs").Content);
        Assert.Contains(" Orders ", Files().Single(file => file.Name == "SalesContext.cs").Content);
    }

    [Fact]
    public async Task What_another_version_wrote_into_a_mapping_does_not_make_the_names_around_it_get_lost()
    {
        var orders = _sites.Add(Sales, "Lists/Orders", new("Due_x0020_Date", "Due Date", "DateTime"), new("Pay_x0020_Date", "Pay Date", "DateTime"));
        await ScaffoldAsync("--site", SalesSite);
        var context = Path.Combine(_folder, "SalesContext.cs");
        const string line = ".HasColumnName(e => e.PayDate,";
        await File.WriteAllTextAsync(context, (await File.ReadAllTextAsync(context)).Replace(line, $".HasVersion(e => e.Version)\n            {line}"));

        orders.AddRange([new("DueDate", "Due", "DateTime"), new("PayDate", "Pay", "DateTime")]);
        await ScaffoldAsync("--site", SalesSite);

        Assert.Equal(
            [("Title", "Title"), ("DueDate", "Due_x0020_Date"), ("PayDate", "Pay_x0020_Date"), ("DueDate2", "DueDate"), ("PayDate2", "PayDate")],
            PropertiesOf("Orders", NamesIn("SalesContext")));
    }

    /// <summary>Signing in and reading the Lists can take minutes, in which git may bring the files of a colleague.</summary>
    [Fact]
    public async Task The_names_that_count_are_those_in_the_files_when_they_are_replaced()
    {
        _sites.Add(Sales, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Purchase");
        var ofAColleague = Files();
        await ScaffoldAsync("--site", SalesSite, "--list", "Lists/Orders=Order");

        _sites.Reading = () => ofAColleague.ForEach(file => File.WriteAllText(Path.Combine(_folder, file.Name), file.Content));
        await ScaffoldAsync("--site", SalesSite);

        Assert.Equal("Sales:Lists/Orders", NamesIn("SalesContext")["Purchase"]);
    }

    [Fact]
    public async Task A_file_that_cannot_be_read_ends_it_since_its_names_are_not_known()
    {
        _sites.Add(Sales, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite);
        var before = Files();
        var context = Path.Combine(_folder, "SalesContext.cs");
        var error = new StringWriter();

        _sites.Add(Sales, "Lists/(Orders)");
        using (new FileStream(context, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert.Equal(1, await RunAsync(["--site", SalesSite], force: true, error));
        }

        Assert.StartsWith($"error: Nothing was written, since {context} cannot be read: ", Assert.Single(Lines(error)));
        Assert.Equal(before, Files());
    }

    /// <summary>Emacs puts one beside a file that is being edited. On Windows, not everybody can make a link, and Emacs makes none.</summary>
    [Fact]
    public async Task A_link_to_nowhere_is_passed_over()
    {
        if (OperatingSystem.IsWindows())
        {
            return;
        }

        _sites.Add(Sales, "Lists/Orders");
        await ScaffoldAsync("--site", SalesSite);
        File.CreateSymbolicLink(Path.Combine(_folder, ".#Orders.cs"), "somebody@somewhere.1:2");

        await ScaffoldAsync("--site", SalesSite);

        Assert.Empty(_warnings);
    }

    /// <summary>The properties of an Entity, each with the column that it stands for.</summary>
    private static IEnumerable<(string Property, string Column)> PropertiesOf(string entity, Dictionary<string, string> names) =>
        names.Where(name => name.Key.StartsWith($"{entity}.", StringComparison.Ordinal)).Select(name => (name.Key[(entity.Length + 1)..], name.Value));

    /// <summary>What every name in a generated List Context and its Entities stands for, as the library takes it.</summary>
    private Dictionary<string, string> NamesIn(string contextName)
    {
        using var context = GeneratedAssembly.Compile(Files()).CreateContext($"Contoso.Sales.{contextName}", new ListContextOptions().UseGateway(new FakeSharePointGateway()));
        var names = new Dictionary<string, string>();
        foreach (var set in context.GetType().GetProperties())
        {
            var entity = context.Model.GetEntity(set.PropertyType.GetGenericArguments().Single());
            names.Add($"context.{set.Name}", $"{entity.SiteRole}:{entity.List}");
            names.Add(entity.Name, $"{entity.SiteRole}:{entity.List}");
            foreach (var column in entity.Columns)
            {
                names.Add($"{entity.Name}.{column.Property.Name}", column.ColumnName);
            }

            foreach (var lookup in entity.Lookups)
            {
                names.Add($"{entity.Name}.{lookup.Navigation.Name}", $"the {(lookup.HoldsSeveral ? "items" : "item")} of {lookup.LookupColumn}");
                names.Add($"{entity.Name}.{lookup.IdProperty!.Name}", $"the {(lookup.HoldsSeveral ? "ids" : "id")} of {lookup.LookupColumn}");
            }
        }

        return names;
    }

    /// <summary>Scaffolds into the folder, where the files of the last time are replaced.</summary>
    private async Task ScaffoldAsync(params string[] options)
    {
        var error = new StringWriter();
        var exitCode = await RunAsync(options, force: true, error);
        Assert.True(exitCode == 0, error.ToString());
        _warnings = Lines(error);
    }

    private Task<int> RunAsync(string[] options, bool force, StringWriter error) =>
        ScaffoldCommand.RunAsync(
            [
                "scaffold",
                .. options,
                .. force ? ["--force"] : Array.Empty<string>(),
                "--namespace", "Contoso.Sales",
                "--output", _folder,
                "--tenant-id", "contoso.onmicrosoft.com",
                "--client-id", "11111111-2222-3333-4444-555555555555",
                "--certificate-thumbprint", "ABCDEF",
            ],
            new StringWriter(),
            error,
            _ => null,
            _ => new Scaffolder(_sites));

    private static string[] Lines(StringWriter writer) => writer.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);

    private List<ScaffoldedFile> Files() =>
        Directory.GetFiles(_folder).Order(StringComparer.Ordinal).Select(path => new ScaffoldedFile(Path.GetFileName(path), File.ReadAllText(path))).ToList();

    /// <summary>Sites whose Lists a test changes between two runs.</summary>
    private sealed class ChangingSites : ISchemaReader
    {
        private readonly Dictionary<Uri, List<ListSchema>> _lists = [];

        /// <summary>Runs when the columns are read.</summary>
        public Action Reading { get; set; } = () => { };

        /// <summary>Makes a List with a Title and these columns.</summary>
        /// <returns>All of its columns, which can be changed.</returns>
        public List<ColumnSchema> Add(string site, string url, params ColumnSchema[] more)
        {
            List<ColumnSchema> columns = [new ColumnSchema("Title", "Title", "Text"), .. more];
            _lists.TryAdd(new Uri(site), []);
            _lists[new Uri(site)].Add(new ListSchema(Guid.NewGuid(), url, columns));
            return columns;
        }

        public void Remove(string site, string url) => _lists[new Uri(site)].Remove(Schema(site, url));

        public ListSchema Schema(string site, string url) => _lists[new Uri(site)].Single(list => list.Url == url);

        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<SiteList>>(_lists[site].Select(list => new SiteList(list.Id, list.Url)).ToList());

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken)
        {
            Reading();
            return Task.FromResult<IReadOnlyList<ListSchema>>(lists.Select(found => _lists[site].Single(list => list.Id == found.Id)).ToList());
        }
    }
}
