using SharePoint.Lists.Tool;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// What <c>dotnet listcontext scaffold</c> can see to be wrong in the command itself, and in the folder that it names: that is an error before the browser
/// opens. The tool keeps no token, so whoever is told afterwards has to sign in once more.
/// </summary>
public sealed class WrongCommandTests : IDisposable
{
    private const string Sales = "Sales=https://contoso.sharepoint.com/sites/sales-denmark";

    /// <summary>The tenant's root Site, with whose address all others begin.</summary>
    private const string Hub = "Hub=https://contoso.sharepoint.com";

    /// <summary>A Site below another.</summary>
    private const string Archive = "Archive=https://contoso.sharepoint.com/sites/sales-denmark/archive/";

    private readonly string _folder = Directory.CreateTempSubdirectory("listcontext-").FullName;
    private readonly StringWriter _output = new();
    private readonly StringWriter _error = new();
    private readonly List<string> _lists = ["Lists/Orders", "Lists/Customers"];
    private readonly List<string> _read = [];
    private bool _signedIn;

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    [Theory]
    [InlineData("--namespace", "My-App", "'My-App' is not a C# namespace.")]
    [InlineData("--context", "sales-context", "'sales-context' cannot name the List Context: it is not a C# class name with a capital letter, or is taken.")]
    [InlineData(
        "--list",
        "Lists/Orders=class",
        "'class' cannot name the Entity of List Lists/Orders in Site Role Sales: it is not a C# class name with a capital letter, or is taken. " +
        "Give the Entity another name with Sales:Lists/Orders=Name.")]
    [InlineData(
        "--list",
        "Lists/Orders=SalesContext", // What the List Context is called when nobody names it.
        "'SalesContext' cannot name the Entity of List Lists/Orders in Site Role Sales: it is not a C# class name with a capital letter, or is taken. " +
        "Give the Entity another name with Sales:Lists/Orders=Name.")]
    public async Task A_name_that_CSharp_does_not_allow_is_refused_before_anybody_signs_in(string option, string name, string problem)
    {
        Assert.Equal(1, await RunAsync("--site", Sales, option, name));

        AssertRefusedAtOnce(problem);
    }

    [Fact]
    public async Task A_name_for_two_Lists_is_refused_before_anybody_signs_in()
    {
        Assert.Equal(1, await RunAsync("--site", Sales, "--list", "Lists/Orders=Order", "--list", "Lists/Customers=order"));

        AssertRefusedAtOnce("'Order' is asked for as the Entity of 2 Lists: Sales:Lists/Orders, Sales:Lists/Customers. Give each its own name.");
    }

    /// <summary>
    /// Giving each its own name would be no way out, and the class has one file, not two that are in each other's way. Which options name one List is told when it is
    /// found, as it is of those with different names.
    /// </summary>
    [Theory]
    [InlineData("lists/orders=Order")]
    [InlineData("Lists/%4Frders=Order")]
    [InlineData("lists/orders=ORDER")]
    [InlineData("lists/orders=Purchase")]
    public async Task Two_options_that_name_one_List_are_not_taken_for_two_Lists(string again)
    {
        Assert.Equal(0, await RunAsync("--site", Sales, "--list", "Lists/Orders=Order"));

        Assert.Equal(1, await RunAsync("--site", Sales, "--list", "Lists/Orders=Order", "--list", again, "--force"));

        Assert.EndsWith(
            $"error: List Lists/Orders on Site https://contoso.sharepoint.com/sites/sales-denmark is named by more than one --list.{Environment.NewLine}", _error.ToString());
    }

    [Theory]
    [InlineData("SalesContext.cs")]
    [InlineData("Order.cs")]
    [InlineData("Order.cs", "SalesContext.cs")]
    public async Task Files_that_are_there_are_refused_before_anybody_signs_in_unless_they_are_to_be_replaced(params string[] there)
    {
        string[] command = ["--site", Sales, "--list", "Lists/Orders=Order"];
        Assert.Equal(0, await RunAsync(command));
        Assert.All(new[] { "Order.cs", "SalesContext.cs" }.Except(there), file => File.Delete(PathOf(file)));

        Assert.Equal(1, await RunAsync(command));

        AssertRefusedAtOnce(
            $"Nothing was written, since these files exist already: {string.Join(", ", there.Select(PathOf))}. Pass --force to replace files this tool generated.");

        Assert.Equal(0, await RunAsync([.. command, "--force"]));
        Assert.True(_signedIn);
    }

    [Theory]
    [InlineData("SalesContext.cs")]
    [InlineData("Order.cs")]
    public async Task A_file_that_may_be_the_developer_s_own_is_refused_before_anybody_signs_in_to_replace_it(string file)
    {
        await File.WriteAllTextAsync(PathOf(file), "// Mine");

        Assert.Equal(1, await RunAsync("--site", Sales, "--list", "Lists/Orders=Order", "--force"));

        AssertRefusedAtOnce(
            $"Nothing was written, since these files do not start with this tool's header, so they may be your own: {PathOf(file)}. " +
            "Move them, or write to another folder with --output.");
    }

    /// <summary>A class that the command does not name is called after its List, so its file is known only then.</summary>
    [Theory]
    [InlineData]
    [InlineData("--force")]
    public async Task A_file_whose_name_only_the_Lists_tell_is_refused_when_they_have_been_read(params string[] force)
    {
        await File.WriteAllTextAsync(PathOf("Orders.cs"), "// Mine");

        Assert.Equal(1, await RunAsync(["--site", Sales, .. force]));

        Assert.True(_signedIn);
        Assert.Contains("error: Nothing was written, since these files ", _error.ToString());
        Assert.Contains(PathOf("Orders.cs"), _error.ToString());
        Assert.Equal("// Mine", await File.ReadAllTextAsync(Assert.Single(Directory.GetFiles(_folder))));
    }

    /// <summary>Whichever file it is: the names in all of them are kept (ADR 0013).</summary>
    [Fact]
    public async Task A_file_that_cannot_be_read_is_an_error_before_anybody_signs_in_to_replace_the_files()
    {
        Assert.Equal(0, await RunAsync("--site", Sales));

        using (new FileStream(PathOf("Customers.cs"), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
        {
            Assert.Equal(1, await RunAsync("--site", Sales, "--force"));
        }

        Assert.StartsWith($"error: Nothing was written, since {PathOf("Customers.cs")} cannot be read: ", _error.ToString());
        Assert.False(_signedIn);
    }

    [Fact]
    public async Task The_address_of_a_List_is_refused_with_what_to_write_instead()
    {
        Assert.Equal(1, await RunAsync("--site", Sales, "--list", "https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx=Order"));

        AssertRefusedAtOnce(
            "--list https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx=Order is not a List's URL on its Site. " +
            "Write --list Lists/Orders=Order instead.");
    }

    /// <summary>
    /// The address of the orders, with and without a Site Role, the Site, the page, a query and a class. What follows the last <c>=</c> of a query is no class, unless
    /// that is one more than the query has itself.
    /// </summary>
    public static TheoryData<string, string> AddressesOfOrders
    {
        get
        {
            var addresses = new TheoryData<string, string>();
            foreach (var (siteRole, site, page, name) in
                from siteRole in new[] { "", "Sales:" }
                from site in new[] { "https://contoso.sharepoint.com/sites/sales-denmark/", "/sites/sales-denmark/", "" }
                from page in new[] { "", "/AllItems.aspx", "/AllItems.aspx?env=WebViewList", "/My%20view.ASPX?viewid=1&web=1", "?web=1" }
                from name in new[] { "", "=Order" }
                where site != "" || page != ""
                select (siteRole, site, page, name))
            {
                addresses.Add($"{siteRole}{site}Lists/Orders{page}{name}", $"Lists/Orders{name}");
            }

            return addresses;
        }
    }

    [Theory]
    [MemberData(nameof(AddressesOfOrders))]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx#InplviewHash1f=Paged%3DTRUE", "Lists/Orders")] // The classic view.
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx?web=1#InplviewHash1f=Paged%3DTRUE", "Lists/Orders")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx?web=1#InplviewHash1f=Paged%3DTRUE=Order", "Lists/Orders=Order")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx?xsdata=MDV8MDJ8==", "Lists/Orders")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx=", "Lists/Orders")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark//Lists/Orders//", "Lists/Orders")]
    public async Task However_the_address_of_a_List_is_given_the_error_says_what_to_write_instead(string address, string instead)
    {
        Assert.Equal(1, await RunAsync("--site", Sales, "--list", address));

        AssertRefusedAtOnce($"--list {address} is not a List's URL on its Site. Write --list {instead} instead.");
    }

    [Theory]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders/AllItems.aspx?env=WebViewList=Order", "--list Sales:Lists/Orders=Order")]
    [InlineData("https://Contoso.SharePoint.com/Sites/Sales%2DDenmark/lists/orders", "--list Sales:lists/orders")]
    [InlineData("contoso.sharepoint.com/sites/sales-denmark/Lists/Orders", "--list Sales:Lists/Orders")]
    [InlineData("/sites/sales-denmark/Lists/Orders", "--list Sales:Lists/Orders")]
    [InlineData("sites/sales-denmark/Lists/Orders", "--list Sales:Lists/Orders")]
    [InlineData("https://contoso.sharepoint.com/Lists/Products/AllItems.aspx=Product", "--list Hub:Lists/Products=Product")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/archive/Lists/Orders", "--list Archive:Lists/Orders")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Orders", "--list Sales:Orders")] // A List that was made outside of the folder Lists.
    [InlineData("/sites/sales-denmark/Orders", "--list Sales:Orders")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/_catalogs/users/detail.aspx", "--list Sales:_catalogs/users")] // One of SharePoint's own.
    [InlineData("Hub:https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders", "--list Sales:Lists/Orders")] // The address knows better.
    [InlineData("Nowhere:https://contoso.sharepoint.com/sites/sales-denmark/Lists/Orders", "--list Sales:Lists/Orders")]
    [InlineData("Sales:Lists/Orders/AllItems.aspx=Order", "--list Sales:Lists/Orders=Order")]
    [InlineData("Lists/Orders/AllItems.aspx", "--list Hub:Lists/Orders or --list Sales:Lists/Orders or --list Archive:Lists/Orders")] // Nothing tells which.
    public async Task With_several_Sites_what_to_write_instead_has_the_Site_Role_of_the_address(string address, string instead)
    {
        Assert.Equal(1, await RunAsync("--site", Hub, "--site", Sales, "--site", Archive, "--list", address));

        AssertRefusedAtOnce($"--list {address} is not a List's URL on its Site. Write {instead} instead.");
    }

    [Theory]
    [InlineData("https://contoso.sharepoint.com/sites/sales-sweden/Lists/Orders/AllItems.aspx=Order")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark-2/Lists/Orders")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/shop/Lists/Orders")] // On a Site below one of them.
    [InlineData("https://contoso.sharepoint.com/sites/sales-sweden/Orders/AllItems.aspx")] // Outside of the folder Lists.
    [InlineData("https://fabrikam.sharepoint.com/sites/sales-denmark/Lists/Orders")]
    [InlineData("/sites/sales-sweden/Lists/Orders")]
    [InlineData("Sales:/sites/sales-sweden/Lists/Orders")]
    [InlineData("/archive/Lists/Orders")] // Ends as the address of a Site does, which has a List with this URL too.
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark")] // A Site's own address.
    [InlineData("https://contoso.sharepoint.com/")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/_layouts/15/viewlsts.aspx?view=14")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/_layouts/viewlsts.aspx")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/SitePages/Orders.aspx")] // A page may show a List, but does not tell which.
    [InlineData("https://contoso.sharepoint.com/:l:/s/sales-denmark/Eb1T?e=mR4x")] // A link for sharing.
    public async Task An_address_of_no_List_on_the_Sites_is_said_to_be_that(string address)
    {
        Assert.Equal(1, await RunAsync("--site", Hub, "--site", Sales, "--site", Archive, "--list", address));

        AssertRefusedAtOnce(
            $"--list {address} is not the address of a List on any Site that --site gives: https://contoso.sharepoint.com/, " +
            "https://contoso.sharepoint.com/sites/sales-denmark, https://contoso.sharepoint.com/sites/sales-denmark/archive/. " +
            "Give its Site with a --site of its own, and the List by its URL there, e.g. --list CustomerSite:Lists/Orders=Order.");
    }

    /// <summary>Whoever copied one address copied the others too.</summary>
    [Fact]
    public async Task Every_address_is_refused_in_one_run()
    {
        const string sales = "https://contoso.sharepoint.com/sites/sales-denmark";

        Assert.Equal(1, await RunAsync("--site", Sales, "--list", $"{sales}/Lists/Orders/AllItems.aspx=Order", "--list", "Lists/Customers", "--list", $"{sales}/Lists/Shipments"));

        Assert.Equal(
            [
                $"error: --list {sales}/Lists/Orders/AllItems.aspx=Order is not a List's URL on its Site. Write --list Lists/Orders=Order instead.",
                $"error: --list {sales}/Lists/Shipments is not a List's URL on its Site. Write --list Lists/Shipments instead.",
            ],
            _error.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries));
        Assert.False(_signedIn);
    }

    [Theory]
    [InlineData("Orders", "Orders")]
    [InlineData("/Lists/Shipments/", "Lists/Shipments")]
    [InlineData("Lists/Support%20cases=SupportCase", "Lists/Support cases")]
    [InlineData("Lists/C# tips=Tip", "Lists/C# tips")]
    [InlineData("Lists/Pages.aspx", "Lists/Pages.aspx")]
    [InlineData("_catalogs/users", "_catalogs/users")]
    [InlineData("Shop/Orders", "Shop/Orders")]
    public async Task What_can_be_a_List_s_URL_on_its_Site_is_looked_for_there(string value, string list)
    {
        _lists.Add(list);

        Assert.Equal(0, await RunAsync("--site", Sales, "--list", value));

        Assert.Equal([list], _read);
    }

    /// <summary>Its pages are in a folder of their own. A List called that has them in its own folder, as every List has.</summary>
    [Theory]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Shared%20Documents/Forms/AllItems.aspx", "is the address of a document library, which cannot be scaffolded.")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-sweden/Shared%20Documents/Forms/AllItems.aspx?id=1=Document", "is the address of a document library, which cannot be scaffolded.")]
    [InlineData("Sales:Shared Documents/Forms/AllItems.aspx", "is the address of a document library, which cannot be scaffolded.")]
    [InlineData("https://contoso.sharepoint.com/sites/sales-denmark/Lists/Forms/AllItems.aspx", "is not a List's URL on its Site. Write --list Lists/Forms instead.")]
    public async Task The_address_of_a_document_library_is_said_to_be_that(string address, string problem)
    {
        Assert.Equal(1, await RunAsync("--site", Sales, "--list", address));

        AssertRefusedAtOnce($"--list {address} {problem}");
    }

    /// <summary>A shell reads some characters as its own, also between quotes, and the tool a <c>=</c>.</summary>
    [Theory]
    [InlineData("Lists/Support%20cases/AllItems.aspx=SupportCase", "Lists/Support cases", "\"Lists/Support cases=SupportCase\"")]
    [InlineData("Lists/L%C3%B8n-2_a.b/AllItems.aspx", "Lists/Løn-2_a.b", "Lists/Løn-2_a.b")]
    [InlineData("Lists/Budget%20$year/AllItems.aspx?env=WebViewList", "Lists/Budget $year", "\"Lists/Budget %24year\"")]
    [InlineData("Lists/A=B/AllItems.aspx", "Lists/A=B", "Lists/A%3DB")]
    [InlineData("Lists/A=B/AllItems.aspx=Order", "Lists/A=B", "Lists/A%3DB=Order")]
    [InlineData("Lists/100%25%60'%E2%80%9C&;!(%5B/AllItems.aspx", "Lists/100%`'“&;!([", "Lists/100%25%60%27%E2%80%9C%26%3B%21%28%5B")]
    [InlineData("Lists/%F0%9F%98%80/AllItems.aspx", "Lists/😀", "Lists/%F0%9F%98%80")]
    public async Task What_to_write_instead_works_as_it_is_printed_whatever_is_in_the_address(string address, string list, string instead)
    {
        _lists.Add(list);
        Assert.Equal(1, await RunAsync("--site", Sales, "--list", $"https://contoso.sharepoint.com/sites/sales-denmark/{address}"));
        Assert.EndsWith($" Write --list {instead} instead.{Environment.NewLine}", _error.ToString());

        Assert.Equal(0, await RunAsync("--site", Sales, "--list", instead.Trim('"')));

        Assert.Equal([list], _read);
    }

    /// <summary>The one error is all that is printed: nobody was asked to sign in, and no file was written.</summary>
    private void AssertRefusedAtOnce(string problem)
    {
        Assert.Equal($"error: {problem}{Environment.NewLine}", _error.ToString());
        Assert.False(_signedIn);
        Assert.Equal("", _output.ToString());
    }

    /// <summary>Runs the tool, signing in in the browser. A namespace is given if the test gives none.</summary>
    private Task<int> RunAsync(params string[] arguments)
    {
        _output.GetStringBuilder().Clear();
        _error.GetStringBuilder().Clear();
        _signedIn = false;
        return ScaffoldCommand.RunAsync(
            ["scaffold", .. arguments, "--output", _folder, .. arguments.Contains("--namespace") ? Array.Empty<string>() : ["--namespace", "Contoso.Sales"]],
            _output,
            _error,
            variable => variable == Guides.ClientIdVariable ? "app" : null,
            _ =>
            {
                _signedIn = true;
                return new Scaffolder(new StubReader(_lists, _read));
            });
    }

    private string PathOf(string file) => Path.Combine(_folder, file);

    /// <summary>Every Site has the same Lists.</summary>
    /// <param name="urls">Their URLs.</param>
    /// <param name="read">Where the URLs of those are added whose columns are read.</param>
    private sealed class StubReader(IReadOnlyList<string> urls, List<string> read) : ISchemaReader
    {
        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<SiteList>>(urls.Select(url => new SiteList(Guid.NewGuid(), url)).ToList());

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken)
        {
            read.AddRange(lists.Select(l => l.Url));
            return Task.FromResult<IReadOnlyList<ListSchema>>(lists.Select(l => new ListSchema(l.Id, l.Url, [new ColumnSchema("Title", "Title", "Text")])).ToList());
        }
    }
}
