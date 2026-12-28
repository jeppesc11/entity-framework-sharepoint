namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>Scaffolding from a program of one's own. What it gives is tested through the tool, which uses it too.</summary>
public sealed class ScaffolderTests
{
    private static readonly ScaffoldOptions Options = new("PortalContext", "Contoso.Portal");

    [Fact]
    public async Task It_gives_the_files_and_one_list_of_everything_left_out()
    {
        var code = await new Scaffolder(new StubReader()).ScaffoldAsync([Site("Hub")], Options);

        Assert.Equal(["Orders.cs", "PortalContext.cs"], code.Files.Select(f => f.Name));
        Assert.Collection(
            code.Warnings,
            list => Assert.Contains("Shared Documents", list),
            column => Assert.StartsWith("Column 'Place'", column));
    }

    [Fact]
    public async Task The_names_in_the_files_that_it_is_given_stay()
    {
        var reader = new StubReader();
        var first = await new Scaffolder(reader).ScaffoldAsync([Site("Hub")], Options);

        reader.Lists.Insert(0, new SiteList(Guid.NewGuid(), "Lists/(Orders)"));
        var again = await new Scaffolder(reader).ScaffoldAsync([Site("Hub")], Options, first.Files);

        Assert.Equal(["Orders2.cs", "Orders.cs", "PortalContext.cs"], again.Files.Select(f => f.Name));
        Assert.Equal(first.Files[0], again.Files[1]);
    }

    /// <summary>The tool tells it from the command alone.</summary>
    [Fact]
    public async Task A_List_that_is_named_twice_is_refused()
    {
        var hub = Site("Hub") with { Lists = [new RequestedList("Lists/Orders", null), new RequestedList("lists/orders", "Order")] };

        var error = await Assert.ThrowsAsync<ScaffoldingException>(() => new Scaffolder(new StubReader()).ScaffoldAsync([hub], Options));

        Assert.StartsWith("List Lists/Orders on Site https://contoso.sharepoint.com/sites/hub is named by more than one", Assert.Single(error.Problems));
    }

    [Fact]
    public async Task Two_Sites_in_one_Site_Role_are_refused()
    {
        var error = await Assert.ThrowsAsync<ArgumentException>(() =>
            new Scaffolder(new StubReader()).ScaffoldAsync([Site("Hub"), Site("hub")], Options));

        Assert.Contains("Site Role Hub", error.Message);
    }

    [Theory]
    [InlineData("http://contoso.sharepoint.com/sites/sales")]
    [InlineData("/sites/sales")]
    public async Task A_Site_without_https_is_refused_before_anything_is_read_since_the_access_token_would_go_out_unencrypted(string url)
    {
        var reader = new StubReader();
        var sales = new RequestedSite("Sales", new Uri(url, UriKind.RelativeOrAbsolute), []);

        var error = await Assert.ThrowsAsync<ArgumentException>(() => new Scaffolder(reader).ScaffoldAsync([Site("Hub"), sales], Options));

        Assert.Contains($"Site Role 'Sales' must be an absolute https URL, so that the access token goes out encrypted, but was '{url}'", error.Message);
        Assert.Equal(0, reader.Reads);
    }

    /// <summary>That a program can make one with only what is public, <see cref="PublicSurfaceTests"/> shows.</summary>
    [Fact]
    public void An_exception_that_a_program_makes_for_its_own_tests_says_what_the_librarys_does()
    {
        var cause = new TimeoutException();
        var one = new ScaffoldingException("Site https://contoso.sharepoint.com/ was not found.", cause);
        var several = new ScaffoldingException(["List Lists/Orders was not found.", "List Lists/Clients was not found."]);

        Assert.Equal(["Site https://contoso.sharepoint.com/ was not found."], one.Problems);
        Assert.Equal((one.Problems[0], cause), (one.Message, one.InnerException));
        Assert.Equal(["List Lists/Orders was not found.", "List Lists/Clients was not found."], several.Problems);
        Assert.Equal(several.Problems, several.Message.Split(Environment.NewLine));
        Assert.Throws<ArgumentException>(() => new ScaffoldingException([]));
    }

    private static RequestedSite Site(string siteRole) => new(siteRole, new Uri("https://contoso.sharepoint.com/sites/hub"), []);

    private sealed class StubReader : ISchemaReader
    {
        public List<SiteList> Lists { get; } = [new(Guid.NewGuid(), "Lists/Orders"), new(Guid.NewGuid(), "Shared Documents") { IsDocumentLibrary = true }];

        public int Reads { get; private set; }

        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken)
        {
            Reads++;
            return Task.FromResult<IReadOnlyList<SiteList>>(Lists);
        }

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<ListSchema>>(
                lists.Select(l => new ListSchema(l.Id, l.Url, [new ColumnSchema("Place", "Place", "Location")])).ToList());
    }
}
