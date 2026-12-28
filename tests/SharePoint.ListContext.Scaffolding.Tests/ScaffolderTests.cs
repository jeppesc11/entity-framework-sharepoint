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

    [Fact]
    public async Task Two_Sites_in_one_Site_Role_are_refused()
    {
        var error = await Assert.ThrowsAsync<ArgumentException>(() =>
            new Scaffolder(new StubReader()).ScaffoldAsync([Site("Hub"), Site("hub")], Options));

        Assert.Contains("Site Role Hub", error.Message);
    }

    private static RequestedSite Site(string siteRole) => new(siteRole, new Uri("https://contoso.sharepoint.com/sites/hub"), []);

    private sealed class StubReader : ISchemaReader
    {
        public List<SiteList> Lists { get; } = [new(Guid.NewGuid(), "Lists/Orders"), new(Guid.NewGuid(), "Shared Documents") { IsDocumentLibrary = true }];

        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken) => Task.FromResult<IReadOnlyList<SiteList>>(Lists);

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<ListSchema>>(
                lists.Select(l => new ListSchema(l.Id, l.Url, [new ColumnSchema("Place", "Place", "Location")])).ToList());
    }
}
