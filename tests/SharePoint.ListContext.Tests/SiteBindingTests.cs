namespace SharePoint.Lists.Tests;

public sealed class SiteBindingTests
{
    [Fact]
    public void Creating_a_List_Context_without_binding_a_Site_Role_of_its_model_fails_naming_the_Site_Role()
    {
        var options = new ListContextOptions()
            .BindSiteRole("Hub", new Uri(Portal.HubUrl))
            .UseGateway(Portal.Fake());

        var error = Assert.Throws<InvalidOperationException>(() => new PortalContext(options));

        Assert.Contains("'CustomerSite'", error.Message);
        Assert.Contains("PortalContext", error.Message);
    }

    [Fact]
    public void Creating_a_List_Context_with_a_Site_Role_its_model_does_not_have_fails_naming_the_Site_Role()
    {
        var options = new ListContextOptions()
            .BindSiteRole("Hub", new Uri(Portal.HubUrl))
            .BindSiteRole("CustomerSite", new Uri(Portal.CustomerSiteUrl(1)))
            .BindSiteRole("Archive", new Uri("https://contoso.sharepoint.com/sites/archive"))
            .UseGateway(Portal.Fake());

        var error = Assert.Throws<InvalidOperationException>(() => new PortalContext(options));

        Assert.Contains("'Archive'", error.Message);
        Assert.Contains("PortalContext", error.Message);
    }

    [Theory]
    [InlineData("http://contoso.sharepoint.com/sites/hub")]
    [InlineData("HTTP://contoso.sharepoint.com/sites/hub")]
    [InlineData("ftp://contoso.sharepoint.com/sites/hub")]
    [InlineData("sites/hub")]
    [InlineData("/sites/hub")] // On Linux and macOS that is a file, and absolute.
    public void Binding_a_Site_Role_to_anything_but_an_absolute_https_URL_fails_naming_the_Site_Role_and_the_URL(string url)
    {
        var error = Assert.Throws<ArgumentException>(() => new ListContextOptions().BindSiteRole("Hub", new Uri(url, UriKind.RelativeOrAbsolute)));

        Assert.Contains("'Hub'", error.Message);
        Assert.Contains("an absolute https URL", error.Message);
        Assert.Contains("sites/hub'", error.Message);
    }

    [Fact]
    public async Task A_List_Context_keeps_the_Sites_it_was_created_with_when_its_options_are_bound_again()
    {
        const string other = "https://contoso.sharepoint.com/sites/customer-2";
        var (gateway, _) = Projects.Fake();
        gateway.AddList(other, "Lists/ProjectRequests");
        var options = new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway);
        await using var context = new ProjectsContext(options);

        options.BindSiteRole("CustomerSite", new Uri(other));
        await context.ProjectRequests.ToListAsync();

        Assert.Equal(new Uri(Projects.CustomerSiteUrl), Assert.Single(gateway.CamlRequests).Site);
    }
}
