using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Identity.Client;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary><c>dotnet listcontext scaffold</c> from its arguments to the files it writes, over a stubbed SharePoint.</summary>
public sealed class ScaffoldCommandTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"listcontext-{Guid.NewGuid():N}");
    private readonly StringWriter _output = new();
    private readonly StringWriter _error = new();
    private readonly StubReader _reader = new();
    private readonly Dictionary<string, string?> _variables = [];
    private SignIn? _signIn;

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    [Fact]
    public async Task It_reads_the_List_and_writes_an_Entity_and_a_List_Context_that_compile()
    {
        var exitCode = await RunAsync(Arguments());

        Assert.Equal(0, exitCode);
        Assert.Equal("", _error.ToString());
        Assert.Equal([(new Uri("https://contoso.sharepoint.com/sites/customer-1"), "Lists/Orders")], _reader.Read);
        Assert.Equal(new CertificateSignIn("contoso.onmicrosoft.com", "11111111-2222-3333-4444-555555555555", "ABCDEF"), _signIn);
        Assert.Equal(["Order.cs", "PortalContext.cs"], WrittenFiles());
        Assert.All(WrittenFiles(), file => Assert.Contains(Path.Combine(_folder, file), _output.ToString()));
        var assembly = GeneratedAssembly.Compile(WrittenCode());
        Assert.NotNull(assembly.Type("Contoso.Portal.Order").GetProperty("Title"));
    }

    [Fact]
    public async Task Without_a_certificate_a_user_signs_in_in_the_browser()
    {
        Assert.Equal(0, await RunAsync(Without("--certificate-thumbprint")));

        Assert.Equal(new BrowserSignIn("contoso.onmicrosoft.com", "11111111-2222-3333-4444-555555555555"), _signIn);
        Assert.Equal(["Order.cs", "PortalContext.cs"], WrittenFiles());
    }

    [Fact]
    public async Task Before_the_browser_opens_it_says_so_and_what_to_do_if_the_page_shows_an_error()
    {
        _reader.Reading = () =>
        {
            Assert.Contains(
                "Sign in to contoso.onmicrosoft.com in the browser that opens now, with the app registration 11111111-2222-3333-4444-555555555555.", _error.ToString());
            Assert.Contains("http://localhost", _error.ToString());
        };

        Assert.Equal(0, await RunAsync(Without("--certificate-thumbprint")));

        Assert.Contains("browser", _error.ToString());
        Assert.Contains("Ctrl+C", _error.ToString());
    }

    [Theory]
    [InlineData("app", null, null, "app")]
    [InlineData(null, "client", null, "client")]
    [InlineData("app", "client", null, "app")]
    [InlineData(" ", "client", null, "client")]
    [InlineData("app", "client", "given", "given")]
    public async Task In_the_browser_the_app_registration_is_the_one_set_up_for_PnP_PowerShell_unless_one_is_given(string? appId, string? clientId, string? given, string used)
    {
        (_variables["ENTRAID_APP_ID"], _variables["ENTRAID_CLIENT_ID"]) = (appId, clientId);
        var arguments = Without("--certificate-thumbprint", "--client-id");

        Assert.Equal(0, await RunAsync(given is null ? arguments : [.. arguments, "--client-id", given]));

        Assert.Equal(new BrowserSignIn("contoso.onmicrosoft.com", used), _signIn);
    }

    [Fact]
    public async Task Without_an_app_registration_it_says_how_to_make_one_before_signing_in()
    {
        _variables["AZURE_CLIENT_ID"] = "what an application runs as"; // Not for signing in as a user (ADR 0006).

        Assert.NotEqual(0, await RunAsync(Without("--certificate-thumbprint", "--client-id")));

        var error = Assert.Single(Errors());
        Assert.Contains("--client-id", error);
        Assert.Contains("ENTRAID_APP_ID or ENTRAID_CLIENT_ID", error);
        Assert.Contains("Register-PnPEntraIDAppForInteractiveLogin -ApplicationName \"SharePoint.ListContext\" -Tenant contoso.onmicrosoft.com -SharePointDelegatePermissions AllSites.Read", error);
        Assert.Contains("An application that saves needs AllSites.Write instead", error);
        Assert.Null(_signIn);
    }

    [Fact]
    public async Task With_a_certificate_the_app_registration_has_to_be_given_since_it_is_the_one_the_certificate_belongs_to()
    {
        _variables["ENTRAID_APP_ID"] = "app";

        Assert.NotEqual(0, await RunAsync(Without("--client-id")));

        Assert.Equal("error: Option --client-id is missing.", Assert.Single(Errors()));
        Assert.Null(_signIn);
    }

    [Theory]
    [InlineData("https://contoso.sharepoint.com/sites/customer-1")]
    [InlineData("https://CONTOSO.sharepoint.com/sites/customer-1")]
    [InlineData("https://contoso-my.sharepoint.com/personal/customer-1")]
    [InlineData("https://contoso.sharepoint.com/sites/customer-1", "https://contoso-my.sharepoint.com/personal/hub")]
    public async Task In_the_browser_the_tenant_is_told_by_the_Sites_addresses(params string[] sites)
    {
        _reader.Sites["hub"] = _reader.Sites["customer-1"];

        Assert.Equal(0, await RunAsync([.. Without("--certificate-thumbprint", "--tenant-id", "--site", "--list"), .. SiteOptions(sites)]));

        Assert.Equal(new BrowserSignIn("contoso.onmicrosoft.com", "11111111-2222-3333-4444-555555555555"), _signIn);
    }

    [Theory]
    [InlineData("https://sharepoint.contoso.com/sites/customer-1")]
    [InlineData("https://contoso.sharepoint.com/sites/customer-1", "https://fabrikam.sharepoint.com/sites/hub")]
    [InlineData("https://contoso.sharepoint.com/sites/customer-1", "https://sharepoint.contoso.com/sites/hub")]
    public async Task A_tenant_the_addresses_do_not_tell_is_asked_for_instead_of_guessed(params string[] sites)
    {
        _reader.Sites["hub"] = _reader.Sites["customer-1"];
        string[] arguments = [.. Without("--certificate-thumbprint", "--tenant-id", "--site", "--list"), .. SiteOptions(sites)];

        Assert.NotEqual(0, await RunAsync(arguments));
        Assert.Contains("--tenant-id", Assert.Single(Errors()));
        Assert.Null(_signIn);

        Assert.Equal(0, await RunAsync([.. arguments, "--tenant-id", "fabrikam.com"]));
        Assert.Equal("fabrikam.com", _signIn!.TenantId);
    }

    [Theory]
    [InlineData("https://contoso.sharepoint.us/sites/customer-1")]
    [InlineData("https://CONTOSO-my.sharepoint.us/personal/customer-1")]
    [InlineData("https://contoso.sharepoint-mil.us/sites/customer-1")]
    [InlineData("https://contoso.sharepoint.cn/sites/customer-1")]
    public async Task A_Site_in_another_cloud_than_the_worldwide_one_is_refused_before_signing_in_however_that_is_asked_for(string site)
    {
        string[] sites = ["--site", $"CustomerSite={site}"];
        string[][] commands =
        [
            [.. Without("--site"), .. sites],
            [.. Without("--site", "--tenant-id"), .. sites],
            [.. Without("--site", "--certificate-thumbprint"), .. sites],
            [.. Without("--site", "--certificate-thumbprint", "--tenant-id"), .. sites],
        ];

        foreach (var command in commands)
        {
            _error.GetStringBuilder().Clear();

            Assert.Equal(1, await RunAsync(command));

            var error = Assert.Single(Lines(_error));
            Assert.StartsWith($"error: Site {new Uri(site)} is in another cloud of Microsoft's, and this tool only signs in to the worldwide one.", error);
            Assert.Contains("Write the classes by hand, or call Scaffolder", error);
            Assert.DoesNotContain("--tenant-id", error);
            Assert.Null(_signIn);
            Assert.False(Directory.Exists(_folder));
        }
    }

    [Fact]
    public async Task Of_several_Sites_the_error_names_each_that_is_in_another_cloud_and_no_other()
    {
        string[] sites = ["https://contoso.sharepoint.com/sites/customer-1", "https://contoso.sharepoint.us/sites/hub", "https://contoso.sharepoint.cn/sites/hub"];

        Assert.Equal(1, await RunAsync([.. Without("--site", "--list"), .. SiteOptions(sites)]));

        Assert.Collection(
            Errors(),
            hub => Assert.StartsWith($"error: Site {sites[1]} is in another cloud", hub),
            china => Assert.StartsWith($"error: Site {sites[2]} is in another cloud", china));
        Assert.DoesNotContain(sites[0], _error.ToString());
        Assert.Null(_signIn);
    }

    [Theory]
    [InlineData("https://sharepoint.contoso.com/sites/customer-1")]
    [InlineData("https://contososharepoint.us/sites/customer-1")]
    [InlineData("https://sharepoint.us.contoso.com/sites/customer-1")]
    public async Task An_address_in_no_cloud_that_is_known_is_signed_in_for_with_the_tenant_that_is_given(string site)
    {
        Assert.Equal(0, await RunAsync([.. Without("--site"), "--site", $"CustomerSite={site}"]));

        Assert.Equal("contoso.onmicrosoft.com", _signIn!.TenantId);
    }

    [Theory]
    [InlineData("--certificate-thumbprint")]
    [InlineData("--certificate-thumbprint=")]
    [InlineData("--certificate-thumbprint", " ")]
    public async Task A_certificate_option_without_a_value_is_an_error_not_a_sign_in_in_the_browser(params string[] option)
    {
        Assert.NotEqual(0, await RunAsync([.. Without("--certificate-thumbprint"), .. option]));

        Assert.Contains("--certificate-thumbprint", _error.ToString());
        Assert.Null(_signIn);
    }

    [Fact]
    public async Task An_option_and_its_value_may_be_joined_with_an_equals_sign()
    {
        Assert.Equal(0, await RunAsync([.. Without("--list"), "--list=Lists/Orders=Order"]));

        Assert.Equal("Lists/Orders", Assert.Single(_reader.Read).List);
        Assert.Contains("Order.cs", WrittenFiles());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task System_columns_are_scaffolded_only_with_their_option(bool asked)
    {
        _reader.Columns.Add(new ColumnSchema("Created", "Created", "DateTime") { FromBaseType = true, ReadOnly = true });

        Assert.Equal(0, await RunAsync(asked ? ["scaffold", "--system-columns", .. Arguments()[1..]] : Arguments()));

        Assert.Equal(asked, (await File.ReadAllTextAsync(Path.Combine(_folder, "Order.cs"))).Contains("DateTime? Created"));
        Assert.Equal("", _error.ToString());
    }

    [Theory]
    [InlineData("--system-columns=false")]
    [InlineData("--system-columns", "--system-columns")]
    public async Task The_system_columns_option_takes_no_value_and_is_given_once(params string[] given)
    {
        Assert.NotEqual(0, await RunAsync([.. Arguments(), .. given]));

        Assert.Contains("--system-columns", _error.ToString());
        Assert.Null(_signIn);
    }

    [Fact]
    public async Task Lists_of_several_Sites_are_scaffolded_into_one_List_Context_each_in_its_Site_Role()
    {
        _reader.Sites["hub"] = [new SiteList(Guid.NewGuid(), "Lists/Clients"), new SiteList(Guid.NewGuid(), "Lists/News")];

        Assert.Equal(0, await RunAsync([.. Arguments(), "--site", HubSite, "--list", "Hub:Lists/Clients=Client"]));

        Assert.Equal(["Client.cs", "Order.cs", "PortalContext.cs"], WrittenFiles());
        var context = await File.ReadAllTextAsync(Path.Combine(_folder, "PortalContext.cs"));
        Assert.Contains(".ToList(\"Lists/Orders\")\n            .InSiteRole(\"CustomerSite\");", context);
        Assert.Contains(".ToList(\"Lists/Clients\")\n            .InSiteRole(\"Hub\");", context);
        GeneratedAssembly.Compile(WrittenCode());
    }

    [Fact]
    public async Task A_Site_none_of_whose_Lists_is_named_has_every_visible_List_scaffolded_and_the_others_reported()
    {
        _reader.Sites["hub"] =
        [
            new SiteList(Guid.NewGuid(), "Lists/News"),
            new SiteList(Guid.NewGuid(), "Shared Documents") { IsDocumentLibrary = true },
            new SiteList(Guid.NewGuid(), "Lists/Secret") { Hidden = true },
            new SiteList(Guid.NewGuid(), "SitePages") { IsDocumentLibrary = true, IsSystem = true },
            new SiteList(Guid.NewGuid(), "Lists/Log") { IsSystem = true },
            new SiteList(Guid.NewGuid(), "Lists/Clients"),
        ];

        Assert.Equal(0, await RunAsync([.. Arguments(), "--site", HubSite]));

        // In the order of their URLs, whatever order SharePoint lists them in.
        Assert.Equal(["Lists/Orders", "Lists/Clients", "Lists/News"], _reader.Read.Select(r => r.List));
        Assert.Equal(["Clients.cs", "News.cs", "Order.cs", "PortalContext.cs"], WrittenFiles());
        Assert.Equal(
            [
                "warning: Site Role Hub: these document libraries are left out, since they cannot be scaffolded: Shared Documents.",
                "warning: Site Role Hub: these hidden and system Lists are left out: Lists/Log, Lists/Secret, SitePages. Name one to scaffold it too, unless it is a document library, e.g. with --list \"Hub:*\" --list \"Hub:Lists/Log\".",
            ],
            Lines(_error));
    }

    [Theory]
    [InlineData("hidden and system Lists")]
    [InlineData("Orders.Buyer is a field value")]
    [InlineData("Orders.Payer is a field value")]
    [InlineData("")]
    public async Task Following_the_advice_of_a_warning_loses_none_of_the_Lists_there_were_without_it(string about)
    {
        var secret = new SiteList(Guid.NewGuid(), "Lists/Secret") { Hidden = true };
        _reader.Sites["customer-1"] = [new SiteList(Guid.NewGuid(), "Lists/Orders"), secret, new SiteList(Guid.NewGuid(), "Lists/Clients")];
        _reader.Columns.Add(new ColumnSchema("Buyer", "Buyer", "Lookup") { LookupList = secret.Id });
        _reader.Columns.Add(new ColumnSchema("Payer", "Payer", "Lookup") { LookupList = secret.Id });
        Assert.Equal(0, await RunAsync(Without("--list")));
        Assert.Equal(["Clients.cs", "Orders.cs", "PortalContext.cs"], WrittenFiles());
        var advice = Lines(_error).Where(l => l.Contains(about))
            .SelectMany(l => Regex.Matches(l, "--list \"([^\"]+)\"")).SelectMany(m => new[] { "--list", m.Groups[1].Value }).ToList();
        Assert.NotEmpty(advice);

        _error.GetStringBuilder().Clear();
        Assert.Equal(0, await RunAsync([.. Without("--list"), "--force", .. advice]));

        Assert.Empty(Lines(_error));
        Assert.Equal(["Clients.cs", "Orders.cs", "PortalContext.cs", "Secret.cs"], WrittenFiles());
    }

    [Fact]
    public async Task Every_visible_List_can_be_asked_for_together_with_named_ones_which_may_name_their_Entity()
    {
        _reader.Sites["hub"] =
        [
            new SiteList(Guid.NewGuid(), "Lists/News"),
            new SiteList(Guid.NewGuid(), "Lists/Log") { IsSystem = true },
            new SiteList(Guid.NewGuid(), "Shared Documents") { IsDocumentLibrary = true },
            new SiteList(Guid.NewGuid(), "Lists/Secret") { Hidden = true },
            new SiteList(Guid.NewGuid(), "Lists/Clients"),
        ];

        Assert.Equal(0, await RunAsync([.. Arguments(), "--site", HubSite, "--list", "Hub:lists/news=Article", "--list", "Hub:*", "--list", "Hub:Lists/Secret"]));

        // By URL, however they were asked for.
        Assert.Equal(["Lists/Orders", "Lists/Clients", "Lists/News", "Lists/Secret"], _reader.Read.Select(r => r.List));
        Assert.Equal(["Article.cs", "Clients.cs", "Order.cs", "PortalContext.cs", "Secret.cs"], WrittenFiles());
        Assert.Equal(
            [
                "warning: Site Role Hub: these document libraries are left out, since they cannot be scaffolded: Shared Documents.",
                "warning: Site Role Hub: these hidden and system Lists are left out: Lists/Log. Name one to scaffold it too, unless it is a document library, e.g. with --list \"Hub:*\" --list \"Hub:Lists/Log\".",
            ],
            Lines(_error));
    }

    [Fact]
    public async Task With_one_Site_every_visible_List_is_asked_for_without_a_Site_Role_and_a_named_List_that_is_wrong_is_still_an_error()
    {
        Assert.NotEqual(0, await RunAsync([.. Without("--list"), "--list", "*", "--list", "Lists/Missing"]));
        Assert.Equal("error: List Lists/Missing on Site https://contoso.sharepoint.com/sites/customer-1 was not found, or you have no access to it.", Assert.Single(Lines(_error)));

        Assert.Equal(0, await RunAsync([.. Without("--list"), "--list", "*"]));
        Assert.Equal(["Orders.cs", "PortalContext.cs"], WrittenFiles());
    }

    [Fact]
    public async Task A_List_Context_of_several_Site_Roles_that_nobody_names_is_called_as_Entity_Framework_does_where_it_knows_no_name()
    {
        _reader.Sites["hub"] = [new SiteList(Guid.NewGuid(), "Lists/Clients")];

        Assert.Equal(0, await RunAsync([.. Without("--context"), "--site", HubSite]));

        Assert.Equal(["Clients.cs", "ModelContext.cs", "Order.cs"], WrittenFiles());
    }

    /// <summary>After what stays the same when the Site is another one: the model works for every Site that fills the Site Role.</summary>
    [Theory]
    [InlineData("Project", "ProjectContext")]
    [InlineData("customer site", "CustomerSiteContext")]
    [InlineData("2nd hub", "_2ndHubContext")]
    [InlineData("😀", "ModelContext")] // There is no name in it.
    [InlineData("List", "ModelContext")] // ListContext is the library's own.
    public async Task A_List_Context_that_nobody_names_is_called_after_its_Site_Role_and_not_after_the_Site(string siteRole, string name)
    {
        Assert.Equal(0, await RunAsync([.. Without("--context", "--site", "--list"), "--site", $"{siteRole}=https://contoso.sharepoint.com/sites/customer-1"]));

        Assert.Contains($"{name}.cs", WrittenFiles());
        Assert.NotNull(GeneratedAssembly.Compile(WrittenCode()).Type($"Contoso.Portal.{name}"));
        Assert.Contains($"services.AddListContext<{name}>()", _output.ToString());
    }

    [Fact]
    public async Task The_List_Context_binds_the_Sites_itself_so_there_is_nothing_to_add_to_the_configuration()
    {
        _reader.Sites["hub"] = [new SiteList(Guid.NewGuid(), "Lists/Clients")];

        Assert.Equal(0, await RunAsync([.. Arguments(), "--site", HubSite]));

        var context = await File.ReadAllTextAsync(Path.Combine(_folder, "PortalContext.cs"));
        Assert.Contains("options.BindSiteRole(\"CustomerSite\", new Uri(\"https://contoso.sharepoint.com/sites/customer-1\"));", context);
        Assert.Contains("options.BindSiteRole(\"Hub\", new Uri(\"https://contoso.sharepoint.com/sites/hub\"));", context);
        GeneratedAssembly.Compile(WrittenCode());
        Assert.Contains("services.AddListContext<PortalContext>()", _output.ToString());
        Assert.DoesNotContain("SiteRoles", _output.ToString());
        Assert.DoesNotContain("onfiguration", _output.ToString());
    }

    [Fact]
    public async Task Without_OnConfiguring_it_prints_the_configuration_that_binds_the_Site_Roles_and_keeps_the_Sites_URLs_out_of_the_code()
    {
        _reader.Sites["kunde æ"] = _reader.Sites["hub"] = [new SiteList(Guid.NewGuid(), "Lists/Clients")];

        Assert.Equal(0, await RunAsync([.. Arguments(), "--no-onconfiguring", "--site", HubSite, "--site", "Kunde \"A\"=https://contoso.sharepoint.com/sites/kunde æ"]));

        var printed = _output.ToString();
        var json = printed[printed.IndexOf("\"PortalContext\": {", StringComparison.Ordinal)..(printed.LastIndexOf('}') + 1)];
        using var section = JsonDocument.Parse($"{{{json}}}");
        Assert.Equal(
            [
                ("CustomerSite", "https://contoso.sharepoint.com/sites/customer-1"),
                ("Hub", "https://contoso.sharepoint.com/sites/hub"),
                ("Kunde \"A\"", "https://contoso.sharepoint.com/sites/kunde%20%C3%A6"),
            ],
            section.RootElement.GetProperty("PortalContext").GetProperty("SiteRoles").EnumerateObject().Select(r => (r.Name, r.Value.GetString()!)));
        Assert.Contains("AddListContext<PortalContext>(configuration.GetSection(\"PortalContext\"))", printed);
        Assert.All(WrittenCode(), file => Assert.DoesNotContain("contoso.sharepoint.com", file.Content));
    }

    [Theory]
    [InlineData("Lists/Secret")]
    [InlineData("lists/SECRET")]
    [InlineData("/Lists/Secret/")]
    [InlineData("Lists/%53ecret")]
    public async Task A_List_is_found_by_its_URL_in_any_casing_also_when_it_is_hidden(string url)
    {
        _reader.Sites["customer-1"] = [new SiteList(Guid.NewGuid(), "Lists/Secret") { Hidden = true }];

        Assert.Equal(0, await RunAsync([.. Without("--list"), "--list", url]));

        Assert.Equal(["PortalContext.cs", "Secret.cs"], WrittenFiles());
        Assert.Equal("", _error.ToString());
    }

    [Fact]
    public async Task Every_Site_and_List_that_cannot_be_scaffolded_is_named_and_no_file_is_written()
    {
        _reader.Sites["customer-1"] = [new SiteList(Guid.NewGuid(), "Lists/Orders"), new SiteList(Guid.NewGuid(), "Shared Documents") { IsDocumentLibrary = true }];
        _reader.Sites["empty"] = [new SiteList(Guid.NewGuid(), "SitePages") { IsDocumentLibrary = true }];

        var exitCode = await RunAsync(
            [
                .. Arguments(),
                "--list", "CustomerSite:Shared Documents",
                "--list", "CustomerSite:Lists/Missing",
                "--list", "CustomerSite:lists/orders=Again",
                "--site", "Gone=https://contoso.sharepoint.com/sites/gone",
                "--site", "Empty=https://contoso.sharepoint.com/sites/empty",
            ]);

        Assert.NotEqual(0, exitCode);
        Assert.Equal(
            [
                "error: List Shared Documents on Site https://contoso.sharepoint.com/sites/customer-1 is a document library, which cannot be scaffolded.",
                "error: List Lists/Missing on Site https://contoso.sharepoint.com/sites/customer-1 was not found, or you have no access to it.",
                "error: List Lists/Orders on Site https://contoso.sharepoint.com/sites/customer-1 is named by more than one --list.",
                "error: Site https://contoso.sharepoint.com/sites/gone was not found.",
                "error: Site https://contoso.sharepoint.com/sites/empty has no List to scaffold.",
            ],
            Lines(_error));
        Assert.Empty(_reader.Read);
        Assert.False(Directory.Exists(_folder));
    }

    [Fact]
    public async Task What_is_left_out_is_reported_as_a_warning()
    {
        _reader.Columns.Add(new ColumnSchema("Place", "Place", "Location"));

        Assert.Equal(0, await RunAsync(Arguments()));

        Assert.Contains("warning: Column 'Place'", _error.ToString());
    }

    [Theory]
    [InlineData("Home\nwarning: address")]
    [InlineData("Home\rwarning: address")]
    [InlineData("Home\r\nwarning: address")]
    [InlineData("Home\u2028warning: address")]
    public async Task A_warning_is_one_line_whatever_a_column_is_called(string displayName)
    {
        _reader.Columns.Add(new ColumnSchema("Place", displayName, "Location"));

        Assert.Equal(0, await RunAsync(Arguments()));

        Assert.StartsWith("warning: Column 'Place' ('Home warning: address') of List Lists/Orders", _error.ToString());
        Assert.EndsWith(Environment.NewLine, _error.ToString());
        Assert.DoesNotContain(_error.ToString()[..^Environment.NewLine.Length], c => c is '\r' or '\n' or '\u2028');
    }

    [Fact]
    public async Task A_List_with_Bearer_in_its_name_is_printed_whole()
    {
        var bonds = new SiteList(Guid.NewGuid(), "Lists/Bearer bonds");
        _reader.Sites["customer-1"] = [.. _reader.Sites["customer-1"], bonds];
        _reader.Columns.Add(new ColumnSchema("Bond", "Bond", "Lookup") { LookupList = bonds.Id });

        Assert.Equal(0, await RunAsync(Arguments()));

        Assert.Contains("its List, Lists/Bearer bonds in Site Role CustomerSite,", _error.ToString());
        Assert.Contains("--list \"CustomerSite:Lists/Bearer bonds\"", _error.ToString());
    }

    [Fact]
    public async Task A_lookup_to_a_List_that_was_not_named_is_reported_with_the_option_that_adds_it_and_then_is_a_navigation()
    {
        var customers = new SiteList(Guid.NewGuid(), "Lists/All customers");
        _reader.Sites["customer-1"] = [.. _reader.Sites["customer-1"], customers];
        _reader.Columns.Add(new ColumnSchema("Customer", "Customer", "Lookup") { LookupList = customers.Id });

        Assert.Equal(0, await RunAsync(Arguments()));

        const string option = "CustomerSite:Lists/All customers";
        Assert.Contains($"warning: Order.Customer is a field value and no navigation, since its List, {customers.Url} in Site Role CustomerSite, is not scaffolded: scaffold it too, with --list \"{option}\".", Lines(_error));

        _error.GetStringBuilder().Clear();
        Assert.Equal(0, await RunAsync([.. Arguments(), "--force", "--list", option]));

        Assert.Empty(Lines(_error));
        Assert.Equal("AllCustomers", GeneratedAssembly.Compile(WrittenCode()).Type("Contoso.Portal.Order").GetProperty("Customer")!.PropertyType.Name);
    }

    /// <summary>A shell reads some characters as its own, also between quotes, and the tool a <c>=</c>.</summary>
    [Theory]
    [InlineData("Lists/Support cases", "Lists/Support cases")]
    [InlineData("Lists/Løn", "Lists/Løn")]
    [InlineData("Lists/Budget $year", "Lists/Budget %24year")]
    [InlineData("Lists/A=B", "Lists/A%3DB")]
    [InlineData("Lists/“Best” offers", "Lists/%E2%80%9CBest%E2%80%9D offers")]
    [InlineData("Lists/100% `'&;!()[]{}", "Lists/100%25 %60%27%26%3B%21%28%29%5B%5D%7B%7D")]
    public async Task The_option_that_adds_a_List_works_as_it_is_printed_whatever_is_in_the_address(string list, string printed)
    {
        var asked = new SiteList(Guid.NewGuid(), list) { Hidden = true };
        _reader.Sites["customer-1"] = [.. _reader.Sites["customer-1"], asked];
        _reader.Columns.Add(new ColumnSchema("Year", "Year", "Lookup") { LookupList = asked.Id });
        Assert.Equal(0, await RunAsync(Arguments()));
        var option = Assert.Single(Regex.Matches(_error.ToString(), "is not scaffolded: scaffold it too, with --list \"([^\"]+)\"\\.")).Groups[1].Value;
        Assert.Equal($"CustomerSite:{printed}", option);

        _reader.Read.Clear();
        Assert.Equal(0, await RunAsync([.. Arguments(), "--force", "--list", option]));

        Assert.Equal(["Lists/Orders", list], _reader.Read.Select(r => r.List));
    }

    /// <summary>The address of the one is what the tool prints for the other, whose `=` or `%` is encoded.</summary>
    [Theory]
    [InlineData("Lists/A=B", "Lists/A%3DB")]
    [InlineData("Lists/A%3DB", "Lists/A=B")]
    [InlineData("Lists/A%3DB", "Lists/A%253DB")]
    public async Task The_option_that_adds_a_List_never_adds_another_whose_own_address_looks_encoded(string list, string other)
    {
        var asked = new SiteList(Guid.NewGuid(), list) { Hidden = true };
        _reader.Sites["customer-1"] = [.. _reader.Sites["customer-1"], new SiteList(Guid.NewGuid(), other) { Hidden = true }, asked];
        _reader.Columns.Add(new ColumnSchema("Year", "Year", "Lookup") { LookupList = asked.Id });
        Assert.Equal(0, await RunAsync(Arguments()));
        var option = Assert.Single(Regex.Matches(_error.ToString(), "is not scaffolded: scaffold it too, with --list \"([^\"]+)\"\\.")).Groups[1].Value;

        _reader.Read.Clear();
        Assert.Equal(0, await RunAsync([.. Arguments(), "--force", "--list", option]));

        Assert.Equal(["Lists/Orders", list], _reader.Read.Select(r => r.List));
    }

    [Fact]
    public async Task Lists_whose_columns_cannot_be_read_give_an_error_each_and_no_files()
    {
        _reader.Fails = new ScaffoldingException(["List Lists/Orders could not be read.", "List Lists/Clients could not be read."]);

        Assert.NotEqual(0, await RunAsync(Arguments()));

        Assert.Equal(["error: List Lists/Orders could not be read.", "error: List Lists/Clients could not be read."], Lines(_error));
        Assert.False(Directory.Exists(_folder));
    }

    [Theory]
    [InlineData("Request failed, Authorization: Bearer opaque-token-1234567", "opaque-token-1234567")] // 20 characters.
    [InlineData("Token eyJ0eXAiOiJKV1Qi.eyJhdWQiOiIwMDAw.c2lnbmF0dXJl was refused", "eyJ0eXAiOiJKV1Qi")]
    [InlineData("Token eyJ0eXAiOiJKV1Qi.eyJhdWQiOiIwMDAw.c2lnbmF0dXJl was refused", "c2lnbmF0dXJl")]
    public async Task A_token_in_an_unexpected_error_is_never_printed(string message, string secret)
    {
        _reader.Fails = new InvalidOperationException(message);

        Assert.NotEqual(0, await RunAsync(Arguments()));

        Assert.Contains("InvalidOperationException", _error.ToString());
        Assert.DoesNotContain(secret, _error.ToString() + _output);
        Assert.False(Directory.Exists(_folder));
    }

    // What MSAL 4.85.2 throws for each answer of the sign-in page, seen by giving it that answer without a sign-in.
    public static TheoryData<MsalException, string> FailedSignIns => new()
    {
        { new MsalClientException("authentication_canceled", "User canceled authentication. "), "an administrator" },
        { new MsalServiceException("access_denied", "AADSTS65004: User declined to consent to access the app."), "an administrator" },
        { new MsalServiceException("access_denied", "AADSTS90094: Admin consent is required."), "AADSTS90094" },
        { new MsalUiRequiredException("invalid_grant", "AADSTS65001: The user or administrator has not consented."), "AADSTS65001" },
        { new MsalServiceException("invalid_client", "AADSTS650057: Invalid resource."), "AllSites.Read" },
        { new MsalServiceException("invalid_client", "AADSTS7000218: The request body must contain 'client_secret'."), "http://localhost" },
        { new MsalServiceException("invalid_client", "AADSTS7000218: The request body must contain 'client_secret'."), "AADSTS7000218" },
    };

    [Theory]
    [MemberData(nameof(FailedSignIns), DisableDiscoveryEnumeration = true)]
    public async Task A_sign_in_in_the_browser_that_fails_gives_an_error_that_says_what_to_do_and_no_files(MsalException failure, string says)
    {
        _reader.Fails = failure;

        Assert.NotEqual(0, await RunAsync(Without("--certificate-thumbprint")));

        var error = Assert.Single(Errors());
        Assert.StartsWith("error: Signing in ", error);
        Assert.Contains(says, error);
        Assert.Contains("AllSites.Read", error);
        Assert.False(Directory.Exists(_folder));
    }

    [Fact]
    public async Task A_sign_in_that_fails_keeps_the_lines_of_its_error()
    {
        const string message = "AADSTS65001: No consent.\r\nTrace ID: 1\nTimestamp: 2";
        _reader.Fails = new MsalServiceException("invalid_grant", message);

        Assert.NotEqual(0, await RunAsync(Arguments()));

        Assert.Equal($"error: Signing in failed: {message}{Environment.NewLine}", _error.ToString());
    }

    [Fact]
    public async Task A_cancelled_sign_in_is_called_that()
    {
        _reader.Fails = new MsalClientException("authentication_canceled", "User canceled authentication. ");

        Assert.NotEqual(0, await RunAsync(Without("--certificate-thumbprint")));

        Assert.Contains("was cancelled", Assert.Single(Errors()));
    }

    [Fact]
    public async Task A_certificate_that_is_in_no_store_gives_an_error_that_says_where_it_was_looked_for()
    {
        var error = new StringWriter();

        Assert.NotEqual(0, await ScaffoldCommand.RunAsync(Arguments(), new StringWriter(), error, _ => null, SharePointSignIn.With));

        Assert.StartsWith(
            "error: No certificate with thumbprint ABCDEF and a private key is in the personal certificate store of CurrentUser",
            Assert.Single(Lines(error)));
    }

    [Fact]
    public async Task A_sign_in_with_a_certificate_that_fails_says_nothing_of_the_browser()
    {
        _reader.Fails = new MsalServiceException("invalid_client", "AADSTS700027: The certificate is not registered on the application.");

        Assert.NotEqual(0, await RunAsync(Arguments()));

        Assert.Equal(
            "error: Signing in failed: AADSTS700027: The certificate is not registered on the application.",
            Assert.Single(Errors()));
    }

    [Theory]
    [InlineData("--site")]
    [InlineData("--namespace")]
    [InlineData("--tenant-id")]
    [InlineData("--client-id")]
    public async Task A_missing_option_gives_an_error_naming_it_before_signing_in(string option)
    {
        Assert.NotEqual(0, await RunAsync(Without(option)));

        Assert.Contains(option, _error.ToString());
        Assert.Null(_signIn);
    }

    [Theory]
    [InlineData("--site", "https://contoso.sharepoint.com/sites/customer-1")]
    [InlineData("--site", "CustomerSite=sites/customer-1")]
    [InlineData("--site", "CustomerSite=http://contoso.sharepoint.com/sites/customer-1")]
    [InlineData("--site", "Customer:Site=https://contoso.sharepoint.com/sites/customer-1")]
    [InlineData("--list", "Hub:Lists/Orders")]
    [InlineData("--list", "CustomerSite:=Order")]
    [InlineData("--list", "CustomerSite:Lists/Orders=")]
    [InlineData("--list", "CustomerSite:*=Order")]
    public async Task A_value_that_cannot_be_used_gives_an_error_naming_its_option_before_signing_in(string option, string value)
    {
        Assert.NotEqual(0, await RunAsync([.. Without(option), option, value]));

        Assert.Contains(option, _error.ToString());
        Assert.Null(_signIn);
    }

    [Theory]
    [InlineData("Lists/Orders", "--list Lists/Orders")]
    [InlineData("*", "--list *")]
    [InlineData("customersite:Lists/Orders", "Site Role customersite")]
    public async Task A_List_names_its_Site_Role_when_there_are_several(string list, string says)
    {
        Assert.NotEqual(0, await RunAsync([.. Without("--list"), "--site", HubSite, "--list", list]));

        Assert.Contains(says, _error.ToString());
        Assert.Null(_signIn);
    }

    [Theory]
    [InlineData("CustomerSite")]
    [InlineData("customersite")]
    public async Task A_Site_Role_given_twice_is_refused(string role)
    {
        Assert.NotEqual(0, await RunAsync([.. Arguments(), "--site", $"{role}=https://contoso.sharepoint.com/sites/customer-2"]));

        Assert.Contains($"Site Role {role}", _error.ToString());
        Assert.Null(_signIn);
    }

    [Theory]
    [InlineData("--client-secret", "hunter2")]
    [InlineData("--client-secret=hunter2")]
    [InlineData("--client-secret:hunter2")]
    [InlineData("--client-secret hunter2")]
    [InlineData("--site:hunter2=x")]
    [InlineData("hunter2")]
    public async Task An_argument_it_does_not_know_is_refused_without_repeating_its_value(params string[] unknown)
    {
        Assert.NotEqual(0, await RunAsync([.. Arguments(), .. unknown]));

        Assert.DoesNotContain("hunter2", _error.ToString() + _output);
        Assert.Null(_signIn);
    }

    [Fact]
    public async Task An_existing_file_is_never_overwritten()
    {
        Directory.CreateDirectory(_folder);
        await File.WriteAllTextAsync(Path.Combine(_folder, "PortalContext.cs"), "mine");

        Assert.NotEqual(0, await RunAsync(Arguments()));

        Assert.Contains("PortalContext.cs", _error.ToString());
        Assert.Equal(["PortalContext.cs"], WrittenFiles());
        Assert.Equal("mine", await File.ReadAllTextAsync(Path.Combine(_folder, "PortalContext.cs")));
    }

    [Theory]
    [InlineData("--help")]
    [InlineData("scaffold", "--help")]
    public async Task Help_lists_the_options(params string[] arguments)
    {
        Assert.Equal(0, await RunAsync(arguments));

        Assert.Contains("--certificate-thumbprint", _output.ToString());
        Assert.Contains("--no-onconfiguring", _output.ToString());
    }

    [Fact]
    public async Task Help_says_what_the_app_registration_needs_for_signing_in_in_the_browser()
    {
        Assert.Equal(0, await RunAsync(["--help"]));

        Assert.Contains("http://localhost", _output.ToString());
        Assert.Contains("AllSites.Read", _output.ToString());
        Assert.Contains(BrowserSignIn.RegisterAppCommand("contoso.onmicrosoft.com"), _output.ToString());
    }

    /// <summary>As NuGet has it, so that it can be put in a tool manifest: without the commit that the assembly was built from.</summary>
    [Theory]
    [InlineData("--version")]
    [InlineData("scaffold", "--version")]
    public async Task Version_prints_the_version_and_nothing_else(params string[] arguments)
    {
        Assert.Equal(0, await RunAsync(arguments));

        var version = Assert.Single(Lines(_output));
        Assert.Matches(@"^\d+\.\d+\.\d+(-[0-9A-Za-z.-]+)?$", version);
        Assert.StartsWith(typeof(ScaffoldCommand).Assembly.GetName().Version!.ToString(3), version);
        Assert.Equal("", _error.ToString());
    }

    /// <summary>What was typed is not repeated: it may be a secret, as any other argument may.</summary>
    [Theory]
    [InlineData("hunter2")]
    [InlineData("hunter2", "scaffold")]
    [InlineData("Scaffold", "--context", "hunter2")]
    [InlineData("--site", "Sales=https://contoso.sharepoint.com/sites/hunter2")]
    public async Task A_command_that_the_tool_does_not_know_is_an_error_that_says_which_there_is(params string[] arguments)
    {
        Assert.Equal(1, await RunAsync(arguments));

        Assert.Equal($"error: The only command is scaffold, as in dotnet listcontext scaffold. Pass --help to see its options.{Environment.NewLine}", _error.ToString());
        Assert.Equal("", _output.ToString());
    }

    [Fact]
    public async Task No_command_at_all_prints_the_help_as_an_error()
    {
        Assert.Equal(1, await RunAsync([]));

        Assert.Contains("Usage: dotnet listcontext scaffold", _error.ToString());
        Assert.Equal("", _output.ToString());
    }

    private Task<int> RunAsync(string[] arguments) =>
        ScaffoldCommand.RunAsync(arguments, _output, _error, name => _variables.GetValueOrDefault(name), signIn =>
        {
            _signIn = signIn;
            return new Scaffolder(_reader);
        });

    private IEnumerable<string> Errors() =>
        _error.ToString().Split(Environment.NewLine).Where(line => line.StartsWith("error: ", StringComparison.Ordinal));

    private string[] Arguments() =>
    [
        "scaffold",
        "--site", "CustomerSite=https://contoso.sharepoint.com/sites/customer-1",
        "--list", "CustomerSite:Lists/Orders=Order",
        "--context", "PortalContext",
        "--namespace", "Contoso.Portal",
        "--output", _folder,
        "--tenant-id", "contoso.onmicrosoft.com",
        "--client-id", "11111111-2222-3333-4444-555555555555",
        "--certificate-thumbprint", "ABCDEF",
    ];

    private string[] Without(params string[] options)
    {
        var arguments = Arguments().ToList();
        foreach (var option in options)
        {
            arguments.RemoveRange(arguments.IndexOf(option), 2);
        }

        return [.. arguments];
    }

    /// <summary>A <c>--site</c> for each URL, in a Site Role of its own.</summary>
    private static IEnumerable<string> SiteOptions(string[] urls) => urls.SelectMany((url, i) => new[] { "--site", $"Site{i}={url}" });

    private const string HubSite = "Hub=https://contoso.sharepoint.com/sites/hub";

    private static string[] Lines(StringWriter writer) => writer.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);

    private IEnumerable<ScaffoldedFile> WrittenCode() => WrittenFiles().Select(f => new ScaffoldedFile(f, File.ReadAllText(Path.Combine(_folder, f))));

    private IEnumerable<string> WrittenFiles() => Directory.GetFiles(_folder).Select(f => Path.GetFileName(f)).Order(StringComparer.Ordinal);

    private sealed class StubReader : ISchemaReader
    {
        public List<ColumnSchema> Columns { get; } = [new ColumnSchema("Title", "Title", "Text")];

        /// <summary>What reading columns fails with.</summary>
        public Exception? Fails { get; set; }

        /// <summary>Runs when columns are read.</summary>
        public Action Reading { get; set; } = () => { };

        /// <summary>The Lists of each Site that exists, by the last part of its URL.</summary>
        public Dictionary<string, IReadOnlyList<SiteList>> Sites { get; } = new() { ["customer-1"] = [new SiteList(Guid.NewGuid(), "Lists/Orders")] };

        /// <summary>The Lists whose columns were read.</summary>
        public List<(Uri Site, string List)> Read { get; } = [];

        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken) =>
            Sites.TryGetValue(Uri.UnescapeDataString(site.Segments[^1]), out var lists)
                ? Task.FromResult(lists)
                : Task.FromException<IReadOnlyList<SiteList>>(new ScaffoldingException($"Site {site} was not found."));

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken)
        {
            Reading();
            Read.AddRange(lists.Select(l => (site, l.Url)));
            return Fails is null
                ? Task.FromResult<IReadOnlyList<ListSchema>>(lists.Select(l => new ListSchema(l.Id, l.Url, Columns)).ToList())
                : Task.FromException<IReadOnlyList<ListSchema>>(Fails);
        }
    }
}
