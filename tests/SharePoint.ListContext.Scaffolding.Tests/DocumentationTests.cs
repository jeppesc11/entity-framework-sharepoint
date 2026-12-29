using System.Collections.Concurrent;
using System.Diagnostics;
using System.Net;
using System.Reflection;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using OpenTelemetry;
using OpenTelemetry.Trace;
using PnP.Core;
using PnP.Core.Auth;
using PnP.Core.Auth.Services.Builder.Configuration;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using PnP.Core.Services.Builder.Configuration;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;
using SharePoint.Lists.Tool;
using IClientApplicationBase = Microsoft.Identity.Client.IClientApplicationBase;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The samples of the README and of the guides in <c>docs</c>: their commands are run over a stubbed SharePoint, and their C# compiled
/// together with the files that gives and run over a fake one, so none of it can drift from the code.
/// </summary>
public sealed partial class DocumentationTests : IDisposable
{
    private const string ClientId = "00000000-0000-0000-0000-000000000000";

    private static readonly IReadOnlyList<string> Documents = [Guides.Readme, .. Guides.All];

    /// <summary>The documents of what else is in the repository.</summary>
    private static readonly IReadOnlyList<string> OtherDocuments =
    [
        "CONTRIBUTING.md",
        "SECURITY.md",
        $"{Guides.Playground}/README.md",
        "tests/SharePoint.ListContext.Benchmarks/README.md",
        "tests/SharePoint.ListContext.IntegrationTests/README.md",
        "tests/SharePoint.ListContext.IntegrationTests/DevProxy/README.md",
    ];

    /// <summary>The guide's class for Sites whose Lists are called something else.</summary>
    private const string ImportedContext = "Contoso.Sales.ImportedSalesContext";

    private static readonly Uri ImportedSite = new("https://contoso.sharepoint.com/sites/sales-imported");

    /// <summary>What an application has in its tests of the guide's <c>OrderEditor</c>.</summary>
    private const string TestsOfAnApplication = """
        using SharePoint.Lists;

        namespace Contoso.Sales.Tests;

        public sealed class ContextThatEnds(Exception? error) : SalesContext(new ListContextOptions())
        {
            public override Task<int> SaveChangesAsync(CancellationToken cancellationToken = default) =>
                error is null ? Task.FromResult(1) : Task.FromException<int>(error);
        }

        public sealed class ContextsThatEnd(Exception? error) : IListContextFactory<SalesContext>
        {
            public SalesContext Create(Action<ListContextOptions>? bindSiteRoles = null) => new ContextThatEnds(error);
        }

        public static class OrderEditorTests
        {
            private static readonly Uri Site = new("https://contoso.sharepoint.com/sites/sales-denmark");

            public static Task<bool> SaveAsync(string end) =>
                new OrderEditor(new ContextsThatEnd(ErrorOf(end))).SaveAsync(new OrderForm(5, 1, "Closed", null));

            private static Exception? ErrorOf(string end) => end switch
            {
                "changed by somebody else" => Refused(new SharePointError(412, null, "The version is another.")),
                "deleted" => Refused(new SharePointError(404, "-2130575338", "Item does not exist.")),
                "throttled" => new SaveChangesException([Change(ChangeOutcome.NotSent)], new ThrottledException(TimeSpan.FromSeconds(30))),
                "with a stage that is not there" => new InvalidChangeException(new Order { Id = 5 }, nameof(Order.Stage), "No such stage."),
                "over the threshold" => new ListViewThresholdException("Lists/Orders", Site),
                _ => null,
            };

            private static SaveChangesException Refused(SharePointError error) => new([Change(ChangeOutcome.Failed, error)]);

            private static ChangeResult Change(ChangeOutcome outcome, SharePointError? error = null) =>
                new(new Order { Id = 5 }, ChangeKind.Update, "Lists/Orders", Site, outcome, error);
        }
        """;

    private readonly string _folder = Directory.CreateTempSubdirectory("listcontext-").FullName;

    static DocumentationTests() => Environment.SetEnvironmentVariable(Guides.ClientIdVariable, ClientId);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    [Fact]
    public async Task Every_command_that_scaffolds_works_as_it_stands()
    {
        var commands = Documents.SelectMany(Guides.Commands).ToList();

        Assert.NotEmpty(commands);
        foreach (var command in commands)
        {
            Assert.NotEmpty((await ScaffoldAsync(command)).Files);
        }
    }

    /// <summary>The Sites and the mapping in SalesContext.cs, and Order.cs.</summary>
    [Fact]
    public async Task What_the_guides_show_of_the_generated_files_is_what_the_command_gives()
    {
        var (files, _) = await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First());

        Assert.Equal(3, Guides.SamplesUsing(Guides.Scaffolding).Count(s => GuideSamples.IsGenerated(s, files)));
    }

    [Fact]
    public async Task The_command_of_the_Playground_gives_the_model_it_has()
    {
        var command = Assert.Single(Guides.Samples($"{Guides.Playground}/README.md", "sh"), s => s.Contains(" scaffold ", StringComparison.Ordinal));

        var (files, _) = await ScaffoldAsync(command);

        Assert.Equal(5, files.Count);
        Assert.All(files, file => Assert.Equal(file.Content.ReplaceLineEndings("\n"), Guides.Text($"{Guides.Playground}/Model/{file.Name}")));
    }

    [Fact]
    public async Task The_configuration_the_guides_show_is_what_the_tool_prints_when_it_leaves_the_Sites_out()
    {
        var (_, printed) = await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First(), "--no-onconfiguring");

        var section = Section().Match(Assert.Single(Guides.All.SelectMany(g => Guides.Samples(g, "json")), s => s.Contains("SiteRoles"))).Value;
        Assert.Contains(string.Join('\n', section.Split('\n').Select(line => line[2..])), printed);
    }

    [Theory]
    [InlineData(Guides.Readme)]
    [InlineData(Guides.Scaffolding)]
    public async Task Every_CSharp_sample_compiles_with_the_generated_files_and_runs(string model)
    {
        var samples = await CompiledAsync(model);
        await using var services = Services(samples.Assembly, out var factory, out _);
        foreach (var statements in samples.Statements)
        {
            await samples.RunAsync(statements, factory);
        }
    }

    /// <summary>Its first sample is what a page does with the List Context that is injected, and the other one is what the application registers.</summary>
    [Fact]
    public async Task The_code_of_the_README_builds_in_a_new_web_application_with_its_own_packages_and_using_lines()
    {
        var readme = Guides.Text(Guides.Readme);
        var files = (await ScaffoldAsync(Guides.Commands(Guides.Readme).Single())).Files;

        Build(Guides.PackagesIn(readme), Guides.UsingsWith(Guides.Readme));

        // Each of them is needed, and missed if it is not there.
        Assert.All(Guides.PackagesIn(readme), package => Assert.Throws<InvalidOperationException>(() => Build(Guides.PackagesIn(readme).Except([package]), Guides.UsingsWith(Guides.Readme))));
        Assert.All(Guides.UsingsWith(Guides.Readme), line => Assert.Throws<InvalidOperationException>(() => Build(Guides.PackagesIn(readme), Guides.UsingsWith(Guides.Readme).Except([line]))));

        void Build(IEnumerable<string> packages, IEnumerable<string> usings)
        {
            var samples = Guides.Samples(Guides.Readme, "csharp").Select(sample => Guides.Parts(sample).Code).ToList();
            NewApplication.Web(packages).Build(files, $$"""
                {{string.Join('\n', usings)}}

                var builder = WebApplication.CreateBuilder(args);
                {{samples.Single(IsRegistration)}}
                var app = builder.Build();
                app.MapGet("/", async (SalesContext context) =>
                {
                {{samples.Single(sample => !IsRegistration(sample))}}
                });
                app.Run();
                """);
        }

        static bool IsRegistration(string sample) => sample.Contains("builder.", StringComparison.Ordinal);
    }

    [Fact]
    public async Task The_program_in_the_guide_to_signing_in_builds_in_a_new_console_application_after_the_commands_of_the_README_and_the_guide()
    {
        const string Hosting = "Microsoft.Extensions.Hosting";
        var guide = Guides.Text(Guides.SigningIn);
        var program = Guides.Samples(Guides.SigningIn, "csharp").Single(sample => sample.Contains(GuideSamples.CreatesContext, StringComparison.Ordinal));
        string[] packages = [.. Guides.PackagesIn(Guides.Text(Guides.Readme)), .. Guides.PackagesIn(guide[..guide.IndexOf(program, StringComparison.Ordinal)])];
        var files = (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files;

        NewApplication.Console(packages).Build(files, program);

        var missing = Assert.Throws<InvalidOperationException>(() => NewApplication.Console(packages.Except([Hosting])).Build(files, program));

        // The namespace is there on .NET 11, which has the package of its abstractions with it, but what creates a host is not.
        Assert.Contains(
            Environment.Version.Major < 11 ? "'Hosting' does not exist in the namespace 'Microsoft.Extensions'" : "The name 'Host' does not exist in the current context", missing.Message);
    }

    /// <summary>It is for choosing the library, and for getting started with it. The guides have the rest.</summary>
    [Fact]
    public void The_README_has_at_most_90_lines_and_none_longer_than_180_characters()
    {
        var lines = Guides.Text(Guides.Readme).TrimEnd('\n').Split('\n');

        Assert.True(lines.Length <= 90, $"{Guides.Readme} has {lines.Length} lines. What you add takes the place of something else, or goes in a guide.");
        Assert.All(lines, line => Assert.InRange(line.Length, 0, 180));
    }

    /// <summary>Whoever chooses the library reads it first, so it stays half a page.</summary>
    [Fact]
    public void What_you_can_count_on_is_said_in_at_most_30_lines_that_the_README_leads_to()
    {
        var lines = Guides.Text(Guides.Maintenance).TrimEnd('\n').Split('\n');

        Assert.InRange(lines.Length, 1, 30);
        Assert.Contains($"]({Guides.Maintenance})", Guides.Text(Guides.Readme));
    }

    [Theory]
    [InlineData(Guides.Readme)]
    [InlineData(Guides.Maintenance)]
    [InlineData(Guides.Compatibility)]
    public void The_versions_of_dotnet_that_are_named_are_those_that_the_library_is_built_for(string document)
    {
        var project = XDocument.Load(Path.Combine(Guides.Repository, "src", "SharePoint.ListContext", "SharePoint.ListContext.csproj"));
        var builtFor = project.Descendants("TargetFrameworks").Single().Value.Split(';').Select(framework => framework.Replace("net", ".NET ").Replace(".0", ""));

        var named = DotnetVersion().Matches(Guides.Prose(document)).Select(m => m.Value).Distinct();

        Assert.Equal(builtFor.Order(StringComparer.Ordinal), named.Order(StringComparer.Ordinal));
    }

    /// <summary>Each of these is in a file of the build, and changes there.</summary>
    [Fact]
    public void The_guide_to_what_it_works_with_names_the_versions_and_the_machines_that_the_build_has()
    {
        var (guide, build) = (Guides.Prose(Guides.Compatibility), Guides.Text(".github/workflows/build.yml"));
        var lowest = ValueIn("Directory.Build.props", "PnPCoreVersion");
        var oldest = ValueIn("src/SharePoint.ListContext/SharePoint.ListContext.csproj", "TargetFrameworks").Split(';')[0]["net".Length..];

        Assert.Contains($"| PnP.Core | {lowest} and newer |", guide);
        Assert.Contains($"built and tested with {lowest}, and tried on a tenant with {ValueIn("Directory.Build.props", "PnPCoreVersionOnTenant")}", guide);
        Assert.Contains($"| {oldest} and newer |", guide);
        Assert.Contains($"[{oldest} or newer]({Guides.Compatibility})", Guides.Text(Guides.Readme));
        Assert.Contains($"container: mcr.microsoft.com/dotnet/sdk:{oldest}\n", build);
        Assert.Contains("| Windows, Linux and macOS |", guide);
        Assert.All(["windows-latest", "ubuntu-latest", "macos-latest"], machine => Assert.Contains(machine, build));
        var onTenant = ValueIn("tests/SharePoint.ListContext.IntegrationTests/SharePoint.ListContext.IntegrationTests.csproj", "TargetFramework")["net".Length..^".0".Length];
        Assert.Contains($"Those on a tenant run on .NET {onTenant} |", guide);

        static string ValueIn(string project, string name) => XDocument.Load(Path.Combine(Guides.Repository, project)).Descendants(name).Single().Value;
    }

    /// <summary>Whoever takes a release reads there which versions of .NET it has. So the guide names the version that is released next, and the README none, or they are wrong on that day.</summary>
    [Fact]
    public void What_you_can_count_on_says_that_dotnet_8_is_in_the_next_release_and_the_README_names_no_version_of_the_library()
    {
        var next = Version.Parse(XDocument.Load(Path.Combine(Guides.Repository, "src", "Directory.Build.props")).Descendants("VersionPrefix").Single().Value);

        Assert.Contains($".NET 8 in {next.ToString(2)} too", Guides.Prose(Guides.Maintenance), StringComparison.Ordinal);
        Assert.DoesNotMatch(@"\b0\.\d", Guides.Prose(Guides.Readme));
    }

    /// <summary>
    /// Whoever knows Entity Framework leaves the <c>Update</c> out, and no error follows. So it is said before anybody has read, or copied, more than the first sample.
    /// </summary>
    [Fact]
    public void The_README_says_no_later_than_in_its_first_sample_that_a_change_without_an_Update_is_lost()
    {
        var (readme, sample) = (Guides.Text(Guides.Readme), Guides.Samples(Guides.Readme, "csharp").First());

        var read = readme[..(readme.IndexOf(sample, StringComparison.Ordinal) + sample.Length)];

        Assert.Contains("an item that you changed is saved only if you call `Update` for it", read);
        Assert.Contains("No error tells you if you forget", read);
    }

    /// <summary>
    /// What somebody has to know before they use a sample of the README: whether the library is for them at all, what its command does not run without, and where its
    /// sign-in works. It stands right before that sample, and stays there when the README has to be made shorter.
    /// </summary>
    [Theory]
    [InlineData("var orders =", "people work with it there", "A database is better if")]
    [InlineData("dotnet listcontext scaffold", $"`{Guides.ClientIdVariable}`", "an administrator may have to consent", "`Sales` is what the model calls the Site")]
    [InlineData("AddPnPCore", "is for your own machine", "On a server", "for a console application", "(docs/sign-in.md#with-a-certificate)")]
    public void The_README_says_right_before_a_sample_what_to_know_first(string sample, params string[] said)
    {
        var before = Guides.Before(Guides.Readme, sample);

        Assert.All(said, words => Assert.Contains(words, before));
    }

    /// <summary>
    /// Unless it is told otherwise, PnP.Core gives every application the same name towards SharePoint, and up to 1.19 it sends usage data to its makers.
    /// </summary>
    [Fact]
    public async Task Every_application_registered_as_the_README_or_a_guide_says_sends_no_usage_data_and_has_a_name_of_its_own()
    {
        var registrations = Documents.SelectMany(document => Guides.Samples(document, "csharp"))
            .Where(sample => sample.Contains("AddPnPCore(", StringComparison.Ordinal))
            .Select(RegistrationOfPnPCore)
            .ToList();
        var samples = GuideSamples.Compile(Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [.. registrations, Guides.SignInByHost]);
        await using var sales = Services(samples.Assembly, out var factory, out _);

        Assert.Equal(6, samples.Statements.Count);
        foreach (var statements in samples.Statements)
        {
            var application = ApplicationWithCertificateFiles();
            await samples.RunAsync(statements, factory, application);

            using var host = application.Build();
            Assert.True(!PnPCoreCanSendUsageData || host.Services.GetRequiredService<IOptions<PnPGlobalSettingsOptions>>().Value.DisableTelemetry);
            Assert.Equal("NONISV|Contoso|Sales/1.0", host.Services.GetRequiredService<SharePointRestClient>().Client.DefaultRequestHeaders.UserAgent.ToString());
        }

        // What a sample tells PnP.Core, without the rest of its program, which looks for a certificate in the store.
        static string RegistrationOfPnPCore(string sample)
        {
            var (usings, code) = Guides.Parts(sample);
            var from = code.IndexOf("builder.Services.AddPnPCore(options =>\n{", StringComparison.Ordinal);
            Assert.True(from >= 0, sample);
            return $$"""
                {{string.Join('\n', usings)}}
                var settings = builder.Configuration.GetSection("SignIn");
                var signIn = new PnP.Core.Auth.ExternalAuthenticationProvider((site, scopes) => Task.FromResult("a token"));
                {{code[from..(code.IndexOf("\n});", from, StringComparison.Ordinal) + "\n});".Length)]}}
                """.ReplaceLineEndings("\n");
        }
    }

    [Fact]
    public async Task The_sample_that_reads_its_certificate_from_files_signs_in_with_that_one_and_its_private_key()
    {
        var samples = await CompiledAsync(Guides.Scaffolding);
        await using var sales = Services(samples.Assembly, out var factory, out _);
        var application = ApplicationWithCertificateFiles();

        await samples.RunAsync(samples.StatementsWith("DefaultAuthenticationProvider = new X509CertificateAuthenticationProvider(settings[\"ClientId\"], settings[\"TenantId\"], certificate)"), factory, application);

        using var host = application.Build();
        var signIn = Assert.IsType<X509CertificateAuthenticationProvider>(host.Services.GetRequiredService<IOptions<PnPCoreOptions>>().Value.DefaultAuthenticationProvider);
        Assert.Equal((ClientId, "contoso.onmicrosoft.com"), (signIn.ClientId, signIn.TenantId));
        Assert.Equal("CN=Contoso.Sales", signIn.Certificate.Subject);
        Assert.True(signIn.Certificate.HasPrivateKey);
    }

    /// <summary>Where a provider goes is asked of MSAL, which PnP.Core signs in with: nothing is sent.</summary>
    [Fact]
    public async Task The_sample_for_another_cloud_signs_in_at_the_address_that_it_gives_and_the_one_without_an_address_in_the_worldwide_cloud()
    {
        var samples = await CompiledAsync(Guides.Scaffolding);
        await using var sales = Services(samples.Assembly, out var factory, out _);

        Assert.Equal("https://login.microsoftonline.us/contoso.onmicrosoft.com/", await AddressInAsync("AuthorityUri = "));
        Assert.Equal(
            "https://login.microsoftonline.com/contoso.onmicrosoft.com/",
            await AddressInAsync("DefaultAuthenticationProvider = new X509CertificateAuthenticationProvider(settings[\"ClientId\"], settings[\"TenantId\"], certificate)"));

        async Task<string> AddressInAsync(string words)
        {
            var application = ApplicationWithCertificateFiles();
            await samples.RunAsync(samples.StatementsWith(words), factory, application);
            using var host = application.Build();
            return AddressOf(host.Services.GetRequiredService<IOptions<PnPCoreOptions>>().Value.DefaultAuthenticationProvider);
        }
    }

    [Theory]
    [InlineData("https://login.microsoftonline.us")]
    [InlineData("https://login.partner.microsoftonline.cn")]
    public void The_options_that_the_guide_names_for_another_cloud_take_the_addresses_that_it_gives(string address)
    {
        var guide = Guides.Text(Guides.SigningIn);
        Assert.Contains($"`{address}`", guide);
        Assert.Contains($"`{nameof(PnPCoreAuthenticationInteractiveOptions)}`", guide);
        Assert.Contains($"`{nameof(PnPCoreAuthenticationOnBehalfOfOptions)}`", guide);
        using var key = RSA.Create(2048);
        using var certificate = new CertificateRequest("CN=Contoso.Sales", key, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1)
            .CreateSelfSigned(DateTimeOffset.UtcNow, DateTimeOffset.UtcNow.AddDays(1));
        var (tenant, authority) = ("contoso.onmicrosoft.com", new Uri(address));

        Assert.All(
            [
                new InteractiveAuthenticationProvider(
                    ClientId, tenant, new PnPCoreAuthenticationInteractiveOptions { AuthorityUri = authority, RedirectUri = new Uri("http://localhost") }),
                new OnBehalfOfAuthenticationProvider(
                    ClientId, tenant, new PnPCoreAuthenticationOnBehalfOfOptions { AuthorityUri = authority, Certificate = certificate }, () => "a token"),
            ],
            (IAuthenticationProvider signIn) => Assert.Equal($"{address}/{tenant}/", AddressOf(signIn)));
    }

    /// <summary>PnP.Core does not tell where a provider signs in, but the application that it holds of MSAL's does.</summary>
    private static string AddressOf(IAuthenticationProvider signIn) =>
        signIn.GetType().GetFields(BindingFlags.Instance | BindingFlags.NonPublic)
            .Select(field => field.GetValue(signIn))
            .OfType<IClientApplicationBase>()
            .Single()
            .Authority;

    [Fact]
    public async Task The_error_of_the_tool_about_another_cloud_leads_to_the_part_of_the_guide_about_it()
    {
        using var error = new StringWriter();
        string[] command = ["scaffold", "--site", "Sales=https://contoso.sharepoint.us/sites/sales", "--namespace", "Contoso.Sales"];

        Assert.Equal(1, await ScaffoldCommand.RunAsync(command, TextWriter.Null, error, _ => null, _ => throw new InvalidOperationException("It signs in.")));

        var parts = error.ToString().TrimEnd().Split(' ')[^1].Split("/blob/main/")[1].Split('#');
        Assert.Equal((Guides.SigningIn, "in-another-cloud"), (parts[0], parts[1]));
        Assert.Contains(parts[1], Anchors(parts[0]));
    }

    /// <summary>
    /// The tool only reads, so its command asks for no more, and the README's first example saves. An application with a certificate gets no Site of the tenant until it is
    /// given it.
    /// </summary>
    [Fact]
    public void The_guide_to_signing_in_leads_an_application_to_the_permission_that_it_needs_and_to_no_more()
    {
        var guide = Guides.Text(Guides.SigningIn);
        var commands = Guides.Samples(Guides.SigningIn, "powershell").Select(Guides.OnOneLine).ToList();

        Assert.Contains("`AllSites.Write`", Guides.Before(Guides.SigningIn, "Register-PnPEntraIDAppForInteractiveLogin"));
        Assert.Contains("`AllSites.Write`", Assert.Single(guide.Split("\n\n"), part => part.StartsWith("1. Under **App registrations**", StringComparison.Ordinal)));
        Assert.EndsWith(" -SharePointApplicationPermissions Sites.Selected", Assert.Single(commands, command => command.StartsWith("Register-PnPEntraIDApp ", StringComparison.Ordinal)));
        Assert.Contains("`Sites.FullControl.All`", Guides.Before(Guides.SigningIn, "Grant-PnPEntraIDAppSitePermission"));
        Assert.DoesNotContain(commands, command => command.Contains("Sites.ReadWrite.All", StringComparison.Ordinal));
    }

    /// <summary>Whoever asks an administrator for an app registration needs the table of permissions, and few of them more than one tenant or another cloud.</summary>
    [Fact]
    public void The_guide_to_signing_in_has_what_everybody_needs_before_what_few_do() =>
        Assert.Equal(
            ["in-the-browser", "with-a-certificate", "which-permission", "more-settings"],
            Anchors(Guides.SigningIn).Where(anchor => anchor is not ("signing-in" or "a-certificate-from-somewhere-else")).Take(4));

    /// <summary>The guide to signing in warns against such an app registration. The Playground's cannot do with less, since it makes Sites.</summary>
    [Fact]
    public void The_Playground_says_that_its_app_registration_asks_for_more_than_the_library_needs() =>
        Assert.Contains("asks for full control of every Site", Guides.Text($"{Guides.Playground}/README.md"), StringComparison.Ordinal);

    /// <summary>The Playground is no part of the solution's tests, so this goes by its text.</summary>
    [Fact]
    public void The_Playground_has_a_name_of_its_own_and_sends_no_usage_data()
    {
        var program = File.ReadAllText(Path.Combine(Guides.Repository, Guides.Playground, "Program.cs"));

        Assert.Contains("options.HttpRequests.UserAgent = \"NONISV|SharePoint.ListContext|Playground/1.0\";", program);
        Assert.Contains("options.DisableTelemetry = true;", program);
    }

    /// <summary>It sends them with Application Insights, which it does not have any more from 1.20 on.</summary>
    private static bool PnPCoreCanSendUsageData => typeof(PnPContext).Assembly.GetReferencedAssemblies().Any(assembly => assembly.Name == "Microsoft.ApplicationInsights");

    /// <summary>The version that sends none is the one that makes the setting obsolete.</summary>
    [Fact]
    public void The_guide_to_signing_in_says_from_which_version_on_PnP_Core_sends_no_usage_data()
    {
        var setting = typeof(PnPGlobalSettingsOptions).GetProperty("DisableTelemetry");

        Assert.Equal(PnPCoreCanSendUsageData, setting is not null && setting.GetCustomAttribute<ObsoleteAttribute>() is null);
        Assert.Contains("From PnP.Core 1.20 on it does nothing", Guides.Prose(Guides.SigningIn), StringComparison.Ordinal);
    }

    [Fact]
    public async Task The_Query_Plan_the_guides_show_is_the_one_its_query_gives()
    {
        var printed = await PrintedByAsync("ToQueryPlanAsync");

        var plan = Assert.Single(Guides.All.SelectMany(g => Guides.Samples(g, "text")), s => s.StartsWith("1. ", StringComparison.Ordinal));
        Assert.Contains(plan, printed);

        // The table after it says where each part of the query is.
        var elements = Quoted().Matches(Guides.Prose(Guides.Querying)).Select(word => word.Groups[1].Value).Where(word => word.StartsWith('<') && word.EndsWith('>')).ToList();
        Assert.Equal(["<Where>", "<Joins>", "<ProjectedFields>", "<ViewFields>", "<OrderBy>", "<RowLimit>"], elements);
        Assert.All(elements, element => Assert.Contains(element.TrimEnd('>'), plan));
    }

    /// <summary>The guide leads to the plan, and so do the log and CONTRIBUTING.md, so its words have to be explained somewhere: each kind of step, and what SharePoint joins in one.</summary>
    [Fact]
    public void The_guide_to_querying_explains_each_word_of_a_Query_Plan()
    {
        var explained = Explained().Matches(Guides.Prose(Guides.Querying)).Select(word => word.Groups[1].Value.Replace(" ", "", StringComparison.Ordinal).Replace("-", "", StringComparison.Ordinal));

        Assert.Equal(
            Enum.GetNames<QueryPlanStepKind>().Except([nameof(QueryPlanStepKind.Query)]).Append("ServerJoin").Order(StringComparer.OrdinalIgnoreCase),
            explained.Order(StringComparer.OrdinalIgnoreCase),
            StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task The_warning_the_guide_shows_of_an_order_is_what_the_first_query_of_the_README_gives_once_the_List_is_half_as_large_as_it_may_be()
    {
        var samples = GuideSamples.Compile(
            Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [$"{GuideSamples.FirstQueryOfTheReadme}.ToListAsync();"]);
        await using var services = Services(samples.Assembly, out var factory, out var orders);
        orders.ItemCount = 2_501;

        await samples.RunAsync(samples.Statements.Single(), factory);

        Assert.Equal(
            Assert.Single(Guides.Samples(Guides.Querying, "text"), sample => sample.Contains(" is ordered by ", StringComparison.Ordinal)),
            Assert.Single(Logged(services), entry => entry.Level == LogLevel.Warning).Message);
    }

    /// <summary>
    /// Queries past the limits that the guide to querying says are refused, by words of their rows in its table. The model of the guides cannot pass those of <see cref="LimitsPastTheModel"/>.
    /// </summary>
    private static readonly IReadOnlyDictionary<string, string> PastTheLimits = new Dictionary<string, string>
    {
        ["at most 500 conditions"] = """var words = Enumerable.Range(1, 501).Select(i => $"{i}").ToList(); await context.Orders.Where(o => words.Any(w => o.Title!.Contains(w))).ToListAsync();""",
        ["500 values in one condition"] = "var ids = Enumerable.Range(1, 501).ToList(); await context.Shipments.Where(s => s.OrdersIds!.Any(id => ids.Contains(id))).OrderBy(s => s.Title).ToListAsync();",
        ["No order by a related column"] = "await context.Orders.OrderBy(o => o.Customer!.City).ToListAsync();",
        ["go before `Take`"] = """await context.Orders.Take(5).Where(o => o.Stage == "Planned").ToListAsync();""",
        ["No `Join`"] = "await Queryable.Skip(context.Orders, 1).AsListQueryable().ToListAsync();",
        ["compares a column as it is"] = """await context.Orders.Where(o => !o.Title!.Contains("a")).ToListAsync();""",
        ["A date in a filter"] = "await context.Orders.Where(o => o.DueDate < new DateTime(2026, 12, 31)).ToListAsync();",
        ["half an emoji"] = """await context.Orders.Where(o => o.Title == "\ud83d").ToListAsync();""",
        ["the items without a related one"] = "await context.Orders.Where(o => o.Product == null).ToListAsync();",
        ["One `Select`"] = "await context.Orders.Select(o => new { o.Title }).Select(o => o.Title).ToListAsync();",
        ["More than one relationship away"] = """await context.Shipments.Where(s => s.Orders!.Any(o => o.Customer!.City == "Aarhus")).ToListAsync();""",
        ["can only join conditions"] = """await context.Orders.Where(o => o.Product!.Price > 5 || o.Title == "Chairs").ToListAsync();""",
        ["One `Any`"] = """await context.Shipments.Where(s => !s.Orders!.Any(o => o.Stage == "Planned")).ToListAsync();""",
        ["or 500 by a lookup with several values"] = """await context.Shipments.Where(s => s.Orders!.Any(o => o.Stage == "Planned")).OrderBy(s => s.Title).ToListAsync();""",
    };

    /// <summary>What <c>LookupColumnThresholdTests</c>, <c>OwnValueTypeTests</c> and <c>ReverseWalkTests</c> hold.</summary>
    private static readonly IReadOnlyList<string> LimitsPastTheModel = ["looks up 12 columns", "a hyperlink", "across one relationship"];

    [Fact]
    public async Task What_the_guide_says_is_refused_is_and_each_limit_is_said_to_be_SharePoints_or_the_librarys()
    {
        var limits = Guides.Text(Guides.Querying).Split("\n## ")[1].Split('\n').Where(line => line.StartsWith("| ", StringComparison.Ordinal)).Skip(1)
            .Select(row => row.Replace("\\|", "", StringComparison.Ordinal).Split('|', StringSplitOptions.TrimEntries)).ToList();
        var refused = limits.Where(limit => limit[3].Contains("efused", StringComparison.Ordinal)).Select(limit => limit[1]).ToList();
        var samples = GuideSamples.Compile(
            Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [.. Guides.SamplesUsing(Guides.Scaffolding), .. PastTheLimits.Values]);
        await using var services = Services(samples.Assembly, out var factory, out var orders);
        orders.Rows.AddRange(Enumerable.Range(100, 501).Select(id => new SharePointRow(id, new Dictionary<string, object?> { ["Stage"] = "Planned" })));

        Assert.All(limits, limit => Assert.Contains(limit[2], new[] { "SharePoint", "Library" }));
        Assert.All(refused, limit => Assert.Single(PastTheLimits.Keys.Concat(LimitsPastTheModel), words => limit.Contains(words, StringComparison.Ordinal)));
        Assert.Equal(PastTheLimits.Count + LimitsPastTheModel.Count, refused.Count);
        foreach (var (limit, query) in PastTheLimits)
        {
            var error = await Record.ExceptionAsync(() => samples.RunAsync(query, factory));
            Assert.True(error is NotSupportedException, $"{limit}: {error}");
        }
    }

    /// <summary>One of the customers has no order, and one of the orders no customer.</summary>
    [Fact]
    public async Task The_right_join_the_guides_show_has_the_customers_without_orders_too() =>
        Assert.Equal("Fabrikam: 1\nNorthwind: 0\n", await PrintedByAsync("var ordersOf ="));

    [Fact]
    public async Task The_lines_of_the_log_that_the_guides_show_are_those_their_queries_give()
    {
        var samples = await CompiledAsync(Guides.Scaffolding);
        await using var services = Services(samples.Assembly, out var factory, out _);
        foreach (var statements in samples.Statements)
        {
            await samples.RunAsync(statements, factory);
        }

        Assert.Equal(2, Guides.LinesOfQueriesThatRan.Count);
        Assert.Empty(Guides.LinesOfQueriesThatRan.Select(Guides.WithoutFigures).Except(Logged(services).Select(line => Guides.WithoutFigures(line.Message))));
    }

    /// <summary>One that ran is followed by one for which SharePoint answers in 21 parts, one that it refuses, one that its caller cancels, and one that its caller leaves.</summary>
    [Fact]
    public async Task The_levels_that_the_guide_gives_and_the_lines_it_shows_of_queries_that_went_otherwise_are_those_of_the_log()
    {
        const string All = "await context.Orders.ToListAsync();";
        const string Cancels = "var leaves = new CancellationTokenSource(); await foreach (var _ in context.Orders.AsAsyncEnumerable().WithCancellation(leaves.Token)) leaves.Cancel();";
        const string Leaves = "await foreach (var _ in context.Orders.AsAsyncEnumerable()) break;";
        var samples = GuideSamples.Compile(Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [All, Cancels, Leaves]);
        await using var services = Services(samples.Assembly, out var factory, out var orders);

        await samples.RunAsync(All, factory);
        orders.EmptyPagesFirst = 20;
        await samples.RunAsync(All, factory);
        orders.EmptyPagesFirst = 0;
        orders.RefusesQuery = _ => new SharePointRestServiceException(ErrorType.SharePointRestServiceError, 500, "", new() { ["SPRequestGuid"] = HttpSharePoint.RequestId });
        await Assert.ThrowsAsync<SharePointRestServiceException>(() => samples.RunAsync(All, factory));
        orders.RefusesQuery = null;
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => samples.RunAsync(Cancels, factory));
        await samples.RunAsync(Leaves, factory);

        var logged = Logged(services).ToList();
        Assert.Equal([.. LevelsInTable(), "Information"], logged.Select(line => $"{line.Level}"));
        Assert.Equal(
            Assert.Single(Guides.Samples(Guides.Production, "text"), sample => sample.Contains(" failed after ", StringComparison.Ordinal)).Split('\n').Select(Guides.WithoutFigures),
            logged.Skip(1).Select(line => Guides.WithoutFigures(line.Message)));

        // Its last row is for two of the queries: one that was cancelled, and one that was left.
        static IEnumerable<string> LevelsInTable() => Level().Matches(Guides.Prose(Guides.Production)).Select(row => row.Groups[1].Value);
    }

    /// <summary>Whoever wants to know why a query is slow has its line, and looks for the words of that in the table. The example is of a query for which SharePoint answers in 21 parts.</summary>
    [Fact]
    public async Task The_example_of_a_slow_query_is_of_the_log_and_the_table_beside_it_goes_by_the_words_that_the_log_has()
    {
        const string ByTitle = "await context.Orders.Where(o => o.Title == \"Chairs\").ToListAsync();";
        const string PrintsPlan = "Console.WriteLine(await context.Orders.Where(o => o.Title == \"Chairs\").ToQueryPlanAsync());";
        const string FetchesApart = "await context.Shipments.Include(s => s.Orders).ToListAsync();";
        const string FiltersApart = "await context.Shipments.Where(s => s.Orders!.Any(o => o.Stage == \"Planned\")).ToListAsync();";
        var samples = GuideSamples.Compile(
            Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [ByTitle, PrintsPlan, FetchesApart, FiltersApart]);
        await using var services = Services(samples.Assembly, out var factory, out var orders);

        orders.EmptyPagesFirst = 20;
        await samples.RunAsync(ByTitle, factory);
        orders.EmptyPagesFirst = 0;
        await samples.RunAsync(ByTitle, factory);
        await samples.RunAsync(FetchesApart, factory);
        await samples.RunAsync(FiltersApart, factory);

        var (guide, logged) = (Guides.Section(Guides.Production, "When a query is slow"), Logged(services).ToList());
        var words = guide.Split('\n').Where(line => line.StartsWith("| ", StringComparison.Ordinal)).SelectMany(row => Quoted().Matches(row.Split('|')[1])).Select(word => word.Groups[1].Value).Distinct().ToList();
        Assert.Equal(["Requests sent", "Items", "Fetched separately", "Filtered separately"], words);
        Assert.All(words, word => Assert.Contains(logged, line => line.Message.Contains(word, StringComparison.Ordinal)));
        Assert.Equal(LogLevel.Warning, logged[0].Level);
        Assert.Contains(Guides.WithoutFigures(logged[0].Message), Guides.WithoutFigures(guide));
        Assert.Contains("`Requests sent: 1`", guide);
        Assert.Contains(" Requests sent: 1. ", logged[1].Message);
        const string Asked = "<Eq><FieldRef Name=\"Title\" />";
        Assert.Contains($"`{Asked}`", guide);
        Assert.Contains($"<Where>{Asked}", await samples.RunAsync(PrintsPlan, factory));
    }

    /// <summary>A query and a save that go well, and a query that SharePoint refuses, in an application that has turned the traces on with the sample.</summary>
    [Fact]
    public async Task An_application_that_turns_on_the_traces_as_the_guide_to_production_does_gets_the_tags_that_the_guide_names_and_no_other()
    {
        const string Works = "context.Orders.Add(new Order { Title = \"Desks\" }); await context.SaveChangesAsync(); await context.Orders.ToListAsync();";
        var turnsOn = Assert.Single(Guides.Samples(Guides.Production, "csharp"), sample => sample.Contains("AddOpenTelemetry", StringComparison.Ordinal));
        var samples = GuideSamples.Compile(Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [turnsOn, Works]);
        await using var services = Services(samples.Assembly, out var factory, out var orders);
        var application = Host.CreateApplicationBuilder();
        var traced = new EndedActivities();
        await samples.RunAsync(samples.StatementsWith("AddOpenTelemetry"), factory, application);
        application.Services.AddOpenTelemetry().WithTracing(tracing => tracing.AddProcessor(traced));
        await using var running = application.Services.BuildServiceProvider();
        Assert.NotNull(running.GetRequiredService<TracerProvider>());

        using var caller = new Activity("Caller") { ActivityTraceFlags = ActivityTraceFlags.Recorded }.Start(); // OpenTelemetry leaves out what is part of one that is not recorded.
        await samples.RunAsync(samples.StatementsWith("SaveChangesAsync"), factory);
        orders.RefusesQuery = _ => new SharePointRestServiceException(ErrorType.SharePointRestServiceError, 500, "", new() { ["SPRequestGuid"] = HttpSharePoint.RequestId });
        await Assert.ThrowsAsync<SharePointRestServiceException>(() => samples.RunAsync(samples.StatementsWith("SaveChangesAsync"), factory));

        // Other tests may query at the same time.
        var own = traced.All.Where(activity => activity.TraceId == caller.TraceId).ToList();
        Assert.Equal(["save SalesContext", "query Lists/Orders", "save SalesContext", "query Lists/Orders"], own.Select(activity => activity.DisplayName));
        Assert.Equal(
            Tag().Matches(Guides.Prose(Guides.Production)).Select(tag => tag.Value).Distinct().Order(StringComparer.Ordinal),
            own.SelectMany(activity => activity.TagObjects).Select(tag => tag.Key).Distinct().Order(StringComparer.Ordinal));
    }

    /// <summary>That line is all that is taken from the guide: the rest signs in with a certificate, which is not on every machine.</summary>
    [Fact]
    public async Task An_application_that_sets_its_log_as_the_guide_to_signing_in_does_has_the_line_of_a_query_and_none_for_each_request()
    {
        var sets = Assert.Single(
            Guides.Samples(Guides.SigningIn, "csharp").SelectMany(sample => sample.Split('\n')), line => line.StartsWith("builder.Logging.", StringComparison.Ordinal));
        var samples = GuideSamples.Compile(Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [$"using Microsoft.Extensions.Logging;\n{sets}"]);
        await using var services = Services(samples.Assembly, out var factory, out _);
        var application = Host.CreateApplicationBuilder();

        Assert.Contains(await LoggedByQueryAsync(application), category => category != "SharePoint.Lists.Query");
        await samples.RunAsync(samples.Statements.Single(), factory, application);
        Assert.Equal(["SharePoint.Lists.Query"], await LoggedByQueryAsync(application));
    }

    /// <summary>The settings leave out the query that goes well, and every request, but not the query that fails.</summary>
    [Fact]
    public async Task An_application_with_the_settings_in_the_guide_to_production_logs_a_query_only_if_something_is_wrong_with_it()
    {
        var application = Host.CreateApplicationBuilder();
        application.Configuration.AddJsonStream(new MemoryStream(Encoding.UTF8.GetBytes(Assert.Single(Guides.Samples(Guides.Production, "json")))));

        Assert.Empty(await LoggedByQueryAsync(application));
        var failed = await LoggedByQueryAsync(application, status: HttpStatusCode.Forbidden);
        Assert.Contains("SharePoint.Lists.Query", failed);
        Assert.DoesNotContain(failed, category => category.StartsWith("System.Net.Http.HttpClient", StringComparison.Ordinal));
    }

    /// <summary>The categories that a query has lines of, in an application whose log is set as this one's.</summary>
    /// <param name="application">Whose settings count.</param>
    /// <param name="status">What SharePoint refuses the query with; <c>null</c> if it answers.</param>
    private static async Task<IReadOnlyList<string>> LoggedByQueryAsync(HostApplicationBuilder application, HttpStatusCode? status = null)
    {
        var log = new RecordingLoggerProvider();
        await using var configured = application.Services.BuildServiceProvider();
        await using var sharePoint = HttpSharePoint.ForListContexts(services =>
        {
            services.AddLogging(logging => logging.AddProvider(log));
            services.AddSingleton(configured.GetRequiredService<IOptionsMonitor<LoggerFilterOptions>>());
        });
        sharePoint.Answer = _ => (HttpStatusCode.OK, HttpSharePoint.ListOf(Guid.NewGuid(), new("Title", FieldType.Text), new("Amount", FieldType.Number)));
        sharePoint.Refuses = _ => status is { } refused ? (refused, null) : null;
        await using var context = sharePoint.CreateListContext();
        Assert.Equal(status is null, await Record.ExceptionAsync(() => context.Notes.ToListAsync()) is null);
        return log.Entries.Select(entry => entry.Category).ToList();
    }

    /// <summary>The guide's lines are held to the code by the tests above.</summary>
    [Fact]
    public void The_link_in_the_log_leads_to_a_part_of_a_guide()
    {
        const string repository = "https://github.com/jeppesc11/sharepoint-listcontext/blob/main/";

        var link = Assert.Single(
            new[] { Guides.Querying, Guides.Production }.SelectMany(guide => Guides.Samples(guide, "text")).SelectMany(sample => sample.Split(' ', '\n')).Where(word => word.StartsWith(repository, StringComparison.Ordinal)).Distinct());

        var parts = link[repository.Length..].Split('#');
        Assert.Contains(parts[1], Anchors(parts[0]));
    }

    [Fact]
    public async Task The_line_of_the_log_that_the_guide_to_saving_shows_is_the_one_that_a_save_with_nothing_registered_writes()
    {
        await using var services = Services((await CompiledAsync(Guides.Scaffolding)).Assembly, out var factory, out _);
        await using var context = factory.Create();

        await context.SaveChangesAsync();

        Assert.Equal(
            Assert.Single(Guides.Samples(Guides.Saving, "text"), s => s.StartsWith("Nothing to save", StringComparison.Ordinal)),
            Assert.Single(services.GetRequiredService<RecordingLoggerProvider>().Entries).Message);
    }

    /// <summary>One save of which SharePoint refuses a change, and one that gets no answer.</summary>
    [Fact]
    public async Task The_lines_of_the_log_that_the_guide_to_production_shows_of_a_save_are_those_of_the_log()
    {
        const string IsRefused = """
            var chairs = await context.Orders.FirstAsync(o => o.Title == "Chairs");
            context.Orders.Update(chairs, o => o.Stage);
            context.Orders.Add(new Order { Title = "Desks", Stage = "Planned", CustomerId = 7 });
            await context.SaveChangesAsync();
            """;
        const string IsLost = """
            var chairs = await context.Orders.FirstAsync(o => o.Title == "Chairs");
            context.Orders.Update(chairs, o => o.Stage);
            await context.SaveChangesAsync();
            """;
        var samples = GuideSamples.Compile(Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [IsRefused, IsLost]);
        await using var services = Services(samples.Assembly, out var factory, out var orders);
        orders.RefusesAdd = _ => new SharePointError(400, "-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", "Desks") { RequestId = HttpSharePoint.RequestId };

        await Assert.ThrowsAsync<SaveChangesException>(() => samples.RunAsync(IsRefused, factory));
        orders.RefusesChange = _ => throw new HttpRequestException("Chairs");
        await Assert.ThrowsAsync<SaveChangesException>(() => samples.RunAsync(IsLost, factory));

        var logged = Logged(services).Where(entry => entry.Category == "SharePoint.Lists.Save").ToList();
        Assert.Equal([LogLevel.Warning, LogLevel.Information, LogLevel.Error, LogLevel.Information], logged.Select(line => line.Level));
        var lines = Guides.Samples(Guides.Production, "text").ToList();
        Assert.Equal(
            Guides.WithoutFigures(Assert.Single(lines, sample => sample.StartsWith("A save of", StringComparison.Ordinal))), Guides.WithoutFigures(logged[1].Message));
        Assert.Equal(
            Assert.Single(lines, sample => sample.StartsWith("SharePoint refused", StringComparison.Ordinal)),
            $"{logged[0].Message}\n{logged[2].Message}".ReplaceLineEndings("\n"));
    }

    [Fact]
    public async Task The_shipment_in_the_guide_to_saving_is_made_only_once_both_of_its_orders_are_and_no_order_twice()
    {
        var samples = GuideSamples.Compile(Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [GuideSamples.StoppedHalfway()]);
        await using var services = Services(samples.Assembly, out var factory, out var orders);
        orders.RefusesAdd = values => ((string)values["Title"]!).Length > 255 ? new SharePointError(400, null, "The text is too long.") : null;

        Assert.Equal(GuideSamples.PrintedByStoppedHalfway, await samples.RunAsync(samples.Statements.Single(), factory));
    }

    /// <summary>What the table leaves out reaches the client as a 500 that says nothing. SharePoint's codes are held by <c>EnforcedLookupTests</c> and <c>AddEntitiesTests</c>, on a tenant.</summary>
    [Fact]
    public void The_guide_has_an_answer_of_a_web_API_for_whatever_a_save_can_end_with()
    {
        var table = Guides.Text(Guides.Saving).Split("\n### In a web API\n")[1].Split("\n#")[0].Split('\n').Where(line => line.StartsWith("| A", StringComparison.Ordinal)).ToList();
        string[] ends = [.. Enum.GetNames<ChangeOutcome>().Except([nameof(ChangeOutcome.Succeeded)]), nameof(ChangeResult.IsVersionConflict), nameof(ThrottledException), nameof(InvalidChangeException)];

        Assert.All(ends, end => Assert.Contains(table, row => row.Split('|')[1].Contains($"`{end}`", StringComparison.Ordinal)));
        Assert.All(table, row => Assert.Matches(@"^ `[45]\d\d( [A-Z][A-Za-z ]+)?`", row.Split('|')[2]));
    }

    [Fact]
    public async Task The_edit_form_saves_and_tells_a_change_by_somebody_else_from_any_other_failure()
    {
        var assembly = (await CompiledAsync(Guides.Scaffolding)).Assembly;
        await using var services = Services(assembly, out var factory, out var orders);
        orders.Rows.Clear();
        orders.Rows.Add(new SharePointRow(5, new Dictionary<string, object?> { ["Title"] = "Desks", ["Stage"] = "Planned", ["owshiddenversion"] = 1 }));
        dynamic editor = Activator.CreateInstance(assembly.Type("Contoso.Sales.OrderEditor"), factory)!;

        Assert.True(await (Task<bool>)editor.SaveAsync(await editor.LoadAsync(5)));

        var form = await editor.LoadAsync(5);
        orders.ChangeElsewhere(5, ("Stage", "Closed"));
        Assert.False(await (Task<bool>)editor.SaveAsync(form));
        Assert.Equal("Closed", (await editor.LoadAsync(5)).Stage);

        dynamic withoutVersion = Activator.CreateInstance(assembly.Type("Contoso.Sales.OrderForm"), 5, null, "Planned", null)!;
        var refused = await Assert.ThrowsAsync<InvalidChangeException>(() => (Task<bool>)editor.SaveAsync(withoutVersion));
        Assert.Equal("Version", refused.PropertyName);
        Assert.Contains("'Order.Version' is null", refused.Message);
        Assert.Equal("Closed", (await editor.LoadAsync(5)).Stage);

        form = await editor.LoadAsync(5);
        orders.Rows.Clear();
        await Assert.ThrowsAsync<SaveChangesException>(() => (Task<bool>)editor.SaveAsync(form));
    }

    /// <summary>An application tries its own code in this way: it has only what is public, and no SharePoint, not even a fake one.</summary>
    [Fact]
    public async Task The_edit_form_can_be_tried_without_SharePoint_with_a_List_Context_whose_save_ends_as_a_test_wants()
    {
        var (files, _) = await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First());
        var samples = GuideSamples.Compile(Guides.Scaffolding, files, [.. Guides.SamplesUsing(Guides.Scaffolding), TestsOfAnApplication]);
        var tests = samples.Assembly.Type("Contoso.Sales.Tests.OrderEditorTests");
        Task<bool> SaveAsync(string end) => (Task<bool>)tests.GetMethod("SaveAsync")!.Invoke(null, [end])!;

        Assert.True(await SaveAsync("saved"));
        Assert.False(await SaveAsync("changed by somebody else"));
        Assert.Equal(404, Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => SaveAsync("deleted"))).Changes).Error!.StatusCode);
        Assert.Equal("Stage", (await Assert.ThrowsAsync<InvalidChangeException>(() => SaveAsync("with a stage that is not there"))).PropertyName);
        Assert.IsType<ThrottledException>((await Assert.ThrowsAsync<SaveChangesException>(() => SaveAsync("throttled"))).InnerException);
        Assert.Equal("Lists/Orders", (await Assert.ThrowsAsync<ListViewThresholdException>(() => SaveAsync("over the threshold"))).List);
    }

    /// <summary>They are run as xUnit does it: each on an instance of its own, and with nothing but what the application has.</summary>
    [Fact]
    public async Task The_tests_in_the_guide_to_testing_pass_without_SharePoint()
    {
        var assembly = (await CompiledAsync(Guides.Scaffolding)).Assembly;
        var tests = assembly.PublicTypes.SelectMany(name => assembly.Type(name).GetMethods()).Where(method => method.IsDefined(typeof(FactAttribute))).ToList();

        Assert.Equal(
            [
                "An_order_is_closed",
                "An_order_that_is_not_there_is_not_found",
                "An_order_that_somebody_else_changed_is_not_closed",
                "SharePoint_filters_the_orders_of_a_customer",
            ],
            tests.Select(test => test.Name).Order(StringComparer.Ordinal));
        foreach (var test in tests)
        {
            await (Task)test.Invoke(Activator.CreateInstance(test.DeclaringType!), null)!;
        }
    }

    /// <summary>What the tests have a class of their own for, the application has the List Context for.</summary>
    [Fact]
    public async Task The_service_in_the_guide_to_testing_does_with_the_List_Context_what_its_tests_say()
    {
        var assembly = (await CompiledAsync(Guides.Scaffolding)).Assembly;
        await using var services = Services(assembly, out var factory, out var orders);
        await using var context = factory.Create();
        dynamic service = Activator.CreateInstance(assembly.Type("Contoso.Sales.OrderService"), context)!;
        async Task<string> CloseAsync() => $"{await service.CloseAsync(5)}";

        orders.Rows.Clear();
        Assert.Equal("NotFound", await CloseAsync());

        orders.Rows.Add(new SharePointRow(5, new Dictionary<string, object?> { ["Title"] = "Desks", ["Stage"] = "Planned", ["owshiddenversion"] = 1 }));
        Assert.Equal("Closed", await CloseAsync());
        Assert.Equal("Closed", Assert.Single(orders.Rows).Values["Stage"]);

        // The save that is refused must not be sent again with the next one.
        orders.RefusesChange = id =>
        {
            orders.RefusesChange = null;
            orders.ChangeElsewhere(id, ("Stage", "In progress"));
            return null;
        };
        Assert.Equal("ChangedBySomebodyElse", await CloseAsync());
        Assert.Equal("In progress", Assert.Single(orders.Rows).Values["Stage"]);
        Assert.Equal("Closed", await CloseAsync());
        Assert.Equal("Closed", Assert.Single(orders.Rows).Values["Stage"]);
    }

    /// <summary>The Lists of the Site have other addresses, and orders have another name for a column and for the lookup of their customer.</summary>
    [Fact]
    public async Task The_class_for_Sites_whose_Lists_are_called_something_else_reads_and_saves_orders_there()
    {
        System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.InvariantCulture;
        var samples = await ImportedSamplesAsync();
        await using var services = ImportedServices(samples.Assembly, out var orders);

        var printed = await samples.RunAsync(GuideSamples.ReadsAndSavesOrders, FactoryOf(services, samples.Assembly.Type(ImportedContext)));

        Assert.Equal("Chairs for Fabrikam, due 2026-03-02\nChairs, due 2027-03-01\nLamps, due 2027-04-01\n", printed);
        Assert.Equal(
            [("Chairs", new DateTime(2027, 3, 1, 9, 0, 0, DateTimeKind.Utc)), ("Lamps", new DateTime(2027, 4, 1, 9, 0, 0, DateTimeKind.Utc))],
            orders.Rows.Select(row => ((string)row.Values["Title"]!, (DateTime)row.Values["field_7"]!)));
        Assert.All(orders.Rows, row => Assert.Equal(7, ((IFieldLookupValue)row.Values["Kunde"]!).LookupId));
    }

    [Fact]
    public async Task ValidateModelAsync_finds_a_List_that_is_called_something_else_and_passes_where_a_choice_is()
    {
        var assembly = (await ImportedSamplesAsync()).Assembly;
        await using var services = ImportedServices(assembly, out var orders);
        dynamic sites = ActivatorUtilities.CreateInstance(services, assembly.Type("Contoso.Sales.SalesSites"));

        await using ListContext scaffolded = sites.Create(ImportedSite, false);
        await using ListContext imported = sites.Create(ImportedSite, true);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => scaffolded.ValidateModelAsync());
        Assert.Contains("Lists/Orders", error.Message);
        Assert.Contains("Lists/Customers", error.Message);
        Assert.Equal(["Planlagt"], orders.Columns.Single(column => column.InternalName == "Stage").Choices);
        await imported.ValidateModelAsync();
    }

    [Fact]
    public async Task The_overview_of_many_Sites_shows_each_difference_with_its_Site_and_whether_it_stops_only_Adds()
    {
        var samples = await CompiledAsync(Guides.Scaffolding);
        await using var services = Services(samples.Assembly, out var factory, out var orders);
        var overview = samples.StatementsWith("overview.AddRange(");
        Assert.Equal("", await samples.RunAsync(overview, factory));

        // Only the Danish orders are changed, and only the column that is required and unknown stops anything.
        orders.Column("Region", FieldType.Text).Column("Approver", FieldType.Text, required: true);
        orders.Columns.RemoveAll(column => column.InternalName == "Due_x0020_Date");

        const string denmark = "https://contoso.sharepoint.com/sites/sales-denmark";
        Assert.Equal(
            $"Does not fit: List Lists/Orders on Site {denmark} has no column 'Due_x0020_Date' for property 'Order.DueDate'.\n" +
            $"Nothing can be added: Column 'Approver' of List Lists/Orders on Site {denmark} is required and has no default value, but Order maps no property to it, so every Add of 'Order' " +
            "is refused. Map a property to it that can be written, and give it a value, or give the column a default value in SharePoint.\n",
            await samples.RunAsync(overview, factory));
    }

    [Fact]
    public async Task The_class_for_Sites_whose_Lists_are_called_something_else_is_registered_beside_the_scaffolded_one()
    {
        var samples = await ImportedSamplesAsync();
        await using var services = Services(samples.Assembly, out var factory, out _);
        var application = Host.CreateApplicationBuilder();

        await samples.RunAsync(samples.StatementsWith("AddListContext<ImportedSalesContext>"), factory, application);

        Assert.All(["Contoso.Sales.SalesContext", ImportedContext], context =>
            Assert.Contains(application.Services, service => service.ServiceType == typeof(IListContextFactory<>).MakeGenericType(samples.Assembly.Type(context))));
    }

    [Fact]
    public async Task A_List_Context_scaffolded_without_its_Sites_can_be_created_in_a_test_once_each_Site_Role_has_an_address()
    {
        var (files, _) = await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First(), "--no-onconfiguring");
        var sample = Assert.Single(Guides.Samples(Guides.Testing, "csharp"), s => s.StartsWith("var nowhere =", StringComparison.Ordinal));
        const string plan = "\nvar plan = await unconnected.Orders.Where(o => o.Stage == \"Planned\").ToQueryPlanAsync();\nConsole.WriteLine(plan.Steps.Count);";
        var assembly = GeneratedAssembly.Compile(files, GuideSamples.AsProgram($"{sample}{plan}\nreturn plan.Steps[0].Caml;"));

        var error = Assert.Throws<TargetInvocationException>(() => assembly.CreateContext("Contoso.Sales.SalesContext", new ListContextOptions()));
        Assert.Contains("Site Role", Assert.IsType<InvalidOperationException>(error.InnerException).Message);
        Assert.Contains("Planned", (string)await assembly.RunAsync(null!));
    }

    [Fact]
    public void The_command_for_making_an_app_registration_is_the_one_the_tool_gives()
    {
        var commands = Documents.SelectMany(document => Guides.Samples(document, "powershell"))
            .Where(s => s.StartsWith("Register-PnPEntraIDAppForInteractiveLogin", StringComparison.Ordinal))
            .Select(Guides.OnOneLine)
            .ToList();

        Assert.NotEmpty(commands);
        Assert.All(commands, command => Assert.Equal(BrowserSignIn.RegisterAppCommand("contoso.onmicrosoft.com"), command));
    }

    [Fact]
    public void The_table_of_options_has_every_option_of_the_tool_and_no_other()
    {
        var table = Guides.Text(Guides.Scaffolding).Split('\n').Where(line => line.StartsWith("| `--", StringComparison.Ordinal)).Select(row => row.Split('|')[1]);

        Assert.Equal(OptionsIn(ScaffoldArguments.Usage), table.SelectMany(OptionsIn).Order(StringComparer.Ordinal));
    }

    /// <summary>Whoever writes the classes by hand has only the guides to learn from, and what the tool writes for another List.</summary>
    [Fact]
    public async Task Every_way_to_map_a_List_and_to_set_a_List_Context_is_in_a_guide_and_that_of_a_lookup_with_several_values_as_the_tool_writes_it()
    {
        Type[] types = [typeof(EntityTypeBuilder<>), typeof(ReferenceNavigationBuilder<,>), typeof(CollectionNavigationBuilder<,>), typeof(ListContextOptions)];
        var names = types.SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)).Select(method => method.Name).Distinct();
        var guides = string.Concat(Guides.All.Select(Guides.Text));

        Assert.All(names, name => Assert.Matches($@"\b{name}\b", guides));

        const string OfShipments = ".HasMany(e => e.Orders).ViaLookup(\"Orders\", e => e.OrdersIds)";
        var (files, _) = await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First());
        Assert.Contains(OfShipments, files.Single(file => file.Name == "SalesContext.cs").Content);
        Assert.Contains($"`{OfShipments}`", Guides.Prose(Guides.Scaffolding));
    }

    /// <summary>What somebody who knows Entity Framework Core types, and looks for when it is not there.</summary>
    [Theory]
    [InlineData("ToQueryString", nameof(ListQueryableExtensions.ToQueryPlanAsync))]
    [InlineData("LogTo", "SharePoint.Lists.Query")]
    [InlineData("ExecuteUpdateAsync", nameof(ListSet<object>.UpdateRange))]
    [InlineData("Attach", nameof(ListSet<object>.Update))]
    [InlineData("IDbContextFactory<T>", "IListContextFactory<SalesContext>")]
    public void The_guide_for_those_who_know_Entity_Framework_Core_has_a_row_that_leads_from_its_name_to_the_librarys(string theirs, string ours)
    {
        var rows = Guides.Text("docs/entity-framework.md").Split('\n').Where(line => line.StartsWith("| ", StringComparison.Ordinal)).Select(row => row.Split('|'));

        Assert.Contains(ours, Assert.Single(rows, row => row[1].Contains($"`{theirs}`", StringComparison.Ordinal))[2]);
    }

    /// <summary>It stands beside the same task done with PnP.Core. <see cref="Guides.SamplesUsing"/> counts on it too.</summary>
    [Fact]
    public void The_guide_to_alternatives_has_the_first_example_of_the_README_as_it_stands() =>
        Assert.Contains(Guides.Samples(Guides.Readme, "csharp").First(), Guides.Samples(Guides.Alternatives, "csharp"));

    /// <summary>The one who leaves the library takes it from there.</summary>
    [Fact]
    public async Task The_CAML_in_the_example_of_leaving_is_what_the_query_of_the_README_prints()
    {
        var printsPlan = $"{GuideSamples.FirstQueryOfTheReadme}.ToQueryPlanAsync());".Replace("var orders = ", "Console.WriteLine(");
        var samples = GuideSamples.Compile(Guides.Scaffolding, (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files, [printsPlan]);
        await using var services = Services(samples.Assembly, out var factory, out _);

        var plan = (await samples.RunAsync(printsPlan, factory)).Split('\n').Select(line => line.Trim()).ToList();

        Assert.Contains(Assert.Single(plan, line => line.StartsWith("<View ", StringComparison.Ordinal)), Assert.Single(Guides.Samples(Guides.Alternatives, "csharp"), sample => sample.Contains("class OrdersByCaml", StringComparison.Ordinal)));
        Assert.Contains("Incremental results: allowed", plan);
    }

    [Fact]
    public void Every_link_to_a_file_or_a_heading_in_the_repository_leads_there()
    {
        var links = Documents.Concat(OtherDocuments).SelectMany(document => LinksIn(document).Select(link => (Document: document, Link: link))).ToList();

        Assert.NotEmpty(links);
        Assert.All(links, found =>
        {
            var parts = found.Link.Split('#', 2);
            var target = parts[0].Length == 0 ? found.Document : Path.Combine(Path.GetDirectoryName(found.Document)!, parts[0]);
            Assert.True(Path.Exists(Path.Combine(Guides.Repository, target)), $"{found.Document} links to {found.Link}, which does not exist.");
            Assert.True(parts is [_] || Anchors(target).Contains(parts[1]), $"{found.Document} links to {found.Link}, and {target} has no such heading.");
        });
    }

    /// <summary>
    /// Runs a command as it stands, but for the folder it writes to, with these options added. It must succeed without a warning.
    /// </summary>
    /// <returns>The files it wrote, and what it printed.</returns>
    private async Task<(IReadOnlyList<ScaffoldedFile> Files, string Printed)> ScaffoldAsync(string command, params string[] more)
    {
        var folder = Path.Combine(_folder, Guid.NewGuid().ToString("N"));
        var arguments = Guides.ArgumentsOf(command, folder);
        var printed = new StringWriter();
        var error = new StringWriter();

        var exitCode = await ScaffoldCommand.RunAsync([.. arguments, .. more], printed, error, ClientIdIn, _ => new Scaffolder(new ContosoSites()));

        Assert.True(exitCode == 0, $"{command}\n{error}");
        Assert.DoesNotContain("warning:", error.ToString());
        return (
            Directory.GetFiles(folder).Select(f => new ScaffoldedFile(Path.GetFileName(f), File.ReadAllText(f))).ToList(),
            printed.ToString().ReplaceLineEndings("\n"));
    }

    /// <summary>What the log has of the queries that ran, without their Query Plans.</summary>
    private static IEnumerable<(LogLevel Level, string Category, string Message, EventId EventId)> Logged(IServiceProvider services) =>
        services.GetRequiredService<RecordingLoggerProvider>().Entries.Where(entry => entry.Level != LogLevel.Debug);

    /// <summary>An application whose settings name a certificate that is in two files, as the guide to signing in has it.</summary>
    private HostApplicationBuilder ApplicationWithCertificateFiles()
    {
        using var key = RSA.Create(2048);
        using var certificate = new CertificateRequest("CN=Contoso.Sales", key, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1)
            .CreateSelfSigned(DateTimeOffset.UtcNow, DateTimeOffset.UtcNow.AddDays(1));
        var (certificateFile, keyFile) = (Path.Combine(_folder, "sales.crt"), Path.Combine(_folder, "sales.key"));
        File.WriteAllText(certificateFile, certificate.ExportCertificatePem());
        File.WriteAllText(keyFile, key.ExportPkcs8PrivateKeyPem());

        var application = Host.CreateApplicationBuilder();
        application.Configuration.AddInMemoryCollection(new Dictionary<string, string?>
        {
            ["SignIn:TenantId"] = "contoso.onmicrosoft.com",
            ["SignIn:ClientId"] = ClientId,
            ["SignIn:CertificateFile"] = certificateFile,
            ["SignIn:KeyFile"] = keyFile,
        });
        return application;
    }

    private static string? ClientIdIn(string variable) => variable == Guides.ClientIdVariable ? ClientId : null;

    /// <summary>The C# samples that use the model of a document's command, compiled with it.</summary>
    private async Task<GuideSamples> CompiledAsync(string model) => GuideSamples.Compile(model, (await ScaffoldAsync(Guides.Commands(model).First())).Files);

    /// <summary>What the sample of the guides prints that has these words in it.</summary>
    private async Task<string> PrintedByAsync(string words)
    {
        var samples = await CompiledAsync(Guides.Scaffolding);
        await using var services = Services(samples.Assembly, out var factory, out _);
        return await samples.RunAsync(samples.StatementsWith(words), factory);
    }

    /// <summary>
    /// The scaffolded List Context, registered for a fake SharePoint with Contoso's Sites. In Denmark are two customers, an order of one of them, which is
    /// in a shipment, and one of nobody. It binds the Sites itself.
    /// </summary>
    /// <param name="assembly">The generated files, compiled.</param>
    /// <param name="factory">What creates it.</param>
    /// <param name="orders">The Danish orders: chairs for Fabrikam, and samples.</param>
    private static ServiceProvider Services(
        GeneratedAssembly assembly, out IListContextFactory<ListContext> factory, out FakeSharePointGateway.FakeList orders)
    {
        var gateway = new FakeSharePointGateway();
        FakeSharePointGateway.FakeList Add(string site, string list) =>
            gateway.AddList($"https://contoso.sharepoint.com/sites/{site}", new ListSchema(Guid.NewGuid(), list, ContosoSites.Columns[list]));

        Add("hub", "Lists/Products");
        orders = Add("sales-denmark", "Lists/Orders");
        orders.Rows.Add(new SharePointRow(1, new Dictionary<string, object?>
        {
            ["Title"] = "Chairs",
            ["Stage"] = "Planned",
            ["Customer"] = new FieldLookupValue(7),
            ["owshiddenversion"] = 1,
        }));
        orders.Rows.Add(new SharePointRow(2, new Dictionary<string, object?> { ["Title"] = "Samples", ["Stage"] = "In progress", ["owshiddenversion"] = 1 }));
        foreach (var list in new[] { "Lists/Orders", "Lists/Customers", "Lists/Shipments", "Shared Documents" })
        {
            Add("sales-sweden", list);
        }

        Add("sales-denmark", "Shared Documents");
        var customers = Add("sales-denmark", "Lists/Customers");
        customers.Rows.Add(new SharePointRow(7, new Dictionary<string, object?> { ["Title"] = "Fabrikam" }));
        customers.Rows.Add(new SharePointRow(8, new Dictionary<string, object?> { ["Title"] = "Northwind" }));
        Add("sales-denmark", "Lists/Shipments").Rows.Add(new SharePointRow(3, new Dictionary<string, object?>
        {
            ["Title"] = "Aarhus",
            ["Orders"] = new FieldValueCollection([new Projected(1, "Chairs")]),
            ["owshiddenversion"] = 1,
        }));

        var contextType = assembly.Type("Contoso.Sales.SalesContext");
        var log = new RecordingLoggerProvider();
        var services = new ServiceCollection().AddSingleton(log).AddLogging(logging => logging.AddProvider(log));
        AddListContext(services, contextType, options => options.UseGateway(gateway.ForAnotherListContext));
        var provider = services.BuildServiceProvider();
        factory = FactoryOf(provider, contextType);
        return provider;
    }

    private static void AddListContext(IServiceCollection services, Type contextType, Action<ListContextOptions> configure) =>
        typeof(ListContextServiceCollectionExtensions)
            .GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Single(m => m.Name == nameof(ListContextServiceCollectionExtensions.AddListContext) && m.GetParameters().Length == 2)
            .MakeGenericMethod(contextType)
            .Invoke(null, [services, configure]);

    private static IListContextFactory<ListContext> FactoryOf(IServiceProvider services, Type contextType) =>
        (IListContextFactory<ListContext>)services.GetRequiredService(typeof(IListContextFactory<>).MakeGenericType(contextType));

    /// <summary>The samples of the guides, and what reads and saves orders in Lists that are called something else.</summary>
    private async Task<GuideSamples> ImportedSamplesAsync() =>
        GuideSamples.Compile(
            Guides.Scaffolding,
            (await ScaffoldAsync(Guides.Commands(Guides.Scaffolding).First())).Files,
            [.. Guides.SamplesUsing(Guides.Scaffolding), GuideSamples.ReadsAndSavesOrders]);

    /// <summary>
    /// The scaffolded List Context and the guide's class that derives from it, for a fake SharePoint with a Site whose Lists were made by hand: orders and customers are called what the guide's class
    /// calls them, and orders have another choice. The rest is as on the other Sites.
    /// </summary>
    private static ServiceProvider ImportedServices(GeneratedAssembly assembly, out FakeSharePointGateway.FakeList orders)
    {
        var gateway = new FakeSharePointGateway();
        FakeSharePointGateway.FakeList Add(string site, string list, IEnumerable<ColumnSchema> columns) =>
            gateway.AddList(site, new ListSchema(Guid.NewGuid(), list, columns.ToList()));

        Add("https://contoso.sharepoint.com/sites/hub", "Lists/Products", ContosoSites.Columns["Lists/Products"]);
        orders = Add(ImportedSite.AbsoluteUri, "Lists/Ordrer", ContosoSites.Columns["Lists/Orders"].Select(column => column.InternalName switch
        {
            "Due_x0020_Date" => column with { InternalName = "field_7" },
            "Customer" => column with { InternalName = "Kunde" },
            "Stage" => column with { Choices = ["Planlagt"] },
            _ => column,
        }));
        orders.Rows.Add(new SharePointRow(1, new Dictionary<string, object?>
        {
            ["Title"] = "Chairs",
            ["field_7"] = new DateTime(2026, 3, 2, 9, 0, 0, DateTimeKind.Utc),
            ["Kunde"] = new FieldLookupValue(7),
            ["Customer_Title"] = new Projected(7, "Fabrikam"),
            ["owshiddenversion"] = 1,
        }));
        Add(ImportedSite.AbsoluteUri, "Lists/Kunder", ContosoSites.Columns["Lists/Customers"]).Rows.Add(new SharePointRow(7, new Dictionary<string, object?> { ["Title"] = "Fabrikam" }));
        foreach (var list in new[] { "Lists/Shipments", "Shared Documents" })
        {
            Add(ImportedSite.AbsoluteUri, list, ContosoSites.Columns[list]);
        }

        var services = new ServiceCollection();
        foreach (var contextType in new[] { "Contoso.Sales.SalesContext", ImportedContext })
        {
            AddListContext(services, assembly.Type(contextType), options => options.UseGateway(gateway.ForAnotherListContext).BindSiteRole("Sales", ImportedSite));
        }

        return services.BuildServiceProvider();
    }

    /// <summary>The options a text names, each once, in alphabetical order.</summary>
    private static IEnumerable<string> OptionsIn(string text) => Option().Matches(text).Select(m => m.Value).Distinct().Order(StringComparer.Ordinal);

    /// <summary>The links of a document that stay in the repository.</summary>
    private static IEnumerable<string> LinksIn(string document) =>
        Link().Matches(Guides.Prose(document)).Select(m => m.Groups[1].Value).Where(l => !l.StartsWith("http", StringComparison.Ordinal));

    /// <summary>What GitHub calls a document's headings in links: in lower case, without punctuation, and with hyphens for spaces.</summary>
    private static IEnumerable<string> Anchors(string document) =>
        Heading().Matches(Guides.Prose(document)).Select(m => Punctuation().Replace(m.Groups[1].Value.ToLowerInvariant(), "").Replace(' ', '-'));

    [GeneratedRegex(@"\.NET \d+")]
    private static partial Regex DotnetVersion();

    /// <summary>The List Context's section of a settings file, without the comma after it.</summary>
    [GeneratedRegex(@"^  ""SalesContext"": \{$.*?^  \}", RegexOptions.Multiline | RegexOptions.Singleline)]
    private static partial Regex Section();

    /// <summary>The level in a row of a table about the log.</summary>
    [GeneratedRegex(@"^\| [^|]+ \| `(Information|Warning|Error)` \|", RegexOptions.Multiline)]
    private static partial Regex Level();

    /// <summary>What stands in backticks.</summary>
    [GeneratedRegex("`([^`]+)`")]
    private static partial Regex Quoted();

    /// <summary>A tag of an activity, with the backticks around it left out.</summary>
    [GeneratedRegex(@"(?<=`)(db|sharepoint|error)\.[a-z_.]+(?=`)")]
    private static partial Regex Tag();

    /// <summary>A word that an item of a list explains.</summary>
    [GeneratedRegex(@"^- \*([^*]+)\*: ", RegexOptions.Multiline)]
    private static partial Regex Explained();

    [GeneratedRegex("--[a-z]+(-[a-z]+)*")]
    private static partial Regex Option();

    [GeneratedRegex(@"\]\(([^)]+)\)")]
    private static partial Regex Link();

    [GeneratedRegex("^#+ (.+)$", RegexOptions.Multiline)]
    private static partial Regex Heading();

    [GeneratedRegex(@"[^\w\- ]")]
    private static partial Regex Punctuation();

    /// <summary>
    /// The Sites of the documents' example, with the Lists of the Playground's PnP templates: <c>Shared Documents</c> too, which is not scaffolded, but
    /// which the guide to files maps by hand.
    /// </summary>
    private sealed class ContosoSites : ISchemaReader
    {
        /// <summary>The Lists in the template of each kind of Site.</summary>
        private static readonly IReadOnlyDictionary<string, IReadOnlyList<XElement>> Lists = new[] { "hub", "sales-denmark" }.ToDictionary(site => site, Guides.ListsOf);

        /// <summary>The id of each List, by what a template calls it where a lookup points at it.</summary>
        private static readonly IReadOnlyDictionary<string, Guid> Ids =
            Lists.Values.SelectMany(lists => lists).ToDictionary(list => $"{{listid:{list.Attribute("Title")!.Value}}}", _ => Guid.NewGuid());

        /// <summary>The columns of each List, by its URL on its Site.</summary>
        public static readonly IReadOnlyDictionary<string, ColumnSchema[]> Columns = Lists.Values.SelectMany(lists => lists)
            .ToDictionary(list => list.Attribute("Url")!.Value, list => (ColumnSchema[])[.. ColumnsItComesWith(list), .. list.Descendants("Field").Select(Column)]);

        private static bool IsLibrary(XElement list) => list.Attribute("TemplateType")!.Value == "101";

        private static ColumnSchema[] ColumnsItComesWith(XElement list) =>
            IsLibrary(list)
                ? [new("FileLeafRef", "Name", "Text"), new("ContentTypeId", "Content Type ID", "ContentTypeId")]
                : [new("Title", "Title", "Text") { Required = true }];

        private static ColumnSchema Column(XElement field) =>
            new(field.Attribute("Name")!.Value, field.Attribute("DisplayName")!.Value, field.Attribute("Type")!.Value)
            {
                IsDateOnly = field.Attribute("Format")?.Value == "DateOnly",
                Choices = field.Descendants("CHOICE").Select(choice => choice.Value).ToList(),
                LookupList = field.Attribute("List") is { Value: var list } ? Ids[list] : null,
            };

        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<SiteList>>(Lists[site.AbsolutePath.EndsWith("hub", StringComparison.Ordinal) ? "hub" : "sales-denmark"]
                .Where(list => !IsLibrary(list))
                .Select(list => new SiteList(Ids[$"{{listid:{list.Attribute("Title")!.Value}}}"], list.Attribute("Url")!.Value))
                .ToList());

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<ListSchema>>(lists.Select(l => new ListSchema(l.Id, l.Url, Columns[l.Url])).ToList());
    }

    /// <summary>What an exporter of OpenTelemetry's gets.</summary>
    private sealed class EndedActivities : BaseProcessor<Activity>
    {
        private readonly ConcurrentQueue<Activity> _all = new();

        public IEnumerable<Activity> All => _all;

        public override void OnEnd(Activity data) => _all.Enqueue(data);
    }
}
