using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using SharePoint.Lists.Scaffolding;
using SharePoint.Lists.Scaffolding.Tests;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// <c>dotnet listcontext scaffold</c> against Sites provisioned for the run: it signs in by itself with the
/// development certificate, and the code it writes is compiled, validated and queried.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class ScaffoldTests(CrossSites sites, ITestOutputHelper log) : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"listcontext-it-{Guid.NewGuid():N}");
    private readonly StringWriter _output = new();
    private readonly StringWriter _error = new();

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    [TenantFact]
    public async Task A_scaffolded_List_compiles_validates_and_is_queried()
    {
        // The URL in another casing than SharePoint's.
        var exitCode = await ScaffoldAsync([("CustomerSite", sites.Customer1)], "lists/it orders=ItOrder");

        Assert.Equal(0, exitCode);
        var files = WrittenFiles();
        Assert.Equal(["ItOrder.cs", "ScaffoldedContext.cs"], files.Select(f => f.Name));
        Assert.Empty(Lines(_error));

        var assembly = GeneratedAssembly.Compile(files, """
            using System.Threading.Tasks;
            using Scaffolded;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(ScaffoldedContext context)
                {
                    ItOrder order = (await context.ItOrders.ToListAsync())[0];
                    return (order.Title, order.Reference, order.Amount, order.Doubled);
                }
            }
            """);
        await using var tenant = new Tenant(log, services => AddListContext(services, assembly.Type("Scaffolded.ScaffoldedContext"), [("CustomerSite", sites.Customer1)]));
        await using var scope = tenant.Scope();
        var context = (ListContext)scope.ServiceProvider.GetRequiredService(assembly.Type("Scaffolded.ScaffoldedContext"));

        await context.ValidateModelAsync();
        Assert.Equal(("Chairs", "R-1", (double?)12.5, (double?)25), await assembly.RunAsync(context));
    }

    [TenantFact]
    public async Task Columns_with_names_that_are_no_CSharp_names_get_readable_ones_and_are_read()
    {
        Assert.Equal(0, await ScaffoldAsync([("CustomerSite", sites.Customer1)], "Lists/It names"));

        Assert.Equal(
            "warning: ItNames.DueDate2 is column 'Due_x002d_Date' ('Due-Date') of List Lists/It names in Site Role CustomerSite. " +
            "It is not called DueDate, since DueDate is column 'Due_x0020_Date' ('Due Date').",
            Assert.Single(Lines(_error)));
        var files = WrittenFiles();
        Assert.Equal(["ItNames.cs", "ScaffoldedContext.cs"], files.Select(f => f.Name));

        var assembly = GeneratedAssembly.Compile(files, """
            using System.Threading.Tasks;
            using Scaffolded;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(ScaffoldedContext context)
                {
                    ItNames item = (await context.ItNames.ToListAsync())[0];
                    return new[]
                    {
                        item.Title, item.DueDate, item.DueDate2, item.Påmindelse, item.AnsvarligMedarbejder, item.Class, item.OrderNo,
                        item.Summary,
                    };
                }
            }
            """);
        await using var tenant = new Tenant(log, services => AddListContext(services, assembly.Type("Scaffolded.ScaffoldedContext"), [("CustomerSite", sites.Customer1)]));
        await using var scope = tenant.Scope();
        var context = (ListContext)scope.ServiceProvider.GetRequiredService(assembly.Type("Scaffolded.ScaffoldedContext"));

        await context.ValidateModelAsync();
        Assert.Equal(
            new string?[] { "Title", "Due Date", "Due-Date", "Påmindelse", "Ansvarlig medarbejder på projektet", "class", "Order no.", CrossSites.HostileColumn },
            (string?[])await assembly.RunAsync(context));
    }

    [TenantFact]
    public async Task A_List_with_every_column_type_is_scaffolded_and_read_and_items_are_added_once_the_model_leaves_out_what_the_warning_names()
    {
        (string, Uri)[] siteRoles = [("CustomerSite", sites.Customer1)];

        Assert.Equal(0, await ScaffoldAsync(siteRoles, "Lists/ItColumns=ItColumn", "--system-columns"));

        var warnings = Lines(_error);
        Assert.Equal(
            ["Engagement_x003a_Client Lookup", "Large Calculated (Boolean)", "Picture Thumbnail", "Place Location"],
            warnings.Where(w => w.StartsWith("warning: Column", StringComparison.Ordinal)).Select(w => $"{w.Split('\'')[1]} {w.Split("of type ")[1].Split(',')[0]}").Order(StringComparer.Ordinal));
        var others = warnings.Where(w => !w.StartsWith("warning: Column", StringComparison.Ordinal)).ToList();
        Assert.StartsWith("warning: Entity ItColumn (List Lists/ItColumns in Site Role CustomerSite) cannot be added", others[0]);
        Assert.Equal(
            new[] { "Engagement", "Engagements" }.Select(lookup =>
                $"warning: ItColumn.{lookup} is a field value and no navigation, since its List, Lists/ItEngagements in Site Role CustomerSite, " +
                "is not scaffolded: scaffold it too, with --list \"CustomerSite:Lists/ItEngagements\"."),
            others[1..]);

        var files = WrittenFiles();
        Assert.Contains("<remarks>Required. Choices: <c>Planned</c>, <c>In progress</c>, <c>Closed</c>.</remarks>", files.Single(f => f.Name == "ItColumn.cs").Content);
        var assembly = GeneratedAssembly.Compile(files, """
            using System;
            using System.Linq;
            using System.Threading.Tasks;
            using Scaffolded;
            using SharePoint.Lists;

            internal sealed class WritingContext(ListContextOptions options) : ScaffoldedContext(options)
            {
                protected override void OnModelCreating(ListModelBuilder model)
                {
                    base.OnModelCreating(model);
                    model.Entity<ItColumn>().HasReadOnlyColumn(e => e.Topics).HasReadOnlyColumn(e => e.Engagement).HasReadOnlyColumn(e => e.Engagements);
                }
            }

            internal static class Program
            {
                public static async Task<object> RunAsync(ScaffoldedContext context)
                {
                    var read = await context.ItColumns.Where(c => c.Title == "Every column").SingleAsync();
                    if (context is not WritingContext)
                    {
                        context.ItColumns.Add(new ItColumn { Title = "Refused", Stage = "Planned" });
                        try
                        {
                            await context.SaveChangesAsync();
                        }
                        catch (InvalidOperationException)
                        {
                            return read;
                        }

                        throw new Exception("The item was added.");
                    }

                    // An item like the one read.
                    read.Title = "Added";
                    read.Id = 0;
                    context.ItColumns.Add(read);
                    await context.SaveChangesAsync();
                    return await context.ItColumns.Where(c => c.Title == "Added").SingleAsync();
                }
            }
            """);
        await using var tenant = new Tenant(log, services =>
        {
            AddListContext(services, assembly.Type("Scaffolded.ScaffoldedContext"), siteRoles);
            AddListContext(services, assembly.Type("WritingContext"), siteRoles);
        });
        await using var scope = tenant.Scope();
        var scaffolded = (ListContext)scope.ServiceProvider.GetRequiredService(assembly.Type("Scaffolded.ScaffoldedContext"));
        await scaffolded.ValidateModelAsync();
        var writing = (ListContext)scope.ServiceProvider.GetRequiredService(assembly.Type("WritingContext"));

        dynamic read = await assembly.RunAsync(scaffolded);
        AssertColumns(read);
        Assert.Equal(["AI", "Cloud"], ((IFieldValueCollection)read.Topics).Values.Cast<IFieldTaxonomyValue>().Select(t => t.Label));
        Assert.Equal(1, ((IFieldLookupValue)read.Engagement).LookupId);
        Assert.Equal([1, 2], ((IFieldValueCollection)read.Engagements).Values.Cast<IFieldLookupValue>().Select(l => l.LookupId));
        AssertColumns(await assembly.RunAsync(writing));

        void AssertColumns(dynamic item)
        {
            Assert.Equal("Line 1\nLine 2", ((string)item.Body).ReplaceLineEndings("\n"));
            Assert.Equal((12.5, 99.95m, 3, true), ((double)item.Amount, (decimal)item.Price, (int)item.Quantity, (bool)item.Done));
            Assert.Equal(new DateTime(2026, 5, 4, 13, 30, 0, DateTimeKind.Utc), (DateTime)item.Due);
            Assert.Equal(new DateOnly(2026, 5, 4), (DateOnly)item.Day);
            Assert.Equal("In progress", (string)item.Stage);
            Assert.Equal(("In progress", 25d), ((string)item.StageText, (double)item.Doubled));
            Assert.Equal(["Blue", "Red"], ((IReadOnlyList<string>)item.Tags).Order());
            Assert.Equal(sites.Customer1People[0], (int)item.Owner);
            Assert.Equal(sites.Customer1People.Order(), ((IReadOnlyList<int>)item.Reviewers).Order());
            Assert.Equal(("https://contoso.com/a", "Contoso"), (((IFieldUrlValue)item.Website).Url, ((IFieldUrlValue)item.Website).Description));
            Assert.Equal("Cloud", ((IFieldTaxonomyValue)item.Department).Label);
            Assert.InRange((DateTime)item.Created, DateTime.UtcNow.AddHours(-2), DateTime.UtcNow.AddMinutes(5));
            Assert.True((int)item.Author > 0);
        }
    }

    [TenantFact]
    public async Task Lookups_between_scaffolded_Lists_are_navigations_that_are_included_and_saved_by_id()
    {
        (string, Uri)[] siteRoles = [("CustomerSite", sites.Customer1)];

        Assert.Equal(0, await ScaffoldAsync(siteRoles, "Lists/ItPhases=ItPhase", "Lists/ItEngagements=ItEngagement"));

        Assert.Empty(Lines(_error));
        var assembly = GeneratedAssembly.Compile(WrittenFiles(), """
            using System.Collections.Generic;
            using System.Linq;
            using System.Threading.Tasks;
            using Scaffolded;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(ScaffoldedContext context)
                {
                    var build = await ReadAsync(context, "Build");
                    context.ItPhases.Add(new ItPhase
                    {
                        Title = "Close",
                        _1Kvartal = 2.5,
                        EngagementId = 2,
                        ØnsketEngagementId = 1,
                        EngagementsIds = new[] { 1, 3 },
                        PreviousId = build.Id,
                    });
                    await context.SaveChangesAsync();
                    return new[] { Text(build), Text(await ReadAsync(context, "Close")) };
                }

                private static Task<ItPhase> ReadAsync(ScaffoldedContext context, string title) =>
                    context.ItPhases
                        .Include(p => p.Engagement).Include(p => p.ØnsketEngagement).Include(p => p.Engagements).Include(p => p.Previous)
                        .Where(p => p.Title == title).SingleAsync();

                private static string Text(ItPhase phase) =>
                    $"{phase.Title}: {phase.Engagement?.Title}, {phase.ØnsketEngagement?.ClientNumber}, " +
                    $"{string.Join("+", phase.Engagements!.Select(e => e.Title))} ({string.Join("+", phase.EngagementsIds!)}), {phase.Previous?.Title}, {phase._1Kvartal == 2.5}";
            }
            """);
        await using var tenant = new Tenant(log, services => AddListContext(services, assembly.Type("Scaffolded.ScaffoldedContext"), siteRoles));
        await using var scope = tenant.Scope();
        var context = (ListContext)scope.ServiceProvider.GetRequiredService(assembly.Type("Scaffolded.ScaffoldedContext"));

        await context.ValidateModelAsync();
        Assert.Equal(
            ["Build: Contoso audit, C-002, Contoso audit+Fabrikam setup (1+2), Plan, False", "Close: Fabrikam setup, C-001, Contoso audit+Orphan (1+3), Build, True"],
            (string[])await assembly.RunAsync(context));
    }

    [TenantFact]
    public async Task Lookups_to_Lists_that_are_not_scaffolded_are_field_values_and_the_warnings_name_the_Lists()
    {
        (string, Uri)[] siteRoles = [("CustomerSite", sites.Customer1), ("Hub", sites.Hub)];

        // Client points at the hub's List, which is scaffolded, but which no lookup of the customer Site can follow.
        Assert.Equal(0, await ScaffoldAsync(siteRoles, "CustomerSite:Lists/ItStrays=ItStray", "Hub:Lists/ItClients=ItClient"));

        Assert.Equal(
            [
                $"warning: ItStray.Client is a field value and no navigation, since its List was not found on the Site in Site Role CustomerSite: it is on another Site, was deleted, or you have no access to it. All that is known of it is its id, {await ListIdAsync(sites.Hub, "ItClients")}.",
                "warning: ItStray.Files is a field value and no navigation, since its List, Shared Documents in Site Role CustomerSite, is a document library, which cannot be scaffolded.",
                "warning: ItStray.Phase is a field value and no navigation, since its List, Lists/ItPhases in Site Role CustomerSite, is not scaffolded: scaffold it too, with --list \"CustomerSite:Lists/ItPhases\".",
            ],
            Lines(_error).Where(l => !l.StartsWith("warning: Entity ItStray ", StringComparison.Ordinal)));

        var assembly = GeneratedAssembly.Compile(WrittenFiles());
        await using var tenant = new Tenant(log, services => AddListContext(services, assembly.Type("Scaffolded.ScaffoldedContext"), siteRoles));
        await using var scope = tenant.Scope();
        await ((ListContext)scope.ServiceProvider.GetRequiredService(assembly.Type("Scaffolded.ScaffoldedContext"))).ValidateModelAsync();
    }

    [TenantFact]
    public async Task Two_Sites_are_scaffolded_into_one_List_Context_one_of_them_with_every_visible_List()
    {
        (string, Uri)[] siteRoles = [("Hub", sites.Hub), ("CustomerSite", sites.Customer1)];

        var exitCode = await ScaffoldAsync(siteRoles, "CustomerSite:Lists/It%20orders=ItOrder", "CustomerSite:Lists/ItNotes");

        Assert.Equal(0, exitCode);
        var files = WrittenFiles();

        // Every List the suite made on the hub, other tests' included, and Events, which comes with every new Site: nothing else.
        var names = files.Select(f => Path.GetFileNameWithoutExtension(f.Name)).ToList();
        Assert.Empty(new[] { "Events", "ItClients", "ItNotes", "ItNotes2", "ItOrder", "ItPeople", "ItTickets", "ScaffoldedContext" }.Except(names));
        Assert.All(names, name => Assert.Matches("^(It.+|Events|ScaffoldedContext)$", name));
        var leftOut = Lines(_error).Where(l => l.StartsWith("warning: Site Role Hub: ", StringComparison.Ordinal)).ToList();
        Assert.Equal("warning: Site Role Hub: these document libraries are left out, since they cannot be scaffolded: Shared Documents.", leftOut[0]);
        Assert.Contains("SitePages", leftOut[1]);
        Assert.Contains("_catalogs/users", leftOut[1]);
        Assert.Equal(2, leftOut.Count);

        var assembly = GeneratedAssembly.Compile(files, """
            using System.Linq;
            using System.Threading.Tasks;
            using Scaffolded;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(ScaffoldedContext context)
                {
                    ItClients client = (await context.ItClients.Where(c => c.ClientNumber == "C-002").ToListAsync())[0];
                    ItOrder order = (await context.ItOrders.ToListAsync())[0];
                    return (client.Title, client.Revenue, order.Title);
                }
            }
            """);
        await using var tenant = new Tenant(log, services => AddListContext(services, assembly.Type("Scaffolded.ScaffoldedContext"), siteRoles));
        await using var scope = tenant.Scope();
        var context = (ListContext)scope.ServiceProvider.GetRequiredService(assembly.Type("Scaffolded.ScaffoldedContext"));

        await context.ValidateModelAsync();
        Assert.Equal(("Fabrikam", (double?)250, "Chairs"), await assembly.RunAsync(context));
    }

    [TenantFact]
    public async Task Adding_a_hidden_List_as_the_warning_advises_keeps_every_other_List()
    {
        (string, Uri)[] siteRoles = [("Hub", sites.Hub)];
        Assert.Equal(0, await ScaffoldAsync(siteRoles));
        var before = WrittenFiles().Select(f => f.Name).ToList();
        var warning = Assert.Single(Lines(_error), l => l.Contains("hidden and system Lists"));
        var advised = Regex.Matches(warning, "--list \"([^\"]+)\"").Select(m => m.Groups[1].Value).ToList();
        Assert.Equal(2, advised.Count);

        _error.GetStringBuilder().Clear();
        Assert.Equal(0, await ScaffoldAsync(siteRoles, [.. advised, "--force"]));

        var after = WrittenFiles();
        Assert.Empty(before.Except(after.Select(f => f.Name)));
        Assert.Equal(before.Count + 1, after.Count);
        Assert.Contains($".ToList(\"{advised[1]["Hub:".Length..]}\")", after.Single(f => f.Name == "ScaffoldedContext.cs").Content);
        GeneratedAssembly.Compile(after);
    }

    [TenantFact]
    public async Task Every_Site_and_List_that_cannot_be_scaffolded_is_named_and_no_file_is_written()
    {
        var gone = new Uri(sites.Hub + "-nosuchsite");

        // customer Site 2 is Danish, and so is the name of its document library.
        var exitCode = await ScaffoldAsync(
            [("Gone", gone), ("Hub", sites.Hub), ("CustomerSite", sites.Customer2)],
            "Hub:Lists/NoSuchList", "Hub:Lists", "Hub:shared documents", "Hub:Lists/ItClients", "CustomerSite:Delte dokumenter");

        Assert.NotEqual(0, exitCode);
        Assert.Equal(
            [
                $"error: Site {gone} was not found.",
                $"error: List Lists/NoSuchList on Site {sites.Hub} was not found, or you have no access to it.",
                $"error: List Lists on Site {sites.Hub} was not found, or you have no access to it.",
                $"error: List Shared Documents on Site {sites.Hub} is a document library, which cannot be scaffolded.",
                $"error: List Delte dokumenter on Site {sites.Customer2} is a document library, which cannot be scaffolded.",
            ],
            Lines(_error));
        Assert.False(Directory.Exists(_folder));
    }

    [TenantTheory]
    [InlineData("-nosuchsite", "error: Site {0} was not found.")]
    [InlineData("/Lists/It%20orders/AllItems.aspx", "error: {0} is not the URL of a Site.")]
    public async Task A_Site_that_does_not_exist_gives_an_error_naming_it_and_no_files(string suffix, string expected)
    {
        var site = new Uri(sites.Customer1 + suffix);

        Assert.NotEqual(0, await ScaffoldAsync([("CustomerSite", site)], "Lists/It orders"));

        Assert.Equal(string.Format(expected, site), Assert.Single(Lines(_error)));
        Assert.False(Directory.Exists(_folder));
    }

    /// <summary>Runs the tool as its command line does, signing in with the certificate of <see cref="TenantSettings"/> by its thumbprint.</summary>
    private async Task<int> ScaffoldAsync((string Role, Uri Url)[] siteRoles, params string[] listsAndSwitches)
    {
        await using var tenant = new Tenant(output: null);
        var signIn = tenant.Configuration.GetSection("SignIn");
        var exitCode = await ScaffoldCommand.RunAsync(
            [
                "scaffold",
                .. siteRoles.SelectMany(s => new[] { "--site", $"{s.Role}={s.Url}" }),
                .. listsAndSwitches.SelectMany(a => a.StartsWith("--", StringComparison.Ordinal) ? [a] : new[] { "--list", a }),
                "--context", "ScaffoldedContext",
                "--namespace", "Scaffolded",
                "--output", _folder,
                "--tenant-id", signIn["TenantId"]!,
                "--client-id", signIn["ClientId"]!,
                "--certificate-thumbprint", signIn["CertificateThumbprint"]!,
            ],
            _output,
            _error,
            _ => null,
            SharePointSignIn.With);
        log.WriteLine($"{_output}{_error}");
        Assert.DoesNotContain("eyJ", $"{_output}{_error}");
        return exitCode;
    }

    private static async Task<Guid> ListIdAsync(Uri site, string title)
    {
        await using var tenant = new Tenant(output: null);
        using var context = await tenant.PnPContextAsync(site);
        return (await context.Web.Lists.GetByTitleAsync(title, l => l.Id)).Id;
    }

    private List<ScaffoldedFile> WrittenFiles()
    {
        var files = Directory.GetFiles(_folder).Order(StringComparer.Ordinal).Select(f => new ScaffoldedFile(Path.GetFileName(f), File.ReadAllText(f))).ToList();
        foreach (var file in files)
        {
            log.WriteLine(file.Content);
        }

        return files;
    }

    /// <summary>Registers a List Context whose type is known only at run time, bound to the Sites it was scaffolded from.</summary>
    /// <summary>Registers a List Context of which the type is known only now, bound to these Sites, or to its own if there are none.</summary>
    internal static void AddListContext(IServiceCollection services, Type context, (string Role, Uri Url)[] siteRoles) =>
        typeof(ListContextServiceCollectionExtensions)
            .GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Single(m => m.Name == nameof(ListContextServiceCollectionExtensions.AddListContext) && m.GetParameters().Length == 2)
            .MakeGenericMethod(context)
            .Invoke(null, [services, (Action<ListContextOptions>)(options => Array.ForEach(siteRoles, s => options.BindSiteRole(s.Role, s.Url)))]);

    private static string[] Lines(StringWriter writer) =>
        writer.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries);
}
