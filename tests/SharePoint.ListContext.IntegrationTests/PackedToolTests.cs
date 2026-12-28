using System.Diagnostics;
using System.Text.Json;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// The whole path of a developer who has only the packages: install the tool, scaffold, and build an application
/// that reads and saves with the generated model, once per framework the packages support.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class PackedToolTests(CrossSites sites, Packages packages, ITestOutputHelper log) : IClassFixture<Packages>
{
    [TenantTheory]
    [InlineData("net8.0")]
    [InlineData("net10.0")]
    public async Task The_packed_tool_is_installed_and_scaffolds_Sites_for_an_application_that_validates_queries_and_saves(string framework)
    {
        var tool = packages.PathOf($"tool-{framework}");
        await packages.RunAsync(log, "dotnet", ["tool", "install", "SharePoint.ListContext.Tool", "--tool-path", tool, "--framework", framework]);
        await AssertRunsOnAsync(framework, tool);

        // The command a developer types: the dotnet command finds the tool on the PATH.
        var app = Directory.CreateDirectory(packages.PathOf($"app-{framework}")).FullName;
        var signIn = await SignInAsync();
        await packages.RunAsync(
            log,
            "dotnet",
            [
                "listcontext", "scaffold",
                "--site", $"Hub={sites.Hub}",
                "--site", $"CustomerSite={sites.Customer1}",
                "--list", "Hub:Lists/ItClients=ItClient",
                "--list", "CustomerSite:Lists/ItEngagements=ItEngagement",
                "--list", "CustomerSite:Lists/ItPhases=ItPhase",
                "--context", "PackedContext",
                "--namespace", "Packed.Model",
                "--output", Path.Combine(app, "Model"),
                "--tenant-id", signIn["TenantId"],
                "--client-id", signIn["ClientId"],
                "--certificate-thumbprint", signIn["Thumbprint"],
            ],
            new() { ["PATH"] = $"{tool}{Path.PathSeparator}{Environment.GetEnvironmentVariable("PATH")}" });
        Assert.Equal(
            ["ItClient.cs", "ItEngagement.cs", "ItPhase.cs", "PackedContext.cs"],
            Directory.GetFiles(Path.Combine(app, "Model")).Select(Path.GetFileName).Order(StringComparer.Ordinal));

        await WriteApplicationAsync(app, framework, signIn);
        await packages.RunAsync(log, "dotnet", ["build", app]);
        var output = await packages.RunAsync(log, "dotnet", ["run", "--no-build", "--project", app], workingDirectory: app);

        Assert.Equal(
            [
                $"Running on .NET {framework[3..]}",
                "Build: Contoso audit, for Contoso (1500)",
                "Packed: Fabrikam setup, for Fabrikam (250)",
                "Renamed: Fabrikam setup, for Fabrikam (250)",
                "Left: 0",
            ],
            output.Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries));
    }

    /// <summary>The installed command runs on the framework it was installed for, and not on a newer one that is there too.</summary>
    private async Task AssertRunsOnAsync(string framework, string tool)
    {
        var trace = packages.PathOf($"trace-{framework}.txt");
        var help = await packages.RunAsync(
            log,
            Path.Combine(tool, OperatingSystem.IsWindows() ? "dotnet-listcontext.exe" : "dotnet-listcontext"),
            ["--help"],
            new() { ["COREHOST_TRACE"] = "1", ["COREHOST_TRACEFILE"] = trace });

        Assert.Contains("Usage: dotnet listcontext scaffold", help);
        Assert.Contains(Path.Combine("shared", "Microsoft.NETCore.App", framework[3..]), await File.ReadAllTextAsync(trace));
    }

    /// <summary>
    /// An application as the README describes it: it registers the List Context, which knows its Sites, says how to sign in, and adds a
    /// hand-written Logical Relationship.
    /// </summary>
    private static async Task WriteApplicationAsync(string app, string framework, Dictionary<string, string> signIn)
    {
        await File.WriteAllTextAsync(Path.Combine(app, "App.csproj"), $"""
            <Project Sdk="Microsoft.NET.Sdk">
              <PropertyGroup>
                <OutputType>Exe</OutputType>
                <TargetFramework>{framework}</TargetFramework>
                <Nullable>enable</Nullable>
                <TreatWarningsAsErrors>true</TreatWarningsAsErrors>
                <NuGetAudit>false</NuGetAudit>
              </PropertyGroup>
              <ItemGroup>
                <PackageReference Include="SharePoint.ListContext" Version="{Packages.Version}" />
                <PackageReference Include="PnP.Core.Auth" Version="1.18.0" />
                <PackageReference Include="Microsoft.Extensions.Hosting" Version="8.0.1" />
              </ItemGroup>
            </Project>
            """);

        await File.WriteAllTextAsync(Path.Combine(app, "appsettings.json"), JsonSerializer.Serialize(new { SignIn = signIn }));

        await File.WriteAllTextAsync(Path.Combine(app, "Relationships.cs"), """
            using SharePoint.Lists;

            namespace Packed.Model;

            public partial class ItEngagement
            {
                public ItClient? Client { get; set; }
            }

            public partial class PackedContext
            {
                partial void OnModelCreatingPartial(ListModelBuilder model) =>
                    model.Entity<ItEngagement>().HasOne(e => e.Client).ViaKey(e => e.ClientNumber, c => c.ClientNumber);
            }
            """);

        await File.WriteAllTextAsync(Path.Combine(app, "Program.cs"), """
            using System;
            using System.Linq;
            using System.Security.Cryptography.X509Certificates;
            using Microsoft.Extensions.Configuration;
            using Microsoft.Extensions.DependencyInjection;
            using Microsoft.Extensions.Hosting;
            using Microsoft.Extensions.Logging;
            using Packed.Model;
            using PnP.Core.Auth;
            using SharePoint.Lists;

            Console.WriteLine($"Running on .NET {Environment.Version.ToString(2)}");
            var builder = Host.CreateApplicationBuilder(args);
            builder.Logging.ClearProviders();
            var signIn = builder.Configuration.GetSection("SignIn");
            builder.Services.AddPnPCore(options =>
            {
                options.DisableTelemetry = true;
                options.DefaultAuthenticationProvider = new X509CertificateAuthenticationProvider(
                    signIn["ClientId"], signIn["TenantId"], StoreName.My, StoreLocation.CurrentUser, signIn["Thumbprint"]);
            });
            builder.Services.AddListContext<PackedContext>();
            using var host = builder.Build();

            await using var context = host.Services.GetRequiredService<IListContextFactory<PackedContext>>().Create();
            await context.ValidateModelAsync();
            await PrintAsync("Build");

            var phase = new ItPhase { Title = "Packed", EngagementId = 2 };
            context.ItPhases.Add(phase);
            await context.SaveChangesAsync();
            await PrintAsync("Packed");

            phase.Title = "Renamed";
            context.ItPhases.Update(phase);
            await context.SaveChangesAsync();
            await PrintAsync("Renamed");

            context.ItPhases.Remove(phase);
            await context.SaveChangesAsync();
            Console.WriteLine($"Left: {(await context.ItPhases.Where(p => p.Id == phase.Id).ToListAsync()).Count}");

            async System.Threading.Tasks.Task PrintAsync(string title)
            {
                var read = await context.ItPhases
                    .Include(p => p.Engagement).ThenInclude(e => e!.Client)
                    .Where(p => p.Title == title)
                    .SingleAsync();
                Console.WriteLine($"{read.Title}: {read.Engagement!.Title}, for {read.Engagement.Client!.Title} ({read.Engagement.Client.Revenue})");
            }
            """);
    }

    private static async Task<Dictionary<string, string>> SignInAsync()
    {
        await using var tenant = new Tenant(output: null);
        var signIn = tenant.Configuration.GetSection("SignIn");
        return new()
        {
            ["TenantId"] = signIn["TenantId"]!,
            ["ClientId"] = signIn["ClientId"]!,
            ["Thumbprint"] = signIn["CertificateThumbprint"]!,
        };
    }
}

/// <summary>
/// The three packages, packed from the source as it is now into a temporary folder, and what it takes to use them from there
/// only. Nothing is installed for the user, and the user's package cache is neither read, where a package of the same version
/// may be left from another build, nor written.
/// </summary>
public sealed class Packages : IAsyncLifetime
{
    /// <summary>
    /// The version of all three packages. It is higher than any release, since the last one is in the package cache too: packing compares the libraries with it.
    /// </summary>
    public const string Version = "99.0.0";

    private static readonly TimeSpan Patience = TimeSpan.FromMinutes(5);

    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"listcontext-it-{Guid.NewGuid():N}");

    public string PathOf(string name) => Path.Combine(_folder, name);

    public async Task InitializeAsync()
    {
        if (Environment.GetEnvironmentVariable(TenantFactAttribute.Variable) != "1")
        {
            return;
        }

        Directory.CreateDirectory(_folder);

        // The packages come from here and from nowhere else, also if a feed should serve one of the same name.
        await File.WriteAllTextAsync(PathOf("nuget.config"), """
            <configuration>
              <packageSources>
                <clear />
                <add key="packed" value="packages" />
                <add key="nuget.org" value="https://api.nuget.org/v3/index.json" />
              </packageSources>
              <packageSourceMapping>
                <clear />
                <packageSource key="packed">
                  <package pattern="SharePoint.ListContext*" />
                </packageSource>
                <packageSource key="nuget.org">
                  <package pattern="*" />
                </packageSource>
              </packageSourceMapping>
            </configuration>
            """);

        // Built in the temporary folder too: the source's own bin and obj may be in use.
        foreach (var project in new[] { "SharePoint.ListContext", "SharePoint.ListContext.Scaffolding", "SharePoint.ListContext.Tool" })
        {
            await RunAsync(
                log: null,
                "dotnet",
                ["pack", Path.Combine(SourceFolder(), project), "--output", PathOf("packages"), "--artifacts-path", PathOf("artifacts"), $"-p:Version={Version}"]);
            Assert.True(File.Exists(PathOf(Path.Combine("packages", $"{project}.{Version}.nupkg"))), $"{project} {Version} was not packed.");
        }
    }

    public Task DisposeAsync()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }

        return Task.CompletedTask;
    }

    /// <summary>Runs a program in the temporary folder, and returns what it printed. It must succeed without printing an error.</summary>
    public async Task<string> RunAsync(
        ITestOutputHelper? log, string program, string[] arguments, Dictionary<string, string>? environment = null, string? workingDirectory = null)
    {
        var start = new ProcessStartInfo(program, arguments)
        {
            WorkingDirectory = workingDirectory ?? _folder,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        foreach (var (name, value) in new Dictionary<string, string>(environment ?? [])
        {
            ["NUGET_PACKAGES"] = PathOf("cache"),
            ["NUGET_HTTP_CACHE_PATH"] = PathOf("http-cache"),
            ["DOTNET_CLI_HOME"] = PathOf("home"),
            ["DOTNET_CLI_UI_LANGUAGE"] = "en",
            ["DOTNET_CLI_TELEMETRY_OPTOUT"] = "1",
            ["DOTNET_NOLOGO"] = "1",

            // No server goes on running afterwards, with files of the temporary folder open.
            ["MSBUILDDISABLENODEREUSE"] = "1",
            ["DOTNET_CLI_USE_MSBUILD_SERVER"] = "0",
            ["UseSharedCompilation"] = "false",
        })
        {
            start.Environment[name] = value;
        }

        using var process = Process.Start(start)!;
        using var timeout = new CancellationTokenSource(Patience);
        try
        {
            var output = process.StandardOutput.ReadToEndAsync(timeout.Token);
            var error = process.StandardError.ReadToEndAsync(timeout.Token);
            await process.WaitForExitAsync(timeout.Token);
            log?.WriteLine($"> {Path.GetFileName(program)} {arguments[0]}{Environment.NewLine}{await output}{await error}");
            Assert.True(process.ExitCode == 0 && await error == "", $"{program} {arguments[0]} ended with {process.ExitCode}:{Environment.NewLine}{await output}{await error}");
            return await output;
        }
        catch (OperationCanceledException)
        {
            process.Kill(entireProcessTree: true);
            throw new TimeoutException($"{program} {arguments[0]} did not end within {Patience.TotalMinutes} minutes.");
        }
    }

    /// <summary>The repository's <c>src</c> folder, above the folder the tests run in.</summary>
    private static string SourceFolder()
    {
        for (var folder = new DirectoryInfo(AppContext.BaseDirectory); folder is not null; folder = folder.Parent)
        {
            if (File.Exists(Path.Combine(folder.FullName, "SharePoint.ListContext.slnx")))
            {
                return Path.Combine(folder.FullName, "src");
            }
        }

        throw new InvalidOperationException($"The packages are packed from the source, but {AppContext.BaseDirectory} is not inside the repository.");
    }
}
