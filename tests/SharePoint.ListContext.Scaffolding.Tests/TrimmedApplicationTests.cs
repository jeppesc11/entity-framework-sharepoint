using System.Diagnostics;
using System.Diagnostics.CodeAnalysis;
using System.Reflection;
using System.Xml.Linq;
using Microsoft.Extensions.DependencyInjection;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// An application that is published without the code that .NET does not see it use. The library finds the List Context, the Entities and their properties while
/// the application runs, and so .NET takes them for unused.
/// </summary>
public sealed class TrimmedApplicationTests
{
    /// <summary>With them, .NET warns at the line of the application that calls it. Without, a save can leave out a column with no word of it.</summary>
    [Fact]
    public void The_constructor_of_a_List_Context_and_every_overload_of_AddListContext_warn_an_application_that_is_trimmed_and_one_with_native_AOT()
    {
        var overloads = typeof(ListContextServiceCollectionExtensions).GetMethods(BindingFlags.Public | BindingFlags.Static);
        var constructors = typeof(ListContext).GetConstructors(BindingFlags.NonPublic | BindingFlags.Instance);

        Assert.NotEmpty(overloads);
        Assert.NotEmpty(constructors);
        Assert.All([.. overloads, .. constructors], (MethodBase member) =>
        {
            var trimmed = member.GetCustomAttribute<RequiresUnreferencedCodeAttribute>();
            var native = member.GetCustomAttribute<RequiresDynamicCodeAttribute>();
            AssertSaysWhatToDo(trimmed?.Message, trimmed?.Url);
            AssertSaysWhatToDo(native?.Message, native?.Url);
        });
        Assert.Contains("\n## In a trimmed application\n", Guides.Prose(Guides.Production));
    }

    private static void AssertSaysWhatToDo(string? message, string? url)
    {
        Assert.Contains("TrimMode to partial", message);
        Assert.Contains("JsonSerializerIsReflectionEnabledByDefault to true", message);
        Assert.EndsWith($"/{Guides.Production}#in-a-trimmed-application", url, StringComparison.Ordinal);
    }

    // It takes half a minute, and trimming is the same on every framework that the library is built for.
#if NET10_0
    /// <summary>It has a List Context of the name that the fake SharePoint creates. Nothing in it reads <c>Amount</c>, and nothing sets <c>Title</c>.</summary>
    private const string Application = """"
        using System.Net;
        using Microsoft.Extensions.DependencyInjection;
        using PnP.Core.Model.SharePoint;
        using SharePoint.Lists;
        using SharePoint.Lists.Tests;

        var notes = HttpSharePoint.ListOf(new Guid("11111111-1111-1111-1111-111111111111"), new("Title", FieldType.Text), new("Amount", FieldType.Number));
        var comments = HttpSharePoint.ListOf(new Guid("44444444-4444-4444-4444-444444444444"), new HttpSharePoint.Field("CommentNote", FieldType.Lookup));
        await using var sharePoint = HttpSharePoint.ForListContexts(services =>
        {
            services.AddListContext<NotesContext>();
            services.AddListContext<NotesContext>(configuration: null);
            services.AddListContext<NotesContext>(ServiceLifetime.Singleton);
        });
        sharePoint.Items = $$"""{"_ObjectType_":"SP.ListItem","Id":1,"CommentNote":{{Lookup("7")}},"Note_owshiddenversion":{{Lookup("1")}},"Note_Title":{{Lookup("A note")}}}""";
        sharePoint.Answer = request => request.Method == "POST"
            ? (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":2}""")
            : (HttpStatusCode.OK, request.Url.Contains("Comments") ? comments : notes);
        await using var context = sharePoint.CreateListContext();

        foreach (var comment in await context.Comments.Include(comment => comment.Note).ToListAsync())
        {
            Console.WriteLine($"Read: {comment.Note?.Title}");
        }

        context.Notes.Add(new Note { Amount = 2.5 });
        await context.SaveChangesAsync();
        Console.WriteLine($"Saved: {sharePoint.Batched[^1].Body}");

        static string Lookup(string value) => $$"""{"_ObjectType_":"SP.FieldLookupValue","LookupId":7,"LookupValue":"{{value}}"}""";

        namespace SharePoint.Lists.Tests
        {
            public sealed class Note
            {
                public int Id { get; set; }
                public string? Title { get; set; }
                public double? Amount { get; set; }
            }

            public sealed class NoteComment
            {
                public int Id { get; set; }
                public Note? Note { get; set; }
            }

            public sealed class NotesContext(ListContextOptions options) : ListContext(options)
            {
                public ListSet<Note> Notes { get; set; } = null!;
                public ListSet<NoteComment> Comments { get; set; } = null!;

                protected override void OnModelCreating(ListModelBuilder model)
                {
                    model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite");
                    model.Entity<NoteComment>().ToList("Lists/Comments").InSiteRole("CustomerSite").HasOne(comment => comment.Note).ViaLookup("CommentNote");
                }
            }
        }
        """";

    [Fact]
    public async Task A_trimmed_application_is_warned_at_its_List_Context_and_where_it_calls_AddListContext_and_with_the_settings_of_the_guide_it_includes_and_saves()
    {
        var folder = Directory.CreateTempSubdirectory("listcontext-").FullName;
        try
        {
            await File.WriteAllTextAsync(Path.Combine(folder, "Program.cs"), Application);
            await File.WriteAllTextAsync(Path.Combine(folder, "Trimmed.csproj"), ProjectWith(Assert.Single(Guides.Samples(Guides.Production, "xml"))));

            var published = await RunAsync("dotnet", "publish", Path.Combine(folder, "Trimmed.csproj"), "--output", Path.Combine(folder, "published"));

            var lines = Application.Split('\n');
            var calls = lines.Index().Where(line => line.Item.Contains(".AddListContext<", StringComparison.Ordinal)).Select(line => line.Index + 1).ToList();
            Assert.Equal(3, calls.Count);
            Assert.All(calls, line => Assert.Matches($@"Program\.cs\({line}(,\d+)?\): .*warning IL2026: .*AddListContext.*TrimMode", published));
            var listContext = Assert.Single(lines.Index(), line => line.Item.Contains(" : ListContext(options)", StringComparison.Ordinal)).Index + 1;
            Assert.Matches($@"Program\.cs\({listContext}(,\d+)?\): .*warning IL2026: .*ListContext\.ListContext\(ListContextOptions\).*TrimMode", published);

            var printed = await RunAsync(Path.Combine(folder, "published", OperatingSystem.IsWindows() ? "SharePoint.ListContext.Tests.exe" : "SharePoint.ListContext.Tests"));
            Assert.Equal(["Read: A note", """Saved: {"Title":null,"Amount":2.5}"""], printed.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries));
        }
        finally
        {
            Directory.Delete(folder, recursive: true);
        }
    }

    /// <summary>The version of PnP.Core that this test was built with, as the project files of the repository name it.</summary>
    private static string PnPCoreVersion => typeof(TrimmedApplicationTests).Assembly.GetCustomAttributes<AssemblyMetadataAttribute>().Single(data => data.Key == nameof(PnPCoreVersion)).Value!;

    /// <summary>The project of the application. It takes the library as it was built for this test, and what the library's package would bring along.</summary>
    private static string ProjectWith(string settings)
    {
        var library = XDocument.Load(Path.Combine(Guides.Repository, "src", "SharePoint.ListContext", "SharePoint.ListContext.csproj"));
        var packages = library.Descendants("PackageReference").Where(package => package.Parent!.Attribute("Condition")?.Value.Contains("net10.0", StringComparison.Ordinal) ?? true);
        return $"""
            <Project Sdk="Microsoft.NET.Sdk">
              <PropertyGroup>
                <OutputType>Exe</OutputType>
                <TargetFramework>net10.0</TargetFramework>
                <Nullable>enable</Nullable>
                <ImplicitUsings>enable</ImplicitUsings>
                <UseCurrentRuntimeIdentifier>true</UseCurrentRuntimeIdentifier>
                <PublishTrimmed>true</PublishTrimmed>
                <!-- The fake SharePoint uses what the library has only for its own tests. -->
                <AssemblyName>SharePoint.ListContext.Tests</AssemblyName>
                <PnPCoreVersion>{PnPCoreVersion}</PnPCoreVersion>
              </PropertyGroup>
              {settings}
              <ItemGroup>
                <Compile Include="{Path.Combine(Guides.Repository, "tests", "SharePoint.ListContext.Tests", "HttpSharePoint.cs")}" />
                <Reference Include="{typeof(ListContext).Assembly.Location}" />
                {string.Join('\n', packages)}
              </ItemGroup>
            </Project>
            """;
    }

    private static async Task<string> RunAsync(string program, params string[] arguments)
    {
        using var process = Process.Start(new ProcessStartInfo(program, arguments) { RedirectStandardOutput = true, RedirectStandardError = true })!;
        var errors = process.StandardError.ReadToEndAsync();
        var printed = await process.StandardOutput.ReadToEndAsync();
        await process.WaitForExitAsync();
        Assert.True(process.ExitCode == 0, printed + await errors);
        return printed;
    }
#endif
}
