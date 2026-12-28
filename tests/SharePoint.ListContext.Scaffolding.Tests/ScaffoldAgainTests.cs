using System.Text;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;
using SharePoint.Lists.Tool;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// Running <c>dotnet listcontext scaffold</c> into a folder that already holds files: what it replaces, and that it never
/// touches a developer's own.
/// </summary>
public sealed class ScaffoldAgainTests : IDisposable
{
    private const string CustomerSite = "https://contoso.sharepoint.com/sites/customer-1";
    private const string Hub = "https://contoso.sharepoint.com/sites/hub";

    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"listcontext-{Guid.NewGuid():N}");
    private readonly StringWriter _output = new();
    private readonly StringWriter _error = new();
    private readonly List<ColumnSchema> _columns = [new("Title", "Title", "Text")];

    public ScaffoldAgainTests() => Directory.CreateDirectory(_folder);

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    [Fact]
    public async Task Hand_written_partial_classes_with_a_navigation_and_a_Logical_Relationship_survive_and_still_work()
    {
        const string entity = """
            #pragma warning disable CS1591 // The harness asks for XML comments.
            namespace Contoso.Portal;

            public partial class Order
            {
                public Order? Previous { get; set; }

                public Client? Client { get; set; }
            }

            public class Client
            {
                public int Id { get; set; }

                public string? Number { get; set; }
            }
            """;
        const string context = """
            using SharePoint.Lists;

            namespace Contoso.Portal;

            public partial class PortalContext
            {
                partial void OnModelCreatingPartial(ListModelBuilder model)
                {
                    model.Entity<Client>().ToList("Lists/Clients").InSiteRole("Hub");
                    model.Entity<Order>().HasOne(o => o.Previous).ViaLookup("Previous");
                    model.Entity<Order>().HasOne(o => o.Client).ViaKey(o => o.ClientNumber, c => c.Number);
                }
            }
            """;
        _columns.Add(new ColumnSchema("ClientNumber", "Client number", "Text"));
        Assert.Equal(0, await ScaffoldAsync());
        Write("Order.Relationships.cs", entity);
        Write("PortalContext.Relationships.cs", context);

        // A column was added in SharePoint since.
        _columns.Add(new ColumnSchema("Amount", "Amount", "Number"));
        Assert.Equal(0, await ScaffoldAsync("--force"));

        Assert.Equal(entity, Read("Order.Relationships.cs"));
        Assert.Equal(context, Read("PortalContext.Relationships.cs"));
        var assembly = GeneratedAssembly.Compile(Files().Select(f => new ScaffoldedFile(f, Read(f))), """
            using System.Linq;
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    var orders = await context.Orders.Include(o => o.Previous).Include(o => o.Client).ToListAsync();
                    var order = orders.Single(o => o.Id == 2);
                    return (order.Previous?.Title, order.Client?.Id, order.Amount);
                }
            }
            """);
        var gateway = new FakeSharePointGateway();
        var orders = gateway.AddList(CustomerSite, new ListSchema(Guid.NewGuid(), "Lists/Orders", _columns));
        orders.Columns.Add(new Gateway.ColumnSchema("Previous", FieldType.Lookup, TypeAsString: "Lookup"));
        orders.Rows.Add(new SharePointRow(2, new Dictionary<string, object?>
        {
            ["Title"] = "Chairs again",
            ["Amount"] = 12.5,
            ["ClientNumber"] = "C-7",
            ["Previous"] = new FieldLookupValue(1),
            ["Previous_Title"] = new Projected(1, "Chairs"),
        }));
        gateway.AddList(Hub, new ListSchema(Guid.NewGuid(), "Lists/Clients", [new ColumnSchema("Number", "Number", "Text")])).Rows.Add(
            new SharePointRow(40, new Dictionary<string, object?> { ["Number"] = "C-7" }));
        await using var listContext = assembly.CreateContext(
            "Contoso.Portal.PortalContext",
            new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSite)).BindSiteRole("Hub", new Uri(Hub)).UseGateway(gateway));

        await listContext.ValidateModelAsync();
        Assert.Equal(("Chairs", (int?)40, (double?)12.5), await assembly.RunAsync(listContext));
    }

    [Fact]
    public async Task Without_force_any_existing_file_is_an_error_naming_it_and_nothing_is_written()
    {
        await ScaffoldAsync();
        var before = Read("PortalContext.cs");
        File.Delete(PathOf("Order.cs"));
        _columns.Add(new ColumnSchema("Amount", "Amount", "Number"));

        Assert.NotEqual(0, await ScaffoldAsync());

        Assert.Contains(PathOf("PortalContext.cs"), _error.ToString());
        Assert.Contains("--force", _error.ToString());
        Assert.Equal("", _output.ToString());
        Assert.Equal(["PortalContext.cs"], Files());
        Assert.Equal(before, Read("PortalContext.cs"));
    }

    [Fact]
    public async Task With_force_files_the_tool_generated_are_replaced_whole()
    {
        _columns.Add(new ColumnSchema("ALongColumnNameThatMakesTheOldFileLonger", "Long", "Text"));
        await ScaffoldAsync();
        _columns.RemoveAt(1);

        Assert.Equal(0, await ScaffoldAsync("--force"));

        Assert.Equal("", _error.ToString());
        Assert.Contains(PathOf("Order.cs"), _output.ToString());
        AssertGeneratedAnew("Order.cs", "PortalContext.cs");
    }

    [Theory]
    [InlineData("\r\n", false)]
    [InlineData("\n", true)]
    [InlineData("\r\n", true)]
    public async Task With_force_a_generated_file_is_known_whatever_git_or_an_editor_did_to_its_line_endings_and_encoding(string lineEnding, bool byteOrderMark)
    {
        await ScaffoldAsync();
        await File.WriteAllTextAsync(PathOf("Order.cs"), Read("Order.cs").ReplaceLineEndings(lineEnding), new UTF8Encoding(byteOrderMark));

        Assert.Equal(0, await ScaffoldAsync("--force"));

        AssertGeneratedAnew("Order.cs", "PortalContext.cs");
    }

    public static TheoryData<string, string> NotGeneratedByTheTool => new()
    {
        { "hand-written", "namespace Contoso.Portal;\n\npublic partial class PortalContext { }\n" },
        { "empty", "" },
        { "generated by another tool", "// <auto-generated>\n//     This code was generated by a tool.\n// </auto-generated>\n#nullable enable\n" },
        { "the header after the developer's own code", "// Mine\n" + Header + "\npublic class Mine { }\n" },
        { "the header as part of a longer line", Header + " // mine\n" },
        { "the header cut short", Header[..^20] },
    };

    [Theory]
    [MemberData(nameof(NotGeneratedByTheTool))]
    public async Task With_force_a_file_without_the_generated_header_is_refused_and_nothing_is_written(string what, string mine)
    {
        await ScaffoldAsync();
        var order = Read("Order.cs");
        Write("PortalContext.cs", mine);
        _columns.Add(new ColumnSchema("Amount", "Amount", "Number"));

        Assert.NotEqual(0, await ScaffoldAsync("--force"));

        Assert.True(mine == Read("PortalContext.cs"), what);
        Assert.Equal(order, Read("Order.cs"));
        Assert.Equal(["Order.cs", "PortalContext.cs"], Files());
        Assert.Equal("", _output.ToString());
        Assert.Contains(PathOf("PortalContext.cs"), _error.ToString());
        Assert.DoesNotContain(PathOf("Order.cs"), _error.ToString());
    }

    [Fact]
    public async Task With_force_a_refused_file_keeps_files_that_do_not_exist_yet_from_being_written_too()
    {
        Write("PortalContext.cs", "mine");

        Assert.NotEqual(0, await ScaffoldAsync("--force"));

        Assert.Equal(["PortalContext.cs"], Files());
        Assert.Equal("mine", Read("PortalContext.cs"));
    }

    /// <summary>Where the file system ignores casing, <c>portalcontext.cs</c> is the file to replace; elsewhere it is another file.</summary>
    [Theory]
    [InlineData]
    [InlineData("--force")]
    public async Task A_hand_written_file_differing_only_in_casing_is_never_replaced(params string[] force)
    {
        Write("portalcontext.cs", "mine");
        var sameFile = File.Exists(PathOf("PortalContext.cs"));

        Assert.Equal(sameFile, await ScaffoldAsync(force) != 0);

        Assert.Equal("mine", Read("portalcontext.cs"));
        Assert.Equal(sameFile ? 1 : 3, Files().Count);
    }

    [Theory]
    [InlineData]
    [InlineData("--force")]
    public async Task Two_generated_files_differing_only_in_casing_are_refused(params string[] force)
    {
        Assert.NotEqual(0, await ScaffoldAsync("portalContext", "PortalContext", force));

        Assert.Contains("'portalContext'", _error.ToString());
        Assert.Empty(Files());
    }

    [Fact]
    public async Task With_force_a_generated_file_that_cannot_be_opened_for_writing_keeps_everything_from_being_written()
    {
        if (Machine.MayWriteAnything)
        {
            return;
        }

        await ScaffoldAsync();
        var order = Read("Order.cs");
        File.SetAttributes(PathOf("PortalContext.cs"), FileAttributes.ReadOnly);
        _columns.Add(new ColumnSchema("Amount", "Amount", "Number"));

        try
        {
            Assert.NotEqual(0, await ScaffoldAsync("--force"));
        }
        finally
        {
            File.SetAttributes(PathOf("PortalContext.cs"), FileAttributes.Normal);
        }

        Assert.Equal(order, Read("Order.cs"));
        Assert.Contains("Nothing was written", _error.ToString());
        Assert.Contains(PathOf("PortalContext.cs"), _error.ToString());
    }

    [Fact]
    public async Task Generated_files_that_are_not_generated_any_more_are_reported_and_never_deleted()
    {
        await ScaffoldAsync();
        var order = Read("Order.cs");
        Write("Mine.cs", "// Mine");
        Write("Notes.txt", order);

        Assert.Equal(0, await ScaffoldAsync("Purchase", "PortalContext", "--force"));

        var warning = Assert.Single(_error.ToString().Split(Environment.NewLine, StringSplitOptions.RemoveEmptyEntries));
        Assert.StartsWith($"warning: {PathOf("Order.cs")} ", warning);
        Assert.Equal(["Mine.cs", "Notes.txt", "Order.cs", "PortalContext.cs", "Purchase.cs"], Files());
        Assert.Equal(order, Read("Order.cs"));
    }

    /// <summary>A folder may have a character in its name that ends a line. What follows it would look like a message of its own.</summary>
    [Fact]
    public async Task The_warning_about_a_file_that_is_left_over_is_on_one_line()
    {
        var folder = Path.Combine(_folder, "Model\u2028error");
        await ScaffoldAsync("Order", "PortalContext", "--output", folder);

        Assert.Equal(0, await ScaffoldAsync("Purchase", "PortalContext", "--output", folder, "--force"));

        Assert.StartsWith($"warning: {Path.Combine(_folder, "Model error", "Order.cs")} was generated before", _error.ToString());
    }

    [Fact]
    public async Task A_generated_file_replaced_under_a_name_in_another_casing_is_not_reported_as_left_over()
    {
        await ScaffoldAsync("ORDER", "PortalContext");
        var sameFile = File.Exists(PathOf("Order.cs"));

        Assert.Equal(0, await ScaffoldAsync("--force"));

        Assert.Equal(sameFile, _error.ToString() == "");
    }

    /// <summary>
    /// A file name longer than any file system takes makes the second file fail. The first would be a class without a List Context, and in the way of the command that is mended.
    /// </summary>
    [Fact]
    public async Task If_a_new_file_cannot_be_written_none_is()
    {
        var tooLong = new string('C', 300);

        Assert.Equal(1, await ScaffoldAsync("Order", tooLong));

        Assert.Empty(Files());
        Assert.StartsWith($"error: Nothing was written: {PathOf($"{tooLong}.cs")} could not be created: ", _error.ToString());

        Assert.Equal(0, await ScaffoldAsync());
    }

    /// <summary>
    /// Once the first file is replaced, the old ones cannot be had back. Here somebody has locked where the new content would go, which is past the end of the file, so that it can still
    /// be read. Only Windows keeps others out by that.
    /// </summary>
    [Fact]
    public async Task A_failure_while_replacing_says_which_file_failed_and_which_were_written()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        await ScaffoldAsync();
        _columns.AddRange(Enumerable.Range(1, 2000).Select(i => new ColumnSchema($"Column_{i}", $"Column {i}", "Text")));
        using (var other = new FileStream(PathOf("PortalContext.cs"), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        {
            other.Lock(100_000, 1);

            Assert.Equal(1, await ScaffoldAsync("--force"));
        }

        var error = _error.ToString();
        Assert.StartsWith($"error: Writing {PathOf("PortalContext.cs")} failed, so it may be incomplete: ", error);
        Assert.EndsWith($" Before that, these files were written: {PathOf("Order.cs")}.{Environment.NewLine}", error);
    }

    [Fact]
    public async Task A_failure_with_the_first_file_says_that_none_was_written()
    {
        Assert.NotEqual(0, await ScaffoldAsync(new string('E', 300), "PortalContext"));

        Assert.Empty(Files());
        Assert.Contains("Nothing was written", _error.ToString());
    }

    /// <summary>
    /// The developer's file turns up at an unlucky moment, in many tries: whichever of the two comes first, a file the
    /// developer managed to save is still theirs afterwards.
    /// </summary>
    [Theory]
    [InlineData]
    [InlineData("--force")]
    public async Task A_file_the_developer_saves_while_the_tool_runs_is_never_overwritten(params string[] force)
    {
        for (var i = 0; i < 200; i++)
        {
            foreach (var file in Files())
            {
                File.Delete(PathOf(file));
            }

            if (force.Length > 0)
            {
                await ScaffoldAsync();
            }

            using var start = new Barrier(2);
            var developer = Task.Run(() =>
            {
                Write("mine.tmp", "mine");
                start.SignalAndWait();
                Thread.SpinWait(i * 200);
                try
                {
                    File.Move(PathOf("mine.tmp"), PathOf("PortalContext.cs"), overwrite: force.Length > 0);
                    return true;
                }
                catch (Exception e) when (e is IOException or UnauthorizedAccessException)
                {
                    return false; // The tool's file was there first, or is being written.
                }
            });
            var tool = Task.Run(() =>
            {
                start.SignalAndWait();
                return ScaffoldAsync(force);
            });

            await tool;
            if (await developer)
            {
                Assert.Equal("mine", Read("PortalContext.cs"));
            }
        }
    }

    [Fact]
    public async Task Force_takes_no_value()
    {
        Assert.NotEqual(0, await ScaffoldAsync("--force=hunter2"));

        Assert.Contains("--force", _error.ToString());
        Assert.DoesNotContain("hunter2", _error.ToString());
        Assert.Empty(Files());
    }

    /// <summary>The header as the tool writes it, taken from the spec's files, not from the code that checks it.</summary>
    private const string Header =
        "// <auto-generated>\n" +
        "//     Generated by 'dotnet listcontext scaffold' from SharePoint Lists.\n" +
        "//     Changes made here are lost when the Lists are scaffolded again: put your own code in a partial class.\n" +
        "// </auto-generated>\n" +
        "#nullable enable";

    /// <summary>The files are, byte for byte, what scaffolding into an empty folder gives.</summary>
    private void AssertGeneratedAnew(params string[] files)
    {
        var expected = CodeGenerator.Generate(
            [Selected.List("CustomerSite", "Lists/Orders", _columns) with { EntityName = "Order", Site = new Uri(CustomerSite) }],
            new ScaffoldOptions("PortalContext", "Contoso.Portal"));
        Assert.Equal(files, expected.Files.Select(f => f.Name));
        Assert.All(expected.Files, f => Assert.Equal(Encoding.UTF8.GetBytes(f.Content), File.ReadAllBytes(PathOf(f.Name))));
    }

    private Task<int> ScaffoldAsync(params string[] more) => ScaffoldAsync("Order", "PortalContext", more);

    private Task<int> ScaffoldAsync(string entity, string context, params string[] more)
    {
        _output.GetStringBuilder().Clear();
        _error.GetStringBuilder().Clear();
        return ScaffoldCommand.RunAsync(
            [
                "scaffold",
                "--site", $"CustomerSite={CustomerSite}",
                "--list", $"Lists/Orders={entity}",
                "--context", context,
                "--namespace", "Contoso.Portal",
                .. more.Contains("--output") ? Array.Empty<string>() : ["--output", _folder],
                "--tenant-id", "contoso.onmicrosoft.com",
                "--client-id", "11111111-2222-3333-4444-555555555555",
                "--certificate-thumbprint", "ABCDEF",
                .. more,
            ],
            _output,
            _error,
            _ => null,
            _ => new Scaffolder(new StubReader(_columns)));
    }

    private string PathOf(string file) => Path.Combine(_folder, file);

    private string Read(string file) => File.ReadAllText(PathOf(file));

    private void Write(string file, string content) => File.WriteAllText(PathOf(file), content);

    private List<string> Files() => Directory.GetFiles(_folder).Select(f => Path.GetFileName(f)).Order(StringComparer.Ordinal).ToList();

    private sealed class StubReader(List<ColumnSchema> columns) : ISchemaReader
    {
        public Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<SiteList>>([new SiteList(Guid.NewGuid(), "Lists/Orders")]);

        public Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken) =>
            Task.FromResult<IReadOnlyList<ListSchema>>(lists.Select(l => new ListSchema(l.Id, l.Url, [.. columns])).ToList());
    }
}
