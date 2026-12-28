using System.Text.Json.Nodes;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>Lists that require approval: a query may return items that nobody has approved, so the generated model has their status.</summary>
/// <remarks>That SharePoint gives the status and takes the filter is for the integration tests to show: the fake does as it is told.</remarks>
public sealed class ApprovalTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/customer-1";

    private static readonly ScaffoldOptions Options = new("PortalContext", "Contoso.Portal");

    private static readonly ColumnSchema Title = new("Title", "Title", "Text") { FromBaseType = true };

    /// <summary>Whether SharePoint hides the column or not makes no difference: a List that does not require approval has it too.</summary>
    private static readonly ColumnSchema Status = new("_ModerationStatus", "Approval Status", "ModStat") { FromBaseType = true, ReadOnly = true };

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void A_List_that_requires_approval_gets_a_property_that_says_what_its_numbers_mean_and_a_warning_with_the_filter(bool hidden)
    {
        var code = CodeGenerator.Generate([Orders(requiresApproval: true, Title, Status with { Hidden = hidden })], Options);

        Assert.Contains(
            """

                /// <summary>Approval Status</summary>
                /// <remarks>0 is approved, 1 rejected, 2 pending, 3 a draft, and 4 scheduled. It is only read, and never saved.</remarks>
                public int? ModerationStatus { get; set; }

            """.ReplaceLineEndings("\n"),
            code.Files[0].Content);
        Assert.Equal(
            [
                "List Lists/Orders in Site Role CustomerSite requires approval, and queries may return items that are not approved. " +
                "To leave those out, filter with Where(e => e.ModerationStatus == 0).",
            ],
            code.Warnings);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Any_other_List_gives_the_files_it_would_without_the_column_also_with_system_columns(bool systemColumns)
    {
        var options = Options with { SystemColumns = systemColumns };

        var code = CodeGenerator.Generate([Orders(requiresApproval: false, Title, Status)], options);

        Assert.Equal(CodeGenerator.Generate([Orders(requiresApproval: false, Title)], options).Files, code.Files);
        Assert.Empty(code.Warnings);
    }

    [Fact]
    public async Task The_status_is_read_and_compared_and_an_Add_and_a_whole_Update_leave_it_out()
    {
        var orders = Orders(requiresApproval: true, Title, Status);
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, orders.Schema).Rows.Add(
            new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Chairs", ["_ModerationStatus"] = 0, ["owshiddenversion"] = 1 }));
        var assembly = GeneratedAssembly.Compile(CodeGenerator.Generate([orders], Options).Files, """
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    Order order = await context.Orders.Where(e => e.ModerationStatus == 0).SingleAsync();
                    int? status = order.ModerationStatus;
                    order.ModerationStatus = 1;
                    context.Orders.Update(order);
                    context.Orders.Add(new Order { Title = "Desks", ModerationStatus = 0 });
                    await context.SaveChangesAsync();
                    return status!;
                }
            }
            """);
        await using var context = assembly.CreateContext("Contoso.Portal.PortalContext", new ListContextOptions().UseGateway(gateway));

        await context.ValidateModelAsync();
        Assert.Equal(0, await assembly.RunAsync(context));

        Assert.Contains(
            """<Where><Eq><FieldRef Name="_ModerationStatus" /><Value Type="Number">0</Value></Eq></Where>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal(
            [("Update", "Title"), ("Add", "Title")],
            gateway.WriteBatches.SelectMany(batch => batch.Requests).Select(request => request switch
            {
                WriteRequest.Update update => ("Update", ColumnsIn(update.Body)),
                WriteRequest.Add add => ("Add", ColumnsIn(add.Body)),
                _ => (request.GetType().Name, ""),
            }));

        static string ColumnsIn(string body) => string.Join(", ", JsonNode.Parse(body)!.AsObject().Select(column => column.Key));
    }

    /// <summary>Somebody turns approval on for a List whose own column has the name already.</summary>
    [Fact]
    public void The_status_takes_no_name_from_a_column_that_had_it_and_keeps_its_own_when_the_List_is_scaffolded_again()
    {
        var own = new ColumnSchema("ModerationStatus", "Moderation status", "Text");
        var before = CodeGenerator.Generate([Orders(requiresApproval: false, Status, own)], Options);

        var after = CodeGenerator.Generate([Orders(requiresApproval: true, Status, own)], Options, before.Files);
        var again = CodeGenerator.Generate([Orders(requiresApproval: true, Status, own)], Options, after.Files);

        Assert.Contains("public string? ModerationStatus { get; set; }", after.Files[0].Content);
        Assert.Contains("public int? ModerationStatus2 { get; set; }", after.Files[0].Content);
        Assert.Contains(after.Warnings, warning => warning.EndsWith("filter with Where(e => e.ModerationStatus2 == 0).", StringComparison.Ordinal));
        Assert.Equal(after.Files, again.Files);
        GeneratedAssembly.Compile(after.Files);
    }

    /// <summary>Before the tool generated one, a developer who needed the status wrote the property and its mapping.</summary>
    [Fact]
    public async Task The_status_that_a_developer_mapped_goes_on_beside_the_generated_one()
    {
        var orders = Orders(requiresApproval: true, Title, Status);
        const string own = """
            using SharePoint.Lists;

            namespace Contoso.Portal;

            public partial class Order
            {
                /// <summary>Mine.</summary>
                public int? ModerationStatus { get; set; }
            }

            public partial class PortalContext
            {
                partial void OnModelCreatingPartial(ListModelBuilder model) =>
                    model.Entity<Order>().HasColumnName(e => e.ModerationStatus, "_ModerationStatus").HasReadOnlyColumn(e => e.ModerationStatus);
            }
            """;
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, orders.Schema).Rows.Add(
            new SharePointRow(1, new Dictionary<string, object?> { ["Title"] = "Chairs", ["_ModerationStatus"] = 0, ["owshiddenversion"] = 1 }));

        var code = CodeGenerator.Generate([orders], Options, [new ScaffoldedFile("Order.Own.cs", own)]);

        var assembly = GeneratedAssembly.Compile(code.Files, own, """
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context)
                {
                    Order order = await context.Orders.Where(e => e.ModerationStatus == 0 && e.ModerationStatus2 == 0).SingleAsync();
                    context.Orders.Update(order);
                    await context.SaveChangesAsync();
                    return (order.ModerationStatus, order.ModerationStatus2);
                }
            }
            """);
        await using var context = assembly.CreateContext("Contoso.Portal.PortalContext", new ListContextOptions().UseGateway(gateway));
        Assert.Equal(((int?)0, (int?)0), await assembly.RunAsync(context));
    }

    private static SelectedList Orders(bool requiresApproval, params ColumnSchema[] columns)
    {
        var orders = Selected.List("CustomerSite", "Lists/Orders", columns);
        return orders with { EntityName = "Order", Schema = orders.Schema with { RequiresApproval = requiresApproval } };
    }
}
