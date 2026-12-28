using System.Net;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// What the guide to files says of doing with PnP.Core what the library does not do: with the real PnP.Core, over a stubbed connection, so this tells what is sent. What SharePoint
/// makes of it is for <c>WhatAChangeSetsOffTests</c> on a tenant.
/// </summary>
public sealed partial class FilesGuideTests
{
    private const string Updated = """{"value":[{"ErrorCode":0,"ErrorMessage":null,"FieldName":"Id","FieldValue":"5","HasException":false}]}""";

    /// <summary>The id of an order that the List no longer has.</summary>
    private const int Gone = 404;

    private static readonly Guid Term = Guid.Parse("91ef9969-e764-40c9-b77c-1db907b40363");

    /// <summary>For each row, by the method it ends in: what the request to SharePoint has in it that makes the change.</summary>
    [Theory]
    [InlineData("SystemUpdateAsync", "Name=\"SystemUpdate\"", ">Closed<")]
    [InlineData("UpdateOverwriteVersionAsync", "Name=\"UpdateOverwriteVersion\"", ">Created<", ">Author<")]
    [InlineData("Items.AddAsync", "/Lists/Orders/2026\"", "\"FieldValue\": \"Chairs\"")]
    [InlineData("order.UpdateAsync", "\"FieldName\": \"Topics\"", "Office|91ef9969-e764-40c9-b77c-1db907b40363;")]
    [InlineData("AttachmentFiles.AddAsync", "The content")]
    [InlineData("BreakRoleInheritanceAsync", "BreakRoleInheritance(copyRoleAssignments=false,clearSubscopes=true)", "addroleassignment(principalid=11,roledefid=1073741826)")]
    public async Task Every_row_of_the_table_sends_the_change_that_it_names(string method, params string[] sent)
    {
        System.Globalization.CultureInfo.CurrentCulture = System.Globalization.CultureInfo.InvariantCulture;
        await using var sharePoint = await SharePointAsync();
        using var context = await sharePoint.CreatePnPContextAsync();
        var list = await context.Web.Lists.GetByServerRelativeUrlAsync($"{HttpSharePoint.Site.AbsolutePath}/Lists/Orders", l => l.Id);
        var order = await list.Items.GetByIdAsync(5);
        var ways = WaysOfPnPCore.Compile();
        Assert.Equal(6, ways.All.Count);
        using var content = new MemoryStream("The content"u8.ToArray());

        await ways.RunAsync(ways.All.Single(way => way.Contains(method, StringComparison.Ordinal)), list, order, 11, new DateTime(2019, 5, 2, 8, 0, 0, DateTimeKind.Utc), Term, content);

        var requests = string.Join('\n', sharePoint.Sent.Concat(sharePoint.SentAs.Select(request => request.Body)));
        Assert.All(sent, words => Assert.Contains(words, requests));
    }

    [Fact]
    public async Task The_sample_changes_each_order_by_itself_and_sends_no_version()
    {
        await using var sharePoint = await SharePointAsync();

        await CloseAsync(sharePoint, 5, 6);

        var updates = SystemUpdates(sharePoint);
        Assert.Equal(["5", "6"], updates.Select(update => ItemIn().Match(update).Groups[1].Value));
        Assert.All(updates, update => Assert.Contains(">Closed<", update));
        Assert.All(updates, update => Assert.DoesNotContain("owshiddenversion", update));
        Assert.Empty(sharePoint.Batched);
    }

    [Fact]
    public async Task The_sample_leaves_out_an_order_that_is_gone()
    {
        await using var sharePoint = await SharePointAsync();

        await CloseAsync(sharePoint, Gone, 6);

        Assert.Equal("6", ItemIn().Match(Assert.Single(SystemUpdates(sharePoint))).Groups[1].Value);
    }

    [Fact]
    public async Task The_sample_stops_at_the_first_order_that_SharePoint_refuses()
    {
        await using var sharePoint = await SharePointAsync();
        sharePoint.RefusesQueriesWith = "The item is gone.";

        await Assert.ThrowsAsync<CsomServiceException>(() => CloseAsync(sharePoint, 5, 6));

        Assert.Single(SystemUpdates(sharePoint));
    }

    private static List<string> SystemUpdates(HttpSharePoint sharePoint) =>
        sharePoint.SentAs.Select(request => request.Body).Where(body => body.Contains("Name=\"SystemUpdate\"", StringComparison.Ordinal)).ToList();

    private static async Task CloseAsync(HttpSharePoint sharePoint, params int[] orders)
    {
        var assembly = GeneratedAssembly.Compile(
            NewApplication.Web(Guides.PackagesIn(Guides.Text(Guides.Readme))),
            [],
            NewApplication.ForEveryFile(NewApplication.ConsoleUsings),
            $"#pragma warning disable CS1591\n{Guides.Samples(Guides.Files, "csharp").Single(sample => sample.Contains("SystemUpdateAsync", StringComparison.Ordinal))}");
        dynamic corrections = Activator.CreateInstance(assembly.Type("Contoso.Sales.OrderCorrections"), sharePoint.Services.GetRequiredService<IPnPContextFactory>())!;
        await (Task)corrections.SetStageAsync(HttpSharePoint.Site, orders, "Closed");
    }

    /// <summary>A SharePoint with a List whose items are all in version 7, and which makes every change.</summary>
    private static async Task<HttpSharePoint> SharePointAsync()
    {
        var list = JsonNode.Parse(HttpSharePoint.ListOf(Guid.NewGuid()))!;
        list["RootFolder"] = new JsonObject { ["ServerRelativeUrl"] = $"{HttpSharePoint.Site.AbsolutePath}/Lists/Orders" };
        var sharePoint = await HttpSharePoint.ConnectAsync(withListContext: false);
        sharePoint.AnswerAlone = path =>
            path.EndsWith("/ValidateUpdateListItem", StringComparison.Ordinal) || path.EndsWith("/AddValidateUpdateItemUsingPath", StringComparison.Ordinal) ? (HttpStatusCode.OK, Updated)
            : path.EndsWith("/items", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, $$"""{"value":[{{ItemAskedFor()}}]}""")
            : path.EndsWith("/RoleDefinitions", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, """{"value":[{"Id":1073741826,"Name":"Read"}]}""")
            : path.Contains("/_api/web/", StringComparison.OrdinalIgnoreCase) ? (HttpStatusCode.OK, list.ToJsonString())
            : null;
        sharePoint.Answer = _ => (HttpStatusCode.OK, """{"odata.null":true}""");
        return sharePoint;

        string ItemAskedFor() =>
            Id().Match(sharePoint.QueryStrings.Last()).Groups[1].Value is var id && id == $"{Gone}" ? "" : $$"""{"Id":{{id}},"Stage":"Planned","owshiddenversion":7}""";
    }

    /// <summary>The id in the filter of a request for one item.</summary>
    [GeneratedRegex(@"\$filter=Id\+eq\+(\d+)", RegexOptions.IgnoreCase)]
    private static partial Regex Id();

    [GeneratedRegex(@":item:(\d+),")]
    private static partial Regex ItemIn();
}
