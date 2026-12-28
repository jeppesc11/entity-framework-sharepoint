using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of a List that requires approval, mapped by hand as the guide to querying does it.</summary>
public sealed class ItNotice
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? ModerationStatus { get; set; }
}

public sealed class ItNoticesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItNotice> Notices { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItNotice>().ToList("Lists/ItNotices").InSiteRole("CustomerSite")
            .HasColumnName(n => n.ModerationStatus, "_ModerationStatus")
            .HasReadOnlyColumn(n => n.ModerationStatus);
}

/// <summary>
/// A List that requires approval, on customer Site 1: which of its items the app gets, which has full control there, and what an Update does to their status.
/// </summary>
/// <remarks>
/// Not verified on a tenant yet, so what the tests expect of SharePoint is a guess: that the app gets every item, that SharePoint takes the filter, that it takes a status by
/// REST, and that an item has to be approved again after any change. Each test writes what it saw before it compares. Until they have run, the guides to querying and saving say
/// that this has not been tried.
/// </remarks>
[Collection(CrossSitesCollection.Name)]
public sealed class ApprovalTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private const int Approved = 0;
    private const int Rejected = 1;
    private const int Pending = 2;

    private static Task? _list;

    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItNoticesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    /// <summary>Makes the List for the first of the tests. If it cannot, every one of them says why.</summary>
    public Task InitializeAsync() => _list ??= AddListAsync();

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_app_with_full_control_gets_every_item_and_the_filter_leaves_only_the_approved_ones()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        await using var context = _tenant.Context<ItNoticesContext>();
        await context.ValidateModelAsync();
        ItNotice approved = new() { Title = "query: approved" }, pending = new() { Title = "query: pending" },
            rejected = new() { Title = "query: rejected" }, changed = new() { Title = "query: changed after it was approved" };
        context.Notices.AddRange([approved, pending, rejected, changed]);
        await context.SaveChangesAsync();
        await PatchAsync(site, approved, $$"""{"OData__ModerationStatus":{{Approved}}}""");
        await PatchAsync(site, rejected, $$"""{"OData__ModerationStatus":{{Rejected}}}""");
        await PatchAsync(site, changed, $$"""{"OData__ModerationStatus":{{Approved}}}""");
        await PatchAsync(site, changed, """{"Title":"query: changed"}""");

        var ours = context.Notices.Where(n => n.Title!.StartsWith("query:")).OrderBy(n => n.Id);
        var read = await ours.ToListAsync();
        foreach (var notice in read)
        {
            output.WriteLine($"{notice.Title}: {notice.ModerationStatus}, and by REST {await StatusAsync(site, notice)}");
        }

        Assert.Equal(
            [(approved.Id, Approved), (pending.Id, Pending), (rejected.Id, Rejected), (changed.Id, Pending)],
            read.Select(n => (n.Id, n.ModerationStatus)));

        var filtered = await context.Notices.Where(n => n.Title!.StartsWith("query:")).Where(n => n.ModerationStatus == 0).ToListAsync();
        output.WriteLine($"With the filter: {string.Join(", ", filtered.Select(n => n.Title))}");
        Assert.Equal([approved.Id], filtered.Select(n => n.Id));
    }

    [TenantTheory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task An_approved_item_has_to_be_approved_again_after_an_Update_which_does_not_write_the_status(bool whole)
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        await using var context = _tenant.Context<ItNoticesContext>();
        var added = new ItNotice { Title = $"update: {whole}", ModerationStatus = Approved };
        context.Notices.Add(added);
        await context.SaveChangesAsync();
        var afterAdd = await StatusAsync(site, added);
        await PatchAsync(site, added, $$"""{"OData__ModerationStatus":{{Approved}}}""");
        var notice = await context.Notices.SingleAsync(n => n.Id == added.Id);
        var afterApproval = notice.ModerationStatus;

        notice.Title += ", changed";
        if (whole)
        {
            context.Notices.Update(notice);
        }
        else
        {
            context.Notices.Update(notice, n => n.Title!);
        }

        await context.SaveChangesAsync();
        var afterUpdate = await StatusAsync(site, notice);

        output.WriteLine($"After the Add {afterAdd}, after the approval {afterApproval}, after the Update {afterUpdate}");
        Assert.Equal((Pending, Approved, Pending), (afterAdd, afterApproval, afterUpdate));
    }

    [TenantFact]
    public async Task The_List_is_scaffolded_with_the_status_and_a_warning()
    {
        await using var scope = _tenant.Scope();

        var code = await new Scaffolder(scope.ServiceProvider.GetRequiredService<IPnPContextFactory>()).ScaffoldAsync(
            [new RequestedSite("CustomerSite", sites.Customer1, [new("Lists/ItNotices", "Notice")])], new ScaffoldOptions("NoticesContext", "Scaffolded"));

        output.WriteLine(code.Files[0].Content);
        Assert.Contains("public int? ModerationStatus { get; set; }", code.Files[0].Content);
        Assert.Contains("requires approval", Assert.Single(code.Warnings));
    }

    /// <summary>Changes an item without the library, which does not write the status. In a batch, with the headers of the library's own writes, to which PnP.Core adds the <c>If-Match: *</c>.</summary>
    private static async Task PatchAsync(PnPContext site, ItNotice notice, string body)
    {
        var headers = new Dictionary<string, string> { ["Accept"] = "application/json;odata=minimalmetadata", ["Content-Type"] = "application/json;odata=minimalmetadata" };
        var batch = site.NewBatch();
        await site.Web.ExecuteRequestBatchAsync(batch, new ApiRequest(HttpMethod.Patch, ApiRequestType.SPORest, ItemUrl(notice), body, headers));
        await site.ExecuteAsync(batch);
    }

    /// <summary>The status that SharePoint's REST API gives.</summary>
    private static async Task<int> StatusAsync(PnPContext site, ItNotice notice)
    {
        var headers = new Dictionary<string, string> { ["Accept"] = "application/json;odata=nometadata" };
        var answer = await site.Web.ExecuteRequestAsync(
            new ApiRequest(HttpMethod.Get, ApiRequestType.SPORest, $"{ItemUrl(notice)}?$select=OData__ModerationStatus", "", headers));
        using var json = JsonDocument.Parse(answer.Response);
        return json.RootElement.GetProperty("OData__ModerationStatus").GetInt32();
    }

    private static string ItemUrl(ItNotice notice) => $"_api/web/lists/getbytitle('ItNotices')/items({notice.Id})";

    private async Task AddListAsync()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var list = await site.Web.Lists.AddAsync("ItNotices", ListTemplateType.GenericList);
        list.EnableModeration = true;
        await list.UpdateAsync();
    }
}
