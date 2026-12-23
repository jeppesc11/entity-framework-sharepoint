using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>An instance of a class derived from an Entity, which C# lets an application register, is saved as that Entity.</summary>
public sealed class DerivedEntityTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    [Fact]
    public async Task An_instance_of_a_derived_class_is_added_updated_and_deleted_with_its_Item_Version()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Memos").Column("Title", FieldType.Text);
        await using var context = new MemosContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));
        var memo = new DraftMemo { Title = "Draft" };

        context.Memos.Add(memo);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal((1, 1), (memo.Id, memo.Version));

        memo.Title = "Final";
        context.Memos.Update(memo);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(2, memo.Version);

        context.Memos.Remove(memo, permanently: true);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Null(memo.Version);
        Assert.Empty(list.Rows);
        Assert.Equal(
            [
                new WriteRequest.Add(list.Id, """{"Title":"Draft"}"""),
                new WriteRequest.Update(list.Id, 1, new ItemVersion(1), """{"Title":"Final"}"""),
                new WriteRequest.Delete(list.Id, 1, new ItemVersion(2)),
            ],
            gateway.WriteBatches.SelectMany(b => b.Requests));
    }

    public class Memo
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? Version { get; set; }
    }

    public sealed class DraftMemo : Memo;

    private sealed class MemosContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Memo> Memos { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Memo>().ToList("Lists/Memos").InSiteRole("CustomerSite").HasVersion(m => m.Version);
    }
}
