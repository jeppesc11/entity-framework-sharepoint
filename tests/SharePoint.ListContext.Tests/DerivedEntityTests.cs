using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// C# lets an application register an object of a class derived from an Entity too. It is saved as that Entity, unless its own class, or one between the two, is an Entity with
/// another List: the item with its id there is another one.
/// </summary>
public sealed class DerivedEntityTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private const string HubUrl = "https://contoso.sharepoint.com/sites/hub";

    [Fact]
    public async Task An_instance_of_a_derived_class_is_added_updated_and_deleted_with_its_Item_Version()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Memos").Column("Title", FieldType.Text);
        await using var context = Context(gateway);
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

    /// <summary>What an application can do with a memo in the ListSet of the memos.</summary>
    public static TheoryData<string> Changes => [.. ChangeOf.Keys];

    private static readonly Dictionary<string, Action<ListSet<Memo>, Memo>> ChangeOf = new()
    {
        ["update"] = (memos, memo) => memos.Update(memo),
        ["update named columns"] = (memos, memo) => memos.Update(memo, m => m.Title),
        ["update and overwrite"] = (memos, memo) => memos.Update(memo, m => m.Title, overwrite: true),
        ["update several"] = (memos, memo) => memos.UpdateRange([memo]),
        ["update named columns of several"] = (memos, memo) => memos.UpdateRange([memo], m => m.Title),
        ["recycle"] = (memos, memo) => memos.Remove(memo),
        ["delete"] = (memos, memo) => memos.Remove(memo, permanently: true),
        ["recycle several"] = (memos, memo) => memos.RemoveRange([memo]),
        ["add"] = (memos, memo) => memos.Add(memo),
        ["add named columns"] = (memos, memo) => memos.Add(memo, m => m.Title),
        ["add several"] = (memos, memo) => memos.AddRange([memo]),
    };

    [Theory]
    [MemberData(nameof(Changes))]
    public async Task An_object_that_belongs_to_another_List_is_refused(string change)
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        var minutes = Assert.Single(await context.Minutes.ToListAsync());
        var valid = new Memo { Title = "Valid" };

        context.Memos.Add(valid);
        ChangeOf[change](context.Memos, minutes);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Same(minutes, error.Entity);
        Assert.Null(error.PropertyName);
        Assert.StartsWith("Cannot ", error.Message);
        Assert.EndsWith(
            $"in List Lists/Memos on Site {SiteUrl}: the object is a Minutes, whose items are in List Lists/Minutes on Site {SiteUrl}, where an id is that of another item. It " +
            "belongs to ListSet<Minutes>. The change stays registered, so call DiscardPendingChange(entity) first, and then register it there. If an item of List Lists/Memos is meant, " +
            "register an object of class Memo itself. Nothing was sent.",
            error.Message);
        Assert.Empty(gateway.WriteBatches);

        // What the error says to do.
        context.DiscardPendingChange(minutes);
        context.DiscardPendingChange(valid);
        minutes.Title = "Approved";
        context.Minutes.Update(minutes);
        await context.SaveChangesAsync();
        Assert.Equal(("Memo", "Approved"), (Assert.Single(gateway.ListAt("Lists/Memos").Rows).Values["Title"], Assert.Single(gateway.ListAt("Lists/Minutes").Rows).Values["Title"]));
    }

    /// <summary>The nearest class that the model has says which List it is, and that the Lists of two Sites have one name does not make them one.</summary>
    [Fact]
    public async Task An_object_of_a_class_that_is_no_Entity_belongs_where_the_nearest_one_above_it_does()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;

        context.Memos.Update(new BoardMinutes { Id = 5, Version = 1 });
        var ofAnotherList = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        context.DiscardPendingChange(ofAnotherList.Entity);
        context.Memos.Update(new HubMemo { Id = 5, Version = 1 });
        var ofAnotherSite = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        context.DiscardPendingChange(ofAnotherSite.Entity);
        context.Minutes.Update(new BoardMinutes { Id = 5, Version = 1, Title = "Approved" });
        await context.SaveChangesAsync();

        Assert.Contains("the object is a Minutes, whose items are in List Lists/Minutes", ofAnotherList.Message);
        Assert.Contains($"the object is a HubMemo, whose items are in List Lists/Memos on Site {HubUrl}", ofAnotherSite.Message);
        Assert.Equal("Approved", Assert.Single(gateway.ListAt("Lists/Minutes").Rows).Values["Title"]);
    }

    /// <summary>Such as an Entity with some of the columns, and one derived from it with the others. Only the Site tells that a URL and a title are of one List.</summary>
    [Fact]
    public async Task An_object_whose_two_Entities_have_one_List_is_saved_as_the_one_it_is_registered_as()
    {
        var (gateway, context) = Fake();
        await using var _1 = context;
        FullMemo update = new() { Id = 5, Version = 1, Title = "Renamed", Text = "Not of a Memo" }, add = new() { Title = "Added" };
        var titled = new TitledMemo { Title = "By title" };

        context.Memos.Update(update);
        context.Memos.Add(add);
        context.Memos.Add(titled);
        Assert.Equal(3, await context.SaveChangesAsync());
        context.Memos.Remove(add);
        Assert.Equal(1, await context.SaveChangesAsync());

        var memos = gateway.ListAt("Lists/Memos");
        Assert.Equal(["Renamed", "By title"], memos.Rows.Select(r => r.Values["Title"]));
        Assert.Equal("""{"Title":"Renamed"}""", gateway.WriteBatches.First().Requests[0].Body);
    }

    public class Memo
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? Version { get; set; }
    }

    public sealed class DraftMemo : Memo;

    /// <summary>With a List of its own.</summary>
    public class Minutes : Memo;

    /// <summary>No Entity, but derived from one.</summary>
    public sealed class BoardMinutes : Minutes;

    /// <summary>In a List of the same name on another Site.</summary>
    public sealed class HubMemo : Memo;

    /// <summary>In the List of the memos, with one more of its columns.</summary>
    public sealed class FullMemo : Memo
    {
        public string? Text { get; set; }
    }

    /// <summary>In the List of the memos, which it names by title.</summary>
    public sealed class TitledMemo : Memo;

    /// <summary>The memos and the minutes have an item 5 each.</summary>
    private static (FakeSharePointGateway Gateway, MemosContext Context) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Memos", "All memos").Column("Title", FieldType.Text).Column("Text", FieldType.Text).Row(5, ("Title", "Memo"), ("owshiddenversion", 1));
        gateway.AddList(SiteUrl, "Lists/Minutes").Column("Title", FieldType.Text).Row(5, ("Title", "Minutes"), ("owshiddenversion", 1));
        return (gateway, Context(gateway));
    }

    private static MemosContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).BindSiteRole("Hub", new Uri(HubUrl)).UseGateway(gateway));

    private sealed class MemosContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Memo> Memos { get; set; } = null!;
        public ListSet<Minutes> Minutes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Memo>().ToList("Lists/Memos").InSiteRole("CustomerSite").HasVersion(m => m.Version);
            model.Entity<Minutes>().ToList("Lists/Minutes").InSiteRole("CustomerSite").HasVersion(m => m.Version);
            model.Entity<HubMemo>().ToList("Lists/Memos").InSiteRole("Hub").HasVersion(m => m.Version);
            model.Entity<FullMemo>().ToList("Lists/Memos").InSiteRole("CustomerSite").HasVersion(m => m.Version);
            model.Entity<TitledMemo>().ToListWithTitle("All memos").InSiteRole("CustomerSite").HasVersion(m => m.Version);
        }
    }
}
