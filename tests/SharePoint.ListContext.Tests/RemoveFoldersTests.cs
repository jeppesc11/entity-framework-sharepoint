using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Removing a folder or a document set, which takes all that is in it along. A query on a document library returns document sets like files, and nothing in an Entity need tell
/// them apart. So one is deleted for good only if the code says that it is meant.
/// </summary>
public sealed class RemoveFoldersTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private const string DocumentSet = "0x0120D52000A1B2C3D4E5F60718293A4B5C6D7E8F90";
    private const string Document = "0x0101009C6D9B0E3B7F2C4A8E51D0F6A7B8C9D0";

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task To_delete_a_document_set_that_a_query_returned_is_refused_alone_and_among_files_and_nothing_is_sent(bool amongFiles)
    {
        var (gateway, library, context) = Fake();
        await using var _1 = context;
        var contracts = await context.Contracts.ToListAsync();

        context.Contracts.RemoveRange(contracts.Where(c => amongFiles || c.Id == 5), permanently: true);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.StartsWith($"Cannot permanently delete Contract item 5 in List Shared Documents on Site {SiteUrl}: it is a folder or a document set", error.Message);
        Assert.Contains("all its files would be lost", error.Message);
        Assert.Empty(gateway.WriteBatches);
        Assert.Equal([4, 5, 6], library.Rows.Select(r => r.Id));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task With_recursive_it_is_deleted_by_its_version_like_any_other_item(bool amongFiles)
    {
        var (gateway, library, context) = Fake();
        await using var _1 = context;
        var contracts = await context.Contracts.ToListAsync();

        if (amongFiles)
        {
            context.Contracts.RemoveRange(contracts, permanently: true, recursive: true);
        }
        else
        {
            context.Contracts.Remove(contracts[1], permanently: true, recursive: true);
        }

        var sent = await SentAsync(gateway, context);
        Assert.Equal(new WriteRequest.Delete(library.Id, 5, new ItemVersion(3)), sent[amongFiles ? 1 : 0]);
        Assert.Equal(amongFiles ? 3 : 1, sent.Count);
    }

    /// <summary>From there it can be restored, so nothing is asked.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task To_the_recycle_bin_it_goes_like_any_other_item(bool recursive)
    {
        var (gateway, library, context) = Fake();
        await using var _1 = context;

        context.Contracts.RemoveRange(await context.Contracts.ToListAsync(), permanently: false, recursive: recursive);

        Assert.Equal([4, 5, 6], (await SentAsync(gateway, context)).Cast<WriteRequest.Recycle>().Select(r => r.ItemId));
        Assert.Equal([4, 5, 6], library.Recycled.Select(r => r.Id));
    }

    /// <summary>The removal that was refused stays registered, so another one beside it would be refused as well.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task What_the_refusal_says_to_do_deletes_it_or_moves_it_to_the_recycle_bin(bool permanently)
    {
        var (gateway, library, context) = Fake();
        await using var _1 = context;
        var set = (await context.Contracts.ToListAsync())[1];
        context.Contracts.Remove(set, permanently: true);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.EndsWith(
            "Remove(entity, permanently: true, recursive: true) deletes it with all that is in it, and Remove(entity) moves all of that to the recycle bin instead. Nothing was sent. " +
            "The permanent Delete stays registered. To register another change in its place, call DiscardPendingChange(entity) first.",
            error.Message);
        Assert.True(context.DiscardPendingChange(set));
        if (permanently)
        {
            context.Contracts.Remove(set, permanently: true, recursive: true);
        }
        else
        {
            context.Contracts.Remove(set);
        }

        Assert.Equal(
            permanently ? new WriteRequest.Delete(library.Id, 5, new ItemVersion(3)) : new WriteRequest.Recycle(library.Id, 5),
            Assert.Single(await SentAsync(gateway, context)));
    }

    [Fact]
    public async Task The_refusal_of_two_removals_of_one_item_tells_which_of_them_is_recursive()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var set = (await context.Contracts.ToListAsync())[1];

        context.Contracts.Remove(set, permanently: true);
        context.Contracts.Remove(set, permanently: true, recursive: true);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("permanent Delete of Contract and permanent Delete of Contract with recursive: true, registered for one object", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>As one that a form brings back. The id of a content type starts with that of the one it is made from, which is Folder for a document set's.</summary>
    [Theory]
    [InlineData("0x0120")]
    [InlineData("0x0120009C6D9B0E3B7F2C4A8E51D0F6A7B8C9D0")]
    [InlineData("0x0120D520")]
    [InlineData(DocumentSet)]
    public async Task An_object_that_was_not_read_is_refused_if_its_content_type_tells(string contentType)
    {
        var (gateway, library, context) = Fake();
        await using var _1 = context;
        var posted = new TypedContract { Id = 5, Kind = contentType, Version = 3 };

        context.Typed.Remove(posted, permanently: true);
        await AssertRefusedAsync(context, "TypedContract item 5");
        Assert.Empty(gateway.Requests);

        context.DiscardPendingChange(posted);
        context.Typed.Remove(posted, permanently: true, recursive: true);
        Assert.Equal(new WriteRequest.Delete(library.Id, 5, new ItemVersion(3)), Assert.Single(await SentAsync(gateway, context)));
    }

    /// <summary>Item 5 is a document set, but this List Context has not read it, and to ask SharePoint would take a request.</summary>
    [Theory]
    [InlineData(4, "0x0101")]
    [InlineData(4, Document)]
    [InlineData(5, "")]
    [InlineData(5, null)]
    public async Task A_file_and_an_object_that_does_not_tell_what_it_is_are_deleted_as_before(int id, string? contentType)
    {
        var (gateway, library, context) = Fake();
        await using var _1 = context;
        var posted = new TypedContract { Id = id, Kind = contentType, Version = id == 5 ? 3 : 1 };

        context.Typed.Remove(posted, permanently: true);

        Assert.Equal(new WriteRequest.Delete(library.Id, id, new ItemVersion(posted.Version.Value)), Assert.Single(await SentAsync(gateway, context)));
    }

    /// <summary>What the List Context has read as a folder is one whichever object names it, and whatever has become of its columns since.</summary>
    [Theory]
    [InlineData("made by a Select")]
    [InlineData("made of what a Select read")]
    [InlineData("of another Entity")]
    [InlineData("changed and saved")]
    public async Task A_folder_that_was_read_is_refused_whichever_object_names_it(string named)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var set = named switch
        {
            "made by a Select" => (await context.Typed.Select(c => new TypedContract { Id = c.Id, Version = c.Version }).ToListAsync())[1],
            "made of what a Select read" => Made((await context.Typed.Select(c => new { c.Id, c.Version }).ToListAsync())[1].Id),
            "of another Entity" => Made((await context.Contracts.ToListAsync())[1].Id),
            _ => (await context.Typed.ToListAsync())[1],
        };
        if (named == "changed and saved")
        {
            (set.OrderNumber, set.Kind) = ("6", null);
            context.Typed.Update(set, c => c.OrderNumber);
            await context.SaveChangesAsync();
        }

        var sent = gateway.WriteBatches.Count();
        context.Typed.Remove(set, permanently: true);
        await AssertRefusedAsync(context, "TypedContract item 5");
        Assert.Equal(sent, gateway.WriteBatches.Count());

        static TypedContract Made(int id) => new() { Id = id, Version = 3 };
    }

    /// <summary>An id is that of an item in its own List, so folder 5 of the library says nothing of order 5.</summary>
    [Fact]
    public async Task An_item_of_another_List_with_the_id_of_a_folder_is_deleted_as_before()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        await context.Contracts.ToListAsync();
        var order = Assert.Single(await context.Orders.ToListAsync());

        context.Orders.Remove(order, permanently: true);

        Assert.Equal(5, Assert.IsType<WriteRequest.Delete>(Assert.Single(await SentAsync(gateway, context))).ItemId);
    }

    /// <summary>
    /// An In-Memory Join reads the item's own row, and so does the follow-up fetch for what a Server Join does not bring, such as the name of a file or its content type.
    /// </summary>
    [Theory]
    [InlineData(nameof(Order.Contract))]
    [InlineData(nameof(Order.Typed))]
    [InlineData(nameof(Order.Named))]
    [InlineData(nameof(Order.Contracts))]
    public async Task A_folder_that_was_fetched_for_an_Include_is_refused_too(string navigation)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        IListQueryable<Order> orders = navigation switch
        {
            nameof(Order.Contract) => context.Orders.Include(o => o.Contract),
            nameof(Order.Typed) => context.Orders.Include(o => o.Typed),
            nameof(Order.Named) => context.Orders.Include(o => o.Named),
            _ => context.Orders.Include(o => o.Contracts),
        };
        var order = Assert.Single(await orders.ToListAsync());

        if (order.Typed is { } typed)
        {
            context.Typed.Remove(typed, permanently: true);
        }
        else
        {
            context.Contracts.Remove(order.Contract ?? order.Named ?? order.Contracts.Single(), permanently: true);
        }

        await AssertRefusedAsync(context, "Contract item 5");
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>
    /// SharePoint brings columns of an item that it joins, but not what the item is. Its own row tells, also if that comes on a later page, when the caller has the object already.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_folder_that_SharePoint_joined_is_known_only_once_its_own_row_has_come(bool hasCome)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        Filed? folder = null;
        await foreach (var item in context.Filed.Include(f => f.Folder).Take(hasCome ? 2 : 1).AsAsyncEnumerable())
        {
            folder ??= item.Folder;
        }

        context.Filed.Remove(folder!, permanently: true);

        if (hasCome)
        {
            await AssertRefusedAsync(context, "Filed item 2");
        }
        else
        {
            Assert.IsType<WriteRequest.Delete>(Assert.Single(await SentAsync(gateway, context)));
        }
    }

    [Fact]
    public async Task To_know_what_an_item_is_takes_no_column_of_a_query_and_no_request()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;

        context.Contracts.RemoveRange(await context.Contracts.ToListAsync(), permanently: true);
        await AssertRefusedAsync(context, "Contract item 5");

        Assert.Equal(
            ["ID", "owshiddenversion", "FileLeafRef", "OrderNumber"],
            XElement.Parse(Assert.Single(gateway.CamlRequests).ViewXml).Element("ViewFields")!.Elements().Select(f => (string)f.Attribute("Name")!));
        Assert.Equal(3, gateway.Requests.Count); // For the ids of the Lists, the schema of the library, and the query.
    }

    /// <summary>As PnP.Core reads it. SharePoint says it of every item, though no view asks. An answer that did not say it would leave it open.</summary>
    [Theory]
    [InlineData("\"FileSystemObjectType\":1,", true)]
    [InlineData("\"FileSystemObjectType\":0,", false)]
    [InlineData("", false)]
    public async Task Whether_an_item_is_a_folder_comes_with_SharePoints_answer_to_a_query(string type, bool isFolder)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.Items = $$"""{"_ObjectType_":"SP.ListItem",{{type}}"Id":1,"Title":"A","owshiddenversion":3}""";
        await using var context = sharePoint.CreateListContext();
        context.Notes.Remove(Assert.Single(await context.Notes.ToListAsync()), permanently: true);
        sharePoint.Sent.Clear();

        if (isFolder)
        {
            await AssertRefusedAsync(context, "Note item 1");
            Assert.Empty(sharePoint.Sent);
        }
        else
        {
            Assert.Equal(1, await context.SaveChangesAsync());
            Assert.Equal("DELETE", sharePoint.Batched[^1].Method);
        }
    }

    private static async Task AssertRefusedAsync(ListContext context, string item)
    {
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Contains($"{item} in List", error.Message);
        Assert.Contains("it is a folder or a document set, so all its files would be lost", error.Message);
    }

    /// <summary>Saves, and gives what that sent. All of it succeeds.</summary>
    private static async Task<IReadOnlyList<WriteRequest>> SentAsync(FakeSharePointGateway gateway, ListContext context)
    {
        await context.SaveChangesAsync();
        return Assert.Single(gateway.WriteBatches).Requests;
    }

    /// <summary>
    /// A library with files 4 and 6, and document set 5. Order 5 points at the set in three ways. Another List has item 1, which points at the folder that it lies in, 2.
    /// </summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Library, ContractsContext Context) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var library = gateway.AddList(SiteUrl, "Shared Documents")
            .Column("FileLeafRef", FieldType.File)
            .Column("OrderNumber", FieldType.Text)
            .WithContentTypes((Document, "Document"), (DocumentSet, "Document Set"))
            .Row(4, ("FileLeafRef", "contract.docx"), ("OrderNumber", "5"), ("ContentTypeId", Document), ("owshiddenversion", 1))
            .Folder(5, ("FileLeafRef", "Order 5"), ("OrderNumber", "5"), ("ContentTypeId", DocumentSet), ("owshiddenversion", 3))
            .Row(6, ("FileLeafRef", "drawing.pdf"), ("OrderNumber", "5"), ("ContentTypeId", Document), ("owshiddenversion", 1));
        gateway.AddList(SiteUrl, "Lists/Orders")
            .Column("Contract", FieldType.Lookup)
            .Column("Contracts", FieldType.Lookup, allowsMultipleValues: true)
            .Column("ContractName", FieldType.Text)
            .Row(5,
                ("Contract", new FieldLookupValue(5)), ("Contracts", new FieldValueCollection([new FieldLookupValue(5)])), ("ContractName", "Order 5"), ("owshiddenversion", 1));
        gateway.AddList(SiteUrl, "Lists/Filed")
            .Column("Title", FieldType.Text)
            .Column("Folder", FieldType.Lookup)
            .Row(1, ("Title", "In the folder"), ("Folder", new FieldLookupValue(2)), ("Folder_Title", new Projected(2, "Folder")))
            .Folder(2, ("Title", "Folder"), ("Folder", new FieldLookupValue(-1)))
            .PageSize = 1;
        return (gateway, library, new ContractsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    /// <summary>A file of the library, with nothing that tells it from a document set.</summary>
    public sealed class Contract
    {
        public int Id { get; set; }
        public string? FileName { get; set; }
        public string? OrderNumber { get; set; }
    }

    /// <summary>The same with its version, and with its content type in a property that is not called like the column.</summary>
    public sealed class TypedContract
    {
        public int Id { get; set; }
        public string? OrderNumber { get; set; }
        public string? Kind { get; set; }
        public int? Version { get; set; }
    }

    /// <summary>An order that points at a contract by a lookup, by one with several values, and by the contract's name.</summary>
    public sealed class Order
    {
        public int Id { get; set; }
        public Contract? Contract { get; set; }
        public TypedContract? Typed { get; set; }
        public List<Contract> Contracts { get; set; } = [];
        public string? ContractName { get; set; }
        public Contract? Named { get; set; }
    }

    /// <summary>An item of a List with folders, of which a Server Join brings all that is mapped.</summary>
    public sealed class Filed
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Filed? Folder { get; set; }
    }

    private sealed class ContractsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Contract> Contracts { get; set; } = null!;
        public ListSet<TypedContract> Typed { get; set; } = null!;
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Filed> Filed { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Contract>().ToList("Shared Documents").InSiteRole("CustomerSite").HasColumnName(c => c.FileName, "FileLeafRef").HasReadOnlyColumn(c => c.FileName);
            model.Entity<TypedContract>().ToList("Shared Documents").InSiteRole("CustomerSite").HasColumnName(c => c.Kind, "ContentTypeId").HasVersion(c => c.Version);
            model.Entity<Order>()
                .ToList("Lists/Orders")
                .InSiteRole("CustomerSite")
                .HasOne(o => o.Contract).ViaLookup("Contract")
                .HasOne(o => o.Typed).ViaLookup("Contract")
                .HasMany(o => o.Contracts).ViaLookup("Contracts")
                .HasOne(o => o.Named).ViaKey(o => o.ContractName, c => c.FileName);
            model.Entity<Filed>().ToList("Lists/Filed").InSiteRole("CustomerSite").Scope(ListScope.ItemsAndFolders).HasOne(f => f.Folder).ViaLookup("Folder");
        }
    }
}
