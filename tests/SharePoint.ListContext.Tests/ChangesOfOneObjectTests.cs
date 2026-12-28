using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What becomes of several changes that are registered for one object. What it holds is read when the save runs, so two Updates of it leave nothing in
/// doubt and are one change, and so a Remove takes back an Add that is not saved yet, as Entity Framework has both.
/// </summary>
public sealed class ChangesOfOneObjectTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    /// <summary>How the error ends that refuses an Update.</summary>
    private const string HowToReplaceIt =
        "Nothing was sent. The Update stays registered, and another Update of the object adds to it. To register another change in its place, call DiscardPendingChange(entity) first.";

    [Fact]
    public async Task Two_Updates_are_sent_as_one_change_that_writes_the_columns_of_both()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.ToListAsync())[0];

        (order.Title, order.Stage, order.DueDate) = ("In no Update", "Closed", new DateTime(2027, 1, 31, 0, 0, 0, DateTimeKind.Utc));
        context.Orders.Update(order, o => o.Stage);
        context.Orders.Update(order, o => o.DueDate);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(
            new WriteRequest.Update(list.Id, 5, new ItemVersion(1), """{"Stage":"Closed","DueDate":"2027-01-31T00:00:00Z"}"""),
            Assert.Single(Assert.Single(gateway.WriteBatches).Requests));
    }

    [Fact]
    public async Task The_one_change_is_made_where_the_first_Update_was_registered()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var orders = await context.Orders.ToListAsync();

        context.Orders.Update(orders[0], o => o.Stage);
        context.Orders.Update(orders[1], o => o.Stage);
        context.Orders.Update(orders[0], o => o.Title);
        context.Orders.Update(orders[0], o => o.DueDate);

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(["""{"Title":"Desks","Stage":"Planned","DueDate":null}""", """{"Stage":"Planned"}"""], Sent(gateway).Select(r => r.Body));
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public async Task If_either_Update_names_no_columns_every_column_is_written(bool firstIsWhole, bool secondIsWhole)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.ToListAsync())[0];

        (order.Title, order.Stage) = ("Standing desks", "Closed");
        foreach (var isWhole in new[] { firstIsWhole, secondIsWhole })
        {
            if (isWhole)
            {
                context.Orders.Update(order);
            }
            else
            {
                context.Orders.Update(order, o => o.Stage);
            }
        }

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(
            """{"Title":"Standing desks","Stage":"Closed","DueDate":null}""",
            Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    [Fact]
    public async Task Two_Updates_that_overwrite_are_one_that_overwrites_the_columns_of_both()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var order = new Order { Id = 5, Title = "Standing desks", Stage = "Closed" };

        context.Orders.Update(order, o => o.Stage, overwrite: true);
        context.Orders.Update(order, o => new { o.Stage, o.Title }, overwrite: true);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(
            new WriteRequest.Overwrite(list.Id, 5, """{"Title":"Standing desks","Stage":"Closed"}"""),
            Assert.Single(Assert.Single(gateway.WriteBatches).Requests));
    }

    /// <summary>
    /// An Update of every column leaves these out, and one that names them is refused. So is the change that the two are: left out, what was asked for would be
    /// lost without a word.
    /// </summary>
    [Theory]
    [InlineData(nameof(Order.Created), "maps the system column 'Created'")]
    [InlineData(nameof(Order.Total), "maps Calculated column 'Total', which is read-only")]
    [InlineData(nameof(Order.Remarks), "maps Optional Column 'Remarks', which the List lacks on this Site, so it cannot be written")]
    [InlineData(nameof(Order.ContentTypeId), "holds no content type, and an item always has one")]
    public async Task A_column_that_cannot_be_written_as_named_is_refused_also_if_the_other_Update_names_none(string named, string refusal)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.ToListAsync())[0];
        Action whole = () => context.Orders.Update(order), naming = () => context.Orders.Update(order, named switch
        {
            nameof(Order.Created) => o => o.Created,
            nameof(Order.Total) => o => o.Total,
            nameof(Order.Remarks) => o => o.Remarks,
            _ => o => o.ContentTypeId,
        });

        foreach (var updates in new[] { whole + naming, naming + whole })
        {
            updates();
            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

            Assert.Contains($"'Order.{named}' {refusal}", error.Message);
            Assert.EndsWith(HowToReplaceIt, error.Message);
            context.DiscardPendingChange(order);
        }

        Assert.Empty(gateway.WriteBatches);
        whole();
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    /// <summary>
    /// The object lacks what SharePoint gave the columns that its Add did not name, so an Update of every column is refused, and the error says to name those to send.
    /// That alone does not help, since the one that was refused is still registered, and the two are one.
    /// </summary>
    [Fact]
    public async Task An_Update_that_was_refused_is_replaced_by_doing_what_the_error_says()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var order = new Order { Title = "Benches" };
        context.Orders.Add(order, o => o.Title);
        await context.SaveChangesAsync();
        order.Stage = "Planned";
        context.Orders.Update(order);
        await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        context.Orders.Update(order, o => o.Stage);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Name the columns to send", error.Message);
        Assert.EndsWith(HowToReplaceIt, error.Message);
        Assert.True(context.DiscardPendingChange(order));
        context.Orders.Update(order, o => o.Stage);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(new WriteRequest.Update(list.Id, 8, new ItemVersion(1), """{"Stage":"Planned"}"""), Sent(gateway).Last());
    }

    /// <summary>
    /// What the error advises is another change of the same object, which would be refused beside the one that is still registered. Each: the change that is refused, what the
    /// error says to do instead, and that.
    /// </summary>
    private static readonly Dictionary<string, (Order Order, Action<ListSet<Order>, Order> Refused, string Advice, Action<ListSet<Order>, Order> Instead)> Replacements = new()
    {
        ["an Update without an id"] = (new() { Title = "Benches" }, (orders, order) => orders.Update(order), "Add it to create the item", (orders, order) => orders.Add(order)),
        ["an Add with an id"] =
            (new() { Id = 5, Title = "Benches" }, (orders, order) => orders.Add(order), "Update the Entity instead", (orders, order) => orders.Update(order, o => o.Title, overwrite: true)),
        ["a permanent Remove without a version"] =
            (new() { Id = 5 }, (orders, order) => orders.Remove(order, permanently: true), "recycle the item with Remove(entity)", (orders, order) => orders.Remove(order)),
        ["an Update without a version"] =
            (new() { Id = 5, Title = "Benches" }, (orders, order) => orders.Update(order, o => o.Title), "pass overwrite: true", (orders, order) => orders.Update(order, o => o.Title, overwrite: true)),
    };

    public static TheoryData<string> WhatIsReplaced => [.. Replacements.Keys];

    [Theory]
    [MemberData(nameof(WhatIsReplaced))]
    public async Task What_an_error_advises_instead_is_saved_by_doing_all_that_it_says(string refused)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var (order, register, advice, instead) = Replacements[refused];
        register(context.Orders, order);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains(advice, error.Message);
        Assert.Contains(" stays registered", error.Message);
        Assert.EndsWith("To register another change in its place, call DiscardPendingChange(entity) first.", error.Message);
        Assert.Empty(gateway.WriteBatches);
        Assert.True(context.DiscardPendingChange(order));
        instead(context.Orders, order);
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    /// <summary>An overwrite leaves the version unknown, though this List Context has read the object.</summary>
    [Fact]
    public async Task After_an_overwrite_the_error_says_to_read_the_item_again()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.ToListAsync())[0];
        context.Orders.Update(order, o => o.Stage, overwrite: true);
        await context.SaveChangesAsync();
        context.Orders.Update(order, o => o.Stage);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Read the item, again if this List Context has read it before, and update the object that this gives", error.Message);
        context.DiscardPendingChange(order);
        context.Orders.Update((await context.Orders.FindAsync(5))!, o => o.Stage);
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Remove_takes_back_an_Add_that_is_not_saved_yet_and_the_other_changes_are_saved(bool permanently)
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var benches = new Order { Title = "Benches" };

        context.Orders.Add(new Order { Title = "Tables" });
        context.Orders.Add(benches);
        context.Orders.Remove(new Order { Id = 6 });
        context.Orders.Remove(benches, permanently);

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(
            [new WriteRequest.Add(list.Id, """{"Title":"Tables","Stage":null,"DueDate":null}"""), new WriteRequest.Recycle(list.Id, 6)],
            Assert.Single(gateway.WriteBatches).Requests);
        Assert.Equal(0, benches.Id);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task An_Update_after_one_that_failed_is_one_change_with_it_also_if_it_was_registered_while_that_save_ran(bool whileItRan)
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.ToListAsync())[0];
        (order.Title, order.Stage) = ("Standing desks", "Closed");
        context.Orders.Update(order, o => o.Title);
        list.RefusesChange = _ => new SharePointError(400, null, "Refused.");
        gateway.OnWriteBatch = whileItRan ? _ => context.Orders.Update(order, o => o.Stage) : null;
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        (list.RefusesChange, gateway.OnWriteBatch) = (null, null);
        if (!whileItRan)
        {
            context.Orders.Update(order, o => o.Stage);
        }

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["""{"Title":"Standing desks"}""", """{"Title":"Standing desks","Stage":"Closed"}"""], Sent(gateway).Select(r => r.Body));
    }

    /// <summary>In one save, an Update or a Remove would be refused beside the Update, and beside the Add the Update would be.</summary>
    [Theory]
    [InlineData("Add", "Update")]
    [InlineData("Add", "Remove")]
    [InlineData("Update", "Update")]
    [InlineData("Update", "Remove")]
    public async Task What_is_registered_for_an_object_while_a_save_carries_out_its_change_is_for_the_next_save(string first, string second)
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var order = first == "Add" ? new Order() : (await context.Orders.ToListAsync())[0];
        (order.Title, order.Stage) = ("Benches", "Closed");
        if (first == "Add")
        {
            context.Orders.Add(order, o => o.Title);
        }
        else
        {
            context.Orders.Update(order, o => o.Title);
        }

        gateway.OnWriteBatch = _ =>
        {
            gateway.OnWriteBatch = null;
            if (second == "Remove")
            {
                context.Orders.Remove(order);
            }
            else
            {
                context.Orders.Update(order, o => o.Stage);
            }
        };

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("""{"Title":"Benches"}""", Assert.Single(Sent(gateway)).Body);
        Assert.Equal(1, await context.SaveChangesAsync());

        var (id, version) = first == "Add" ? (8, 1) : (5, 2);
        Assert.Equal(
            second == "Remove" ? new WriteRequest.Recycle(list.Id, id) : new WriteRequest.Update(list.Id, id, new ItemVersion(version), """{"Stage":"Closed"}"""),
            Sent(gateway).Last());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Remove_takes_back_an_Add_that_SharePoint_refused_also_if_it_was_registered_while_that_save_ran(bool whileItRan)
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var benches = new Order { Title = "Benches" };
        context.Orders.Add(benches);
        list.RefusesAdd = _ => new SharePointError(400, null, "Refused.");
        gateway.OnWriteBatch = whileItRan ? _ => context.Orders.Remove(benches) : null;
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        (list.RefusesAdd, gateway.OnWriteBatch) = (null, null);
        if (!whileItRan)
        {
            context.Orders.Remove(benches);
        }

        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Single(gateway.WriteBatches);
    }

    /// <summary>Such an Add would be refused, since SharePoint gives a new item its id. It is what the Remove is about all the same, and not the item, as Entity Framework has it.</summary>
    [Fact]
    public async Task Remove_takes_back_an_Add_of_an_object_that_has_an_id_and_leaves_the_item_with_that_alone()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var copy = new Order { Id = 5, Title = "Desks" };

        context.Orders.Add(copy);
        context.Orders.Remove(copy);

        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Empty(gateway.Requests);
        Assert.Equal([5, 6, 7], list.Rows.Select(r => r.Id));
    }

    /// <summary>Two Adds of an object are refused, and so is an Update beside its Add. But once it is removed, nothing of it is left to be sent.</summary>
    [Theory]
    [InlineData("Add")]
    [InlineData("Update")]
    public async Task Remove_takes_back_all_that_was_registered_since_the_Add(string since)
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var benches = new Order { Title = "Benches" };

        context.Orders.Add(benches);
        if (since == "Add")
        {
            context.Orders.Add(benches);
        }
        else
        {
            context.Orders.Update(benches);
        }

        context.Orders.Remove(benches);

        Assert.Equal(0, await context.SaveChangesAsync());
        Assert.Empty(gateway.Requests);
    }

    /// <summary>The object is an item by then, so taking back only the second Add would leave that in the List, without a word.</summary>
    [Fact]
    public async Task Remove_that_takes_back_a_second_Add_registered_while_the_first_is_saved_removes_the_item_of_the_first()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var benches = new Order { Title = "Benches" };
        context.Orders.Add(benches);
        gateway.OnWriteBatch = _ =>
        {
            gateway.OnWriteBatch = null;
            context.Orders.Add(benches);
            context.Orders.Remove(benches);
        };

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(1, await context.SaveChangesAsync());

        Assert.Equal(new WriteRequest.Recycle(list.Id, 8), Sent(gateway).Last());
        Assert.Equal([5, 6, 7], list.Rows.Select(r => r.Id));
    }

    /// <summary>The object is an item already, so it is not clear that nothing is to become of that.</summary>
    [Fact]
    public async Task Remove_does_not_take_back_an_Add_of_an_object_that_was_updated_before()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var order = (await context.Orders.ToListAsync())[0];
        var requests = gateway.Requests.Count;

        context.Orders.Update(order);
        context.Orders.Add(order);
        context.Orders.Remove(order);

        await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        Assert.Equal(requests, gateway.Requests.Count);
    }

    /// <summary>What is dropped, by Discard or a Remove that takes back an Add, leaves the others where they were registered, and what is registered later finds its first Update there.</summary>
    [Fact]
    public async Task What_is_dropped_leaves_the_other_changes_in_their_order_and_to_be_joined()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var orders = await context.Orders.ToListAsync();
        var benches = new Order { Title = "Benches" };
        context.Orders.Update(orders[0], o => o.Title);
        context.Orders.Add(benches);
        context.Orders.Update(orders[1], o => o.Title);
        context.Orders.Update(orders[2], o => o.Title);

        Assert.True(context.DiscardPendingChange(orders[0]));
        Assert.False(context.DiscardPendingChange(orders[0]));
        context.Orders.Remove(benches);
        context.Orders.Update(orders[2], o => o.Stage);
        context.Orders.Update(orders[0], o => o.Stage);
        context.Orders.Update(orders[1], o => o.Stage);
        context.Orders.Update(orders[0], o => o.DueDate);

        Assert.Equal(3, await context.SaveChangesAsync());
        Assert.Equal(
            ["""{"Title":"Chairs","Stage":"Planned"}""", """{"Title":"Lamps","Stage":"Planned"}""", """{"Stage":"Planned","DueDate":null}"""],
            Sent(gateway).Select(r => r.Body));

        context.Orders.Update(orders[0], o => o.Title);
        Assert.True(context.DiscardPendingChange(orders[0]));
        Assert.Equal(0, await context.SaveChangesAsync());
    }

    [Fact]
    public async Task An_object_whose_Add_was_taken_back_can_be_added_again()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var benches = new Order { Title = "Benches" };

        context.Orders.Add(benches);
        context.Orders.Remove(benches);
        Assert.False(context.DiscardPendingChange(benches)); // Nothing is registered for it.
        context.Orders.Add(benches);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(8, benches.Id);
        Assert.Equal("Benches", list.Rows.Last().Values["Title"]);
        Assert.Single(Sent(gateway));
    }

    /// <summary>Of two objects that hold the same, only the one that is removed is taken back, and one that was changed in between is still the same.</summary>
    [Fact]
    public async Task Changes_are_of_one_object_by_what_it_is_and_not_by_what_it_holds()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        Order one = new() { Title = "Benches" }, other = new() { Title = "Benches" }, read = (await context.Orders.ToListAsync())[0];
        Assert.Equal(one, other);

        context.Orders.Add(one);
        context.Orders.Add(other);
        context.Orders.Remove(other);
        context.Orders.Update(read, o => o.Title);
        read.Stage = "Closed";
        context.Orders.Update(read, o => o.Stage);

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal((8, 0), (one.Id, other.Id));
        Assert.Equal("""{"Title":"Desks","Stage":"Closed"}""", Sent(gateway).Last().Body);
    }

    /// <summary>C# lets an object of a derived class be registered as its base class too, which may have a List of its own: those are two items with one id.</summary>
    [Fact]
    public async Task Changes_of_an_object_as_two_Entities_are_never_one()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        RushedOrder read = Assert.Single(await context.Rushed.ToListAsync()), added = new() { Title = "Benches" };
        var requests = gateway.Requests.Count;

        context.Orders.Update(read, o => o.Stage);
        context.Rushed.Update(read, o => o.Stage);
        var updates = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());
        context.DiscardPendingChange(read);
        context.Orders.Add(added);
        context.Rushed.Remove(added);
        var addAndRemove = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Update of Order and Update of RushedOrder, registered for one object", updates.Message);
        Assert.Contains("Add of Order and Recycle of RushedOrder, registered for one object", addAndRemove.Message);
        Assert.Equal(requests, gateway.Requests.Count);
    }

    private static IEnumerable<WriteRequest> Sent(FakeSharePointGateway gateway) => gateway.WriteBatches.SelectMany(b => b.Requests);

    /// <summary>Orders 5, 6 and 7, none of them changed since it was added.</summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, OrdersContext Context) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Orders")
            .Column("Title", FieldType.Text)
            .Column("Stage", FieldType.Text)
            .Column("DueDate", FieldType.DateTime)
            .Column("Created", FieldType.DateTime, readOnlyField: true)
            .Column("Total", FieldType.Calculated)
            .WithContentTypes(("0x01000BA83F2F53375E4093EF91345230A0DD", "Item"))
            .Row(5, ("Title", "Desks"), ("Stage", "Planned"), ("owshiddenversion", 1))
            .Row(6, ("Title", "Chairs"), ("Stage", "Planned"), ("owshiddenversion", 1))
            .Row(7, ("Title", "Lamps"), ("Stage", "Planned"), ("owshiddenversion", 1));
        gateway.AddList(SiteUrl, "Lists/RushedOrders").Column("Title", FieldType.Text).Column("Stage", FieldType.Text)
            .Row(5, ("Title", "Rushed"), ("Stage", "Planned"), ("owshiddenversion", 1));
        return (gateway, list, new OrdersContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    /// <summary>
    /// The first Update was made of what the object was read as. Once that is outdated, and the object has got the new version to save one column of it, the others would overwrite
    /// what somebody else has saved, and the version would let them pass. So it is after every save that did not save the Update, whatever stopped it.
    /// </summary>
    [Theory]
    [InlineData("a Version Conflict", true)]
    [InlineData("a Version Conflict", false)]
    [InlineData("a refusal of SharePoint's", true)]
    [InlineData("a refusal of the library's", true)]
    [InlineData("a batch that never left", true)]
    public async Task An_Update_that_was_not_saved_is_not_one_with_another_once_the_object_is_outdated(string why, bool hasNewVersion)
    {
        var (gateway, list, _) = Fake();
        await using var context = new VersionedOrdersContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));
        var order = (await context.Orders.FindAsync(5))!;
        var wrong = new VersionedOrder { Id = 6 };
        order.Stage = "Closed";
        context.Orders.Update(order);
        if (why == "a batch that never left")
        {
            gateway.OnWriteBatch = _ => throw new WriteBatchNotSentException(new HttpRequestException("No connection."));
        }
        else if (why == "a refusal of SharePoint's")
        {
            list.RefusesChange = _ => new SharePointError(400, null, "Refused.");
        }
        else if (why == "a refusal of the library's")
        {
            context.Orders.Update(wrong);
        }
        else
        {
            list.ChangeElsewhere(5, ("Title", "Tables"));
        }

        await Assert.ThrowsAnyAsync<Exception>(() => context.SaveChangesAsync());
        (list.RefusesChange, gateway.OnWriteBatch) = (null, null);
        context.DiscardPendingChange(wrong);
        if (why != "a Version Conflict")
        {
            list.ChangeElsewhere(5, ("Title", "Tables"));
        }

        if (hasNewVersion)
        {
            order.Version = 2;
        }

        context.Orders.Update(order, o => o.Stage);
        var batches = gateway.WriteBatches.Count();
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains(
            (why == "a Version Conflict" ? "The first was refused as a Version Conflict" : "A save has tried the first, and the object has got another Item Version since") +
            ", so what the first writes may be outdated. ",
            error.Message);
        Assert.Contains("DiscardPendingChange(entity) drops all that is registered for the object: call it, ", error.Message);
        await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync()); // The refusal leaves them two.
        Assert.Equal(batches, gateway.WriteBatches.Count());

        context.DiscardPendingChange(order);
        order.Version = 2;
        context.Orders.Update(order, o => o.Stage);
        await context.SaveChangesAsync();
        Assert.Equal(("Tables", "Closed"), (list.Rows[0].Values["Title"], list.Rows[0].Values["Stage"]));
    }

    /// <summary>It goes by no version, and is to be written whatever the item holds by now.</summary>
    [Fact]
    public async Task An_overwrite_that_was_not_saved_is_one_with_another_whatever_version_the_object_has()
    {
        var (gateway, list, _) = Fake();
        await using var context = new VersionedOrdersContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));
        var order = (await context.Orders.FindAsync(5))!;
        (order.Title, order.Stage) = ("Benches", "Closed");
        context.Orders.Update(order, o => o.Title, overwrite: true);
        list.RefusesChange = _ => new SharePointError(400, null, "Refused.");
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        list.RefusesChange = null;

        order.Version = 2;
        context.Orders.Update(order, o => o.Stage, overwrite: true);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("""{"Title":"Benches","Stage":"Closed"}""", Sent(gateway).Last().Body);
    }

    /// <summary>The id is read when the save runs, like all that an object holds, so one change would be left, for the last of the items, and nobody told of the others.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task One_object_registered_as_several_items_is_refused_and_a_new_object_for_each_is_saved(bool overwrite)
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var one = new Order { Stage = "Closed" };
        foreach (var id in new[] { 5, 6, 7 })
        {
            one.Id = id;
            context.Orders.Update(one, o => o.Stage, overwrite);
        }

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains(
            "registered for one object. It had the id 5 at the first and the id 6 at the second, and one object is one item, so make a new object for each item. " +
            "One save makes one change per item. DiscardPendingChange(entity) drops all that is registered for the object: call it, ",
            error.Message);
        Assert.Empty(gateway.WriteBatches);

        context.DiscardPendingChange(one);
        context.Orders.UpdateRange(new[] { 5, 6, 7 }.Select(id => new Order { Id = id, Stage = "Closed" }), o => o.Stage, overwrite: true);
        Assert.Equal(3, await context.SaveChangesAsync());
        Assert.All(list.Rows, row => Assert.Equal("Closed", row.Values["Stage"]));
    }

    /// <summary>The Remove is of an item that is there, and not of the one that the Add would have made.</summary>
    [Fact]
    public async Task Remove_takes_back_no_Add_of_an_object_that_has_been_given_an_id_since()
    {
        var (gateway, _, context) = Fake();
        await using var _1 = context;
        var order = new Order { Title = "Benches" };
        context.Orders.Add(order);
        order.Id = 5;
        context.Orders.Remove(order);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("It had no id at the first and the id 5 at the second", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    /// <summary>An Update without an id is for no item yet, so nothing is in doubt once it has one. The save under way gives the object of an Add its id.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task Two_Updates_are_one_also_if_the_object_got_its_id_between_them(bool fromASave)
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;
        var order = new Order { Title = "Benches", Stage = "Closed" };
        if (fromASave)
        {
            context.Orders.Add(order, o => o.Title);
            gateway.OnWriteBatch = _ => context.Orders.Update(order, o => o.Title);
            await context.SaveChangesAsync();
            gateway.OnWriteBatch = null;
        }
        else
        {
            context.Orders.Update(order, o => o.Title, overwrite: true);
            order.Id = 5;
        }

        context.Orders.Update(order, o => o.Stage, overwrite: !fromASave);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("""{"Title":"Benches","Stage":"Closed"}""", Sent(gateway).Last().Body);
        Assert.Equal(("Benches", "Closed"), (list.Rows[fromASave ? 3 : 0].Values["Title"], list.Rows[fromASave ? 3 : 0].Values["Stage"]));
    }

    /// <summary>An order that carries its version.</summary>
    public sealed class VersionedOrder
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public int? Version { get; set; }
    }

    private sealed class VersionedOrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<VersionedOrder> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<VersionedOrder>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasVersion(o => o.Version);
    }

    /// <summary>Two orders that hold the same are equal, as two of a record are.</summary>
    public class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public DateTime? DueDate { get; set; }
        public DateTime? Created { get; set; }

        /// <summary>SharePoint calculates it.</summary>
        public double? Total { get; set; }

        /// <summary>For an Optional Column, which the List here lacks.</summary>
        public string? Remarks { get; set; }
        public string? ContentTypeId { get; set; }

        public override bool Equals(object? obj) => obj is Order other && (Id, Title, Stage) == (other.Id, other.Title, other.Stage);

        public override int GetHashCode() => HashCode.Combine(Id, Title, Stage);
    }

    /// <summary>An order in a List of its own.</summary>
    public sealed class RushedOrder : Order;

    private sealed class OrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<RushedOrder> Rushed { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("CustomerSite").HasOptionalColumn(o => o.Remarks);
            model.Entity<RushedOrder>().ToList("Lists/RushedOrders").InSiteRole("CustomerSite")
                .Ignore(o => o.DueDate).Ignore(o => o.Created).Ignore(o => o.Total).Ignore(o => o.Remarks).Ignore(o => o.ContentTypeId);
        }
    }
}
