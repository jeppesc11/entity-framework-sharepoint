using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Changes the model alone can tell are wrong fail the save before any request, naming the Entity, the item
/// and the property: SharePoint never sees them.
/// </summary>
public sealed class RefuseInvalidChangesTests
{
    [Fact]
    public async Task An_Add_of_an_Entity_whose_Id_is_set_fails_the_save_before_any_request_and_once_fixed_every_change_is_sent()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = Notes.Context(gateway);
        var copy = new Note { Id = 7, Title = "Read elsewhere" };
        context.Notes.Add(new Note { Title = "Valid" });
        context.Notes.Add(copy);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("'Note.Id'", error.Message);
        Assert.Contains("is 7", error.Message);
        Assert.Contains("Lists/Notes", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.Requests);

        copy.Id = 0;
        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(["Valid", "Read elsewhere"], list.Rows.Select(r => r.Values["Title"]));
    }

    /// <summary>The kinds of change that can be registered for an object.</summary>
    private static readonly string[] Kinds = ["Add", "Update", "Update overwriting", "Remove", "Remove permanently"];

    /// <summary>Every two changes of one object, but those that are one change, or none (<see cref="ChangesOfOneObjectTests"/>).</summary>
    public static TheoryData<string, string> TwoChangesOfOneObject =>
        Pairs(Kinds, (first, second) => (first == second && first is "Update" or "Update overwriting") || (first == "Add" && second is "Remove" or "Remove permanently"));

    /// <summary>What the error says to do has to work, since what it drops is lost without another error.</summary>
    [Theory]
    [MemberData(nameof(TwoChangesOfOneObject))]
    public async Task Two_changes_of_one_object_fail_the_save_before_any_request_and_doing_what_the_error_says_saves_the_one_to_be_kept(string first, string second)
    {
        foreach (var kept in new[] { first, second })
        {
            var (gateway, list) = Notes.Fake();
            list.Row(3, ("Title", "Read"), ("owshiddenversion", 1));
            await using var context = Notes.Context(gateway);

            // Only what is no item yet can be added, and only what is one can be changed or removed.
            var note = kept == "Add" ? new Note() : Assert.Single(await context.Notes.ToListAsync());
            note.Title = "Edited";
            var requests = gateway.Requests.Count;
            Register(context, note, first);
            Register(context, note, second);
            context.Notes.Add(new Note { Title = "Another" });

            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

            Assert.Contains($"two changes for {(kept == "Add" ? "the same new Note" : "Note item 3")} in List Lists/Notes on Site {Notes.CustomerSiteUrl}", error.Message);
            Assert.Contains(
                "registered for one object. One save makes one change per item. DiscardPendingChange(entity) drops all that is registered for the object: " +
                "call it, and then register the one change that should be made. Nothing was sent.",
                error.Message);
            Assert.Equal(requests, gateway.Requests.Count);

            Assert.True(context.DiscardPendingChange(note));
            Register(context, note, kept);
            Assert.Equal(2, await context.SaveChangesAsync());
            Assert.Equal(RequestOf(kept, list), Assert.Single(gateway.WriteBatches).Requests[1]);
        }
    }

    public static TheoryData<string, string> TwoChangesOfOneItem => Pairs(Kinds[1..], (_, _) => false);

    [Theory]
    [MemberData(nameof(TwoChangesOfOneItem))]
    public async Task Changes_of_two_objects_for_one_item_fail_the_save_before_any_request_and_doing_what_the_error_says_saves_the_one_to_be_kept(string first, string second)
    {
        foreach (var keepsFirst in new[] { true, false })
        {
            var (gateway, list) = Notes.Fake();
            list.Row(3, ("Title", "Read"), ("owshiddenversion", 1));
            await using var context = Notes.Context(gateway);
            Note one = Assert.Single(await context.Notes.ToListAsync()), other = Assert.Single(await context.Notes.ToListAsync());
            (one.Title, other.Title) = ("Edited", "Edited");
            var requests = gateway.Requests.Count;
            Register(context, one, first);
            Register(context, other, second);

            var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

            Assert.Contains($"two changes for Note item 3 in List Lists/Notes on Site {Notes.CustomerSiteUrl}", error.Message);
            Assert.Contains(
                "registered for two objects. One save makes one change per item. Keep the one that should be made, and drop the other: call " +
                "DiscardPendingChange(entity) with the object it is registered for. Nothing was sent.",
                error.Message);
            Assert.Equal(requests, gateway.Requests.Count);

            Assert.True(context.DiscardPendingChange(keepsFirst ? other : one));
            Assert.Equal(1, await context.SaveChangesAsync());
            Assert.Equal(RequestOf(keepsFirst ? first : second, list), Assert.Single(Assert.Single(gateway.WriteBatches).Requests));
        }
    }

    /// <summary>The kinds in twos, in either order, and each beside itself.</summary>
    private static TheoryData<string, string> Pairs(string[] kinds, Func<string, string, bool> areOne)
    {
        var pairs = new TheoryData<string, string>();
        foreach (var (first, second) in kinds.SelectMany(first => kinds.Select(second => (first, second))).Where(pair => !areOne(pair.first, pair.second)))
        {
            pairs.Add(first, second);
        }

        return pairs;
    }

    private static void Register(NotesContext context, Note note, string kind)
    {
        switch (kind)
        {
            case "Add": context.Notes.Add(note); break;
            case "Update": context.Notes.Update(note, n => n.Title); break;
            case "Update overwriting": context.Notes.Update(note, n => n.Title, overwrite: true); break;
            case "Remove": context.Notes.Remove(note); break;
            default: context.Notes.Remove(note, permanently: true); break;
        }
    }

    /// <summary>What <see cref="Register"/> has sent for a note called Edited, which is item 3 at version 1 unless it is added.</summary>
    private static WriteRequest RequestOf(string kind, FakeSharePointGateway.FakeList list) =>
        kind switch
        {
            "Add" => new WriteRequest.Add(list.Id, """{"Title":"Edited","Amount":null}"""),
            "Update" => new WriteRequest.Update(list.Id, 3, new ItemVersion(1), """{"Title":"Edited"}"""),
            "Update overwriting" => new WriteRequest.Overwrite(list.Id, 3, """{"Title":"Edited"}"""),
            "Remove" => new WriteRequest.Recycle(list.Id, 3),
            _ => new WriteRequest.Delete(list.Id, 3, new ItemVersion(1)),
        };

    [Fact]
    public async Task Changes_of_two_instances_naming_one_item_fail_the_save_before_any_request_but_the_same_id_in_another_List_is_another_item()
    {
        var (gateway, list) = Notes.Fake();
        list.Row(3, ("Title", "Read"), ("owshiddenversion", 1));
        await using var context = Notes.Context(gateway);
        var note = Assert.Single(await context.Notes.ToListAsync());
        var requests = gateway.Requests.Count;

        var sameItem = new Note { Id = 3 };
        note.Title = "Edited";
        context.Notes.Update(note);
        context.Comments.Remove(new NoteComment { Id = 3 });
        context.Notes.Remove(sameItem);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Note item 3", error.Message);
        Assert.Contains("Update", error.Message);
        Assert.Contains("Recycle", error.Message);
        Assert.Equal(requests, gateway.Requests.Count);

        // With the other instance's change discarded, the Update and the comment's recycle (of an item the fake does not
        // hold) are both sent.
        Assert.True(context.DiscardPendingChange(sameItem));
        var sent = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal([ChangeOutcome.Succeeded, ChangeOutcome.Failed], sent.Changes.Select(c => c.Outcome));
        Assert.Equal("Edited", list.Rows.Single().Values["Title"]);
    }

    [Fact]
    public async Task An_Add_and_a_whole_Update_of_an_Entity_mapping_system_columns_to_read_them_leave_those_columns_out()
    {
        var (gateway, list) = AuditedNotes.Fake();
        list.Row(4, ("Title", "Read"), ("Created", new DateTime(2026, 1, 2, 0, 0, 0, DateTimeKind.Utc)), ("owshiddenversion", 1));
        await using var context = AuditedNotes.Context(gateway);
        var read = Assert.Single(await context.Notes.ToListAsync());

        read.Title = "Edited";
        read.Created = DateTime.UtcNow;
        context.Notes.Update(read);
        context.Notes.Add(new AuditedNote { Title = "New", Created = DateTime.UtcNow, Modified = DateTime.UtcNow, AuthorId = 9, EditorId = 9, ItemNumber = 12 });

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(["""{"Title":"Edited"}""", """{"Title":"New"}"""], Assert.Single(gateway.WriteBatches).Requests.Select(r => r.Body));
    }

    [Theory]
    [InlineData(nameof(AuditedNote.Created), "Created")]
    [InlineData(nameof(AuditedNote.Modified), "Modified")]
    [InlineData(nameof(AuditedNote.AuthorId), "Author")]
    [InlineData(nameof(AuditedNote.EditorId), "Editor")]
    [InlineData(nameof(AuditedNote.ItemNumber), "ID")]
    public async Task An_Update_naming_a_system_column_fails_the_save_before_any_request(string property, string column)
    {
        var (gateway, _) = AuditedNotes.Fake();
        await using var context = AuditedNotes.Context(gateway);
        var note = new AuditedNote { Id = 4, Title = "Posted back", Version = 2 };

        context.Notes.Update(note, property switch
        {
            nameof(AuditedNote.Created) => n => n.Created,
            nameof(AuditedNote.Modified) => n => n.Modified,
            nameof(AuditedNote.AuthorId) => n => n.AuthorId,
            nameof(AuditedNote.EditorId) => n => n.EditorId,
            _ => n => n.ItemNumber,
        });
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains($"'AuditedNote.{property}'", error.Message);
        Assert.Contains($"system column '{column}'", error.Message);
        Assert.Contains("AuditedNote item 4", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task An_Entity_mapping_system_columns_to_read_them_can_be_updated_naming_other_columns_and_removed()
    {
        var (gateway, list) = AuditedNotes.Fake();
        list.Row(4, ("Title", "Read"), ("Created", new DateTime(2026, 1, 2, 0, 0, 0, DateTimeKind.Utc)), ("owshiddenversion", 1))
            .Row(5, ("Title", "Recycled"), ("owshiddenversion", 1));
        await using var context = AuditedNotes.Context(gateway);
        var notes = await context.Notes.ToListAsync();

        notes[0].Title = "Edited";
        context.Notes.Update(notes[0], n => n.Title);
        context.Notes.Remove(notes[1]);

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal("""{"Title":"Edited"}""", Assert.Single(gateway.WriteBatches).Requests[0].Body);
    }

    [Fact]
    public async Task A_lookup_navigation_pointing_at_another_item_than_its_id_property_fails_the_save_before_any_request()
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        context.Products.Add(new Product { Title = "Desk", SupplierId = 2, Supplier = new Supplier { Id = 3 } });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("a new Product", error.Message);
        Assert.Contains("'Product.Supplier'", error.Message);
        Assert.Contains("Supplier item 3", error.Message);
        Assert.Contains("'Product.SupplierId'", error.Message);
        Assert.Contains("2", error.Message);
        Assert.Contains("never saved", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.Requests);
    }

    public static TheoryData<string> DisagreeingLookups =>
        ["no id but a navigation", "a navigation to an Entity not yet added", "a navigation to other items"];

    [Theory]
    [MemberData(nameof(DisagreeingLookups))]
    public async Task A_lookup_navigation_that_its_id_property_does_not_name_fails_the_save_before_any_request(string lookup)
    {
        var (gateway, products, _) = Catalog.Fake();
        products.Row(8, ("Title", "Desk"), ("ProductCategories", Catalog.Lookups(1, 2)), ("ProductSupplier", Relations.NoLookup()),
            ("owshiddenversion", 1));
        await using var context = Catalog.Context(gateway);
        var product = Assert.Single(await context.Products.ToListAsync());
        var requests = gateway.Requests.Count;
        switch (lookup)
        {
            case "no id but a navigation":
                product.Supplier = new Supplier { Id = 3 };
                break;
            case "a navigation to an Entity not yet added":
                product.Supplier = new Supplier { Title = "New supplier" };
                break;
            default:
                product.Categories = [new ProductCategory { Id = 1 }, new ProductCategory { Id = 3 }];
                break;
        }

        context.Products.Update(product);
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("Product item 8", error.Message);
        Assert.Contains(lookup == "a navigation to other items" ? "'Product.CategoryIds'" : "'Product.SupplierId'", error.Message);
        Assert.Equal(requests, gateway.Requests.Count);
    }

    /// <summary>The two agree on the id 0 then, which no item has.</summary>
    [Theory]
    [InlineData("lookup")]
    [InlineData("multi-value lookup")]
    public async Task A_lookup_navigation_to_an_Entity_not_yet_added_fails_the_save_before_any_request_also_if_the_id_property_was_given_its_id(string lookup)
    {
        var (gateway, _, _) = Catalog.Fake();
        await using var context = Catalog.Context(gateway);
        var (supplier, category) = (new Supplier { Title = "New" }, new ProductCategory { Title = "New" });
        context.Suppliers.Add(supplier);
        context.Categories.Add(category);
        context.Products.Add(lookup == "lookup"
            ? new Product { Title = "Desk", SupplierId = supplier.Id, Supplier = supplier }
            : new Product { Title = "Desk", CategoryIds = [1, category.Id], Categories = [new ProductCategory { Id = 1 }, category] });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains(
            lookup == "lookup"
                ? "navigation 'Product.Supplier' points at a Supplier not yet added (its Id is 0)"
                : "navigation 'Product.Categories' points at ProductCategory items, one of them not yet added (its Id is 0)",
            error.Message);
        Assert.Contains("must be saved first", error.Message);
        Assert.Empty(gateway.Requests);
    }

    public static TheoryData<string> LookupsWithoutAnIdProperty => ["lookup", "multi-value lookup"];

    [Theory]
    [MemberData(nameof(LookupsWithoutAnIdProperty))]
    public async Task An_Add_whose_lookup_navigation_has_no_id_property_to_be_written_from_fails_the_save_before_any_request(string lookup)
    {
        var (gateway, products, _) = Catalog.Fake();
        products.Row(8, ("Title", "Desk"), ("owshiddenversion", 1));
        await using var context = new UnkeyedProductsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Catalog.CustomerSiteUrl)).UseGateway(gateway));
        var read = Assert.Single(await context.Products.ToListAsync());
        var requests = gateway.Requests.Count;
        var product = lookup == "lookup"
            ? new UnkeyedProduct { Title = "Chair", Supplier = new Supplier { Id = 3 } }
            : new UnkeyedProduct { Title = "Chair", Categories = [new ProductCategory { Id = 1 }] };
        context.Products.Add(product);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("a new UnkeyedProduct", error.Message);
        Assert.Contains(lookup == "lookup" ? "'UnkeyedProduct.Supplier'" : "'UnkeyedProduct.Categories'", error.Message);
        Assert.Contains(lookup == "lookup" ? "'ProductSupplier'" : "'ProductCategories'", error.Message);
        Assert.Contains("id property", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Equal(requests, gateway.Requests.Count);

        // Without the navigation the item is added; an Update ignores a navigation it cannot write, as before.
        product.Supplier = null;
        product.Categories = [];
        read.Title = "Desk, edited";
        read.Supplier = new Supplier { Id = 3 };
        context.Products.Update(read);
        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(["""{"Title":"Chair"}""", """{"Title":"Desk, edited"}"""], gateway.WriteBatches.Single().Requests.Select(r => r.Body));
    }

    [Fact]
    public async Task A_lookup_navigation_that_agrees_with_its_id_property_or_is_null_or_empty_is_ignored_and_never_saved()
    {
        var (gateway, products, _) = Catalog.Fake();
        products.Row(8, ("Title", "Desk"), ("ProductCategories", Catalog.Lookups(1, 2)), ("ProductSupplier", new FieldLookupValue(3)),
            ("owshiddenversion", 1));
        await using var context = Catalog.Context(gateway);
        var read = Assert.Single(await context.Products.ToListAsync());
        var agreeing = new Product
        {
            Title = "Chair",
            SupplierId = 3,
            Supplier = new Supplier { Id = 3, Title = "Not saved" },
            CategoryIds = [2, 1],
            Categories = [new ProductCategory { Id = 1 }, new ProductCategory { Id = 2 }],
        };
        var none = new Product { Title = "Lamp", Categories = [] };

        read.Title = "Desk, edited";
        context.Products.Update(read);
        context.Products.Add(agreeing);
        context.Products.Add(none);

        Assert.Equal(3, await context.SaveChangesAsync());
        Assert.Equal(
            [
                """{"Title":"Desk, edited","ProductSupplierId":3}""",
                """{"Title":"Chair","ProductSupplierId":3,"ProductCategoriesId":[2,1]}""",
                """{"Title":"Lamp","ProductSupplierId":null,"ProductCategoriesId":[]}""",
            ],
            Assert.Single(gateway.WriteBatches).Requests.Select(r => r.Body));
    }

    [Fact]
    public async Task A_key_navigation_pointing_at_another_item_than_its_key_property_fails_the_save_before_any_request()
    {
        var (gateway, _, _, _) = Engagements.Fake();
        await using var context = Engagements.Context(gateway);
        context.Engagements.Add(new Engagement { Title = "Audit", ClientNumber = "C-001", Client = new HubClient { Id = 2, ClientNumber = "C-002" } });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("a new Engagement", error.Message);
        Assert.Contains("'Engagement.Client'", error.Message);
        Assert.Contains("'Engagement.ClientNumber'", error.Message);
        Assert.Contains("points at HubClient item 2", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(null)]
    public async Task A_key_navigation_onto_the_item_id_of_an_Entity_not_yet_added_fails_the_save_before_any_request(int? clientId)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Engagements.CustomerSiteUrl, "Lists/Contracts").Column("Title", FieldType.Text).Column("ClientId", FieldType.Number);
        await using var context = new ContractsContext(new ListContextOptions()
            .BindSiteRole("Hub", new Uri(Engagements.HubUrl))
            .BindSiteRole("CustomerSite", new Uri(Engagements.CustomerSiteUrl))
            .UseGateway(gateway));
        context.Contracts.Add(new Contract { Title = "Support", ClientId = clientId, Client = new HubClient { Title = "Not yet added" } });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("'Contract.Client'", error.Message);
        Assert.Contains("not yet added", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_key_navigation_that_agrees_with_its_key_property_or_is_null_is_ignored_and_never_saved()
    {
        var (gateway, engagements, _, _) = Engagements.Fake();
        await using var context = Engagements.Context(gateway);
        var agreeing = new Engagement
        {
            Title = "Audit",
            ClientNumber = "C-001",
            Client = new HubClient { Id = 1, ClientNumber = "c-001", Title = "Not saved" },
            LedgerNumber = 4000,
            Ledger = new LedgerAccount { Id = 9, LedgerNumber = 4000 },
        };
        var none = new Engagement { Title = "Setup", ClientNumber = "C-002" };

        context.Engagements.Add(agreeing);
        context.Engagements.Add(none);

        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(
            ["""{"Title":"Audit","ClientNumber":"C-001","LedgerNumber":4000}""", """{"Title":"Setup","ClientNumber":"C-002","LedgerNumber":null}"""],
            Assert.Single(gateway.WriteBatches).Requests.Select(r => r.Body));
        Assert.Equal(2, engagements.Rows.Count);
    }

    [Theory]
    [InlineData("C-001 ", "C-001")]
    [InlineData("C-001", "C-001 ")]
    [InlineData("Kærby", "KAERBY")]
    [InlineData("Strasse 1", "Straße 1")]
    [InlineData("Cœur 7", "COEUR 7")]
    [InlineData("ﬁn 7", "fin 7")]
    [InlineData("Þor 7", "Thor 7")]
    [InlineData("C-001\u200E", "C-001")]
    public async Task An_Entity_and_the_item_that_Include_found_by_its_key_agree_though_the_two_write_it_otherwise(string referencing, string referenced)
    {
        var (gateway, engagements, clients, _) = Engagements.Fake();
        engagements.Row(5, ("Title", "Audit"), ("ClientNumber", referencing), ("LedgerNumber", null), ("owshiddenversion", 1));
        clients.Row(1, ("Title", "Contoso"), ("ClientNumber", referenced), ("Revenue", null));
        await using var context = Engagements.Context(gateway);
        var engagement = Assert.Single(await context.Engagements.Include(e => e.Client).ToListAsync());
        Assert.NotNull(engagement.Client);

        engagement.Title = "Audit 2027";
        context.Engagements.Update(engagement);

        Assert.Equal(1, await context.SaveChangesAsync());
        var written = Assert.Single(engagements.Rows).Values;
        Assert.Equal(("Audit 2027", referencing), (written["Title"], written["ClientNumber"]));
    }

    /// <summary>.NET throws for a text with half an emoji in it, when asked for its form in Unicode.</summary>
    [Fact]
    public async Task Two_keys_that_end_in_half_an_emoji_are_compared_all_the_same()
    {
        var (gateway, _, _, _) = Engagements.Fake();
        await using var context = Engagements.Context(gateway);
        context.Engagements.Add(new Engagement { Title = "Audit", ClientNumber = "Kærby \uD83D", Client = new HubClient { Id = 1, ClientNumber = "Kolding \uD83D" } });

        var error = await Assert.ThrowsAnyAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("names another key than its 'HubClient.ClientNumber'", error.Message);
    }

    [Fact]
    public async Task An_Update_naming_columns_that_leave_out_a_disagreeing_navigations_key_is_sent()
    {
        var (gateway, engagements, _, _) = Engagements.Fake();
        engagements.Row(5, ("Title", "Audit"), ("ClientNumber", "C-001"), ("owshiddenversion", 1));
        await using var context = Engagements.Context(gateway);
        var engagement = Assert.Single(await context.Engagements.ToListAsync());

        engagement.Title = "Audit 2027";
        engagement.Client = new HubClient { Id = 2, ClientNumber = "C-002" };
        context.Engagements.Update(engagement, e => e.Title);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("""{"Title":"Audit 2027"}""", Assert.Single(gateway.WriteBatches).Requests.Single().Body);
    }

    [Fact]
    public async Task An_Update_naming_columns_that_leave_out_the_ids_of_disagreeing_lookups_is_sent()
    {
        var (gateway, products, _) = Catalog.Fake();
        products.Row(8, ("Title", "Desk"), ("ProductCategories", Catalog.Lookups(1, 2)), ("ProductSupplier", Relations.NoLookup()), ("owshiddenversion", 1));
        await using var context = Catalog.Context(gateway);
        var product = Assert.Single(await context.Products.ToListAsync());

        product.Title = "Standing desk";
        product.Supplier = new Supplier { Id = 3 };
        product.Categories = [new ProductCategory { Id = 3 }];
        context.Products.Update(product, p => p.Title);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal("""{"Title":"Standing desk"}""", Assert.Single(gateway.WriteBatches).Requests.Single().Body);
    }

    [Fact]
    public async Task A_removed_Entity_whose_navigation_disagrees_is_removed()
    {
        var (gateway, engagements, _, _) = Engagements.Fake();
        engagements.Row(5, ("Title", "Audit"), ("ClientNumber", "C-001"), ("owshiddenversion", 1));
        await using var context = Engagements.Context(gateway);
        var engagement = Assert.Single(await context.Engagements.ToListAsync());

        engagement.Client = new HubClient { Id = 2, ClientNumber = "C-002" };
        context.Engagements.Remove(engagement);

        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Empty(engagements.Rows);
    }
}

/// <summary>A note mapping SharePoint's system columns to read them: the List's own, which no change writes.</summary>
public sealed class AuditedNote
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public DateTime? Created { get; set; }
    public DateTime? Modified { get; set; }

    /// <summary>The Person column Author (Created By), by the user's id.</summary>
    public int? AuthorId { get; set; }

    /// <summary>The Person column Editor (Modified By), by the user's id.</summary>
    public int? EditorId { get; set; }

    /// <summary>The item id again, mapped to the ID column.</summary>
    public int? ItemNumber { get; set; }

    public int? Version { get; set; }
}

public sealed class AuditedNotesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<AuditedNote> Notes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<AuditedNote>()
            .ToList("Lists/Notes")
            .InSiteRole("CustomerSite")
            .HasVersion(n => n.Version)
            .HasColumnName(n => n.AuthorId, "Author")
            .HasColumnName(n => n.EditorId, "Editor")
            .HasColumnName(n => n.ItemNumber, "ID");
}

internal static class AuditedNotes
{
    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes")
            .Column("Title", FieldType.Text)
            .Column("Created", FieldType.DateTime, readOnlyField: true)
            .Column("Modified", FieldType.DateTime, readOnlyField: true)
            .Column("Author", FieldType.User, readOnlyField: true)
            .Column("Editor", FieldType.User, readOnlyField: true)
            .Column("ID", FieldType.Counter, readOnlyField: true);
        return (gateway, list);
    }

    public static AuditedNotesContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway));
}

/// <summary>A contract on a customer Site, pointing at its hub client by the client's item id: a Logical Relationship onto ID.</summary>
public sealed class Contract
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? ClientId { get; set; }
    public HubClient? Client { get; set; }
}

public sealed class ContractsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Contract> Contracts { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<HubClient>().ToList("Lists/Clients").InSiteRole("Hub");
        model.Entity<Contract>().ToList("Lists/Contracts").InSiteRole("CustomerSite")
            .HasOne(c => c.Client).ViaKey(c => c.ClientId, c => c.Id);
    }
}

/// <summary>A product whose lookups have no id properties: its Relationships are read through their navigations only.</summary>
public sealed class UnkeyedProduct
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public List<ProductCategory>? Categories { get; set; }
    public Supplier? Supplier { get; set; }
}

public sealed class UnkeyedProductsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<UnkeyedProduct> Products { get; set; } = null!;
    public ListSet<ProductCategory> Categories { get; set; } = null!;
    public ListSet<Supplier> Suppliers { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ProductCategory>().ToList("Lists/Categories").InSiteRole("CustomerSite");
        model.Entity<Supplier>().ToList("Lists/Suppliers").InSiteRole("CustomerSite");
        model.Entity<UnkeyedProduct>()
            .ToList("Lists/Products")
            .InSiteRole("CustomerSite")
            .HasMany(p => p.Categories).ViaLookup("ProductCategories")
            .HasOne(p => p.Supplier).ViaLookup("ProductSupplier");
    }
}
