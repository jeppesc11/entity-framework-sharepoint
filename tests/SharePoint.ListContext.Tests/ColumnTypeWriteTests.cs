using System.Globalization;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>Writing each verified column type, in invariant culture, as SharePoint takes it (verified on a tenant).</summary>
public sealed class ColumnTypeWriteTests
{
    [Fact]
    public async Task An_added_Entity_sends_every_column_type_as_SharePoint_takes_it_lookups_by_id_under_their_column_name_and_Id()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        context.Items.Add(Typed.Full());
        await context.SaveChangesAsync();

        Assert.Equal(
            """{"Title":"All","Body":"line1\nline2","Amount":1234.5,"Price":1234.56,"Quantity":42,"Done":true,"Due":"2026-12-21T23:59:59Z","Stage":"Active","Tags":["Red","Blue"],"itEngagementId":2,"itEngagementsId":[1,2]}""",
            Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    /// <summary>
    /// SharePoint names such a column with an escape first, and refuses that name in a request: "The property '_x00c6_rligId'
    /// does not exist" (verified on a tenant).
    /// </summary>
    [Fact]
    public async Task A_column_whose_internal_name_starts_with_an_underscore_is_written_with_the_prefix_SharePoint_gives_it()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Relations.CustomerSiteUrl, "Lists/Aftaler")
            .Column("_x0031__x002e__x0020_kvartal", FieldType.Number)
            .Column("_x00d8_konomi", FieldType.User)
            .Column("_x00c6_ldre", FieldType.Lookup);
        await using var context = new DanishContext(
            new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Relations.CustomerSiteUrl)).UseGateway(gateway));

        context.Aftaler.Add(new Aftale { FørsteKvartal = 2.5, Økonomi = 7, ÆldreId = 3 });
        await context.SaveChangesAsync();

        Assert.Equal(
            """{"OData__x0031__x002e__x0020_kvartal":2.5,"OData__x00d8_konomiId":7,"OData__x00c6_ldreId":3}""",
            Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    private sealed class Aftale
    {
        public int Id { get; set; }
        public double? FørsteKvartal { get; set; }
        public int? Økonomi { get; set; }
        public int? ÆldreId { get; set; }
        public Aftale? Ældre { get; set; }
    }

    private sealed class DanishContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Aftale> Aftaler { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Aftale>().ToList("Lists/Aftaler").InSiteRole("CustomerSite")
                .HasColumnName(a => a.FørsteKvartal, "_x0031__x002e__x0020_kvartal")
                .HasColumnName(a => a.Økonomi, "_x00d8_konomi")
                .HasOne(a => a.Ældre).ViaLookup("_x00c6_ldre");
    }

    [Fact]
    public async Task Every_column_type_added_then_updated_reads_back_as_it_was_written_and_each_Update_raises_the_Item_Version_by_one()
    {
        var (gateway, _) = Typed.Fake();
        var item = Typed.Full();
        await using (var context = Typed.Context(gateway))
        {
            context.Items.Add(item);
            await context.SaveChangesAsync();
        }

        Assert.Equivalent(item, await ReadAsync(gateway, item.Id), strict: true);

        await using (var context = Typed.Context(gateway))
        {
            var read = Assert.Single(await context.Items.ToListAsync());
            read.Title = "Changed";
            read.Body = "";
            read.Amount = -0.1;
            read.Price = 0.01m;
            read.Quantity = -3;
            read.Done = false;
            read.Due = new DateTime(2026, 12, 22, 0, 0, 0, DateTimeKind.Utc);
            read.Stage = Stage.Closed;
            read.Tags = ["Green"];
            read.EngagementId = 1;
            read.EngagementIds = [3];
            context.Items.Update(read);
            await context.SaveChangesAsync();

            Assert.True(context.TryGetVersion(read, out var version));
            Assert.Equal(2, version);
            read.Body = null; // SharePoint keeps no text of no characters.
            Assert.Equivalent(read, await ReadAsync(gateway, item.Id), strict: true);
        }
    }

    [Fact]
    public async Task Empty_columns_are_written_as_null_but_an_empty_MultiChoice_or_multi_value_lookup_as_an_empty_array_which_SharePoint_takes()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        var item = new TypedItem { Title = "Empty" };

        context.Items.Add(item);
        await context.SaveChangesAsync();

        Assert.Equal(
            """{"Title":"Empty","Body":null,"Amount":null,"Price":null,"Quantity":null,"Done":null,"Due":null,"Stage":null,"Tags":[],"itEngagementId":null,"itEngagementsId":[]}""",
            Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
        var read = await ReadAsync(gateway, item.Id);
        Assert.Equal((null, null, null, null), (read.Tags, read.EngagementId, read.Due, read.Stage));
        Assert.Empty(read.EngagementIds!);
    }

    [Fact]
    public async Task Numbers_are_written_in_invariant_culture_whatever_the_culture_of_the_thread()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        var culture = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = new CultureInfo("da-DK");
        try
        {
            context.Items.Add(new TypedItem { Amount = 1234567.25, Price = 0.5m, Quantity = 1000000, Tags = [] });
            await context.SaveChangesAsync();
        }
        finally
        {
            CultureInfo.CurrentCulture = culture;
        }

        Assert.Contains(""""Amount":1234567.25,"Price":0.5,"Quantity":1000000,"""", Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    [Theory]
    [InlineData("2026-12-21T23:59:59.0000000Z", "2026-12-21T23:59:59Z")]
    [InlineData("2026-12-22T00:00:00.0000000Z", "2026-12-22T00:00:00Z")]
    [InlineData("2026-12-22T00:00:01.7890000Z", "2026-12-22T00:00:01Z")]
    public async Task A_UTC_DateTime_is_written_as_is_to_the_second_which_is_what_SharePoint_keeps(string utc, string sent)
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);

        context.Items.Add(new TypedItem { Due = DateTime.Parse(utc, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind) });
        await context.SaveChangesAsync();

        Assert.Contains($""""Due":"{sent}","""", Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    [Fact]
    public async Task A_local_DateTime_is_converted_to_the_UTC_instant_it_is()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        var local = new DateTime(2026, 12, 21, 23, 30, 0, DateTimeKind.Utc).ToLocalTime();

        context.Items.Add(new TypedItem { Due = local });
        await context.SaveChangesAsync();

        Assert.Equal(DateTimeKind.Local, local.Kind);
        Assert.Contains(""""Due":"2026-12-21T23:30:00Z","""", Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    [Fact]
    public async Task A_DateTime_of_unspecified_kind_fails_the_save_before_any_write_naming_the_property()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        context.Items.Add(new TypedItem { Title = "Fine" });
        context.Items.Add(new TypedItem { Due = new DateTime(2026, 12, 21, 23, 30, 0) });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("TypedItem.Due", error.Message);
        Assert.Contains("Unspecified", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_DateTime_of_unspecified_kind_in_a_column_an_Update_does_not_send_does_not_stop_it()
    {
        var (gateway, list) = Typed.Fake();
        list.Row(1, ("Title", "Read"), ("owshiddenversion", 1));
        await using var context = Typed.Context(gateway);
        var item = Assert.Single(await context.Items.ToListAsync());

        item.Due = new DateTime(2026, 12, 21, 23, 30, 0);
        item.Title = "Renamed";
        context.Items.Update(item, i => i.Title);
        await context.SaveChangesAsync();

        Assert.Equal("""{"Title":"Renamed"}""", Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    [Fact]
    public async Task A_MultiChoice_property_is_read_but_not_ordered_on()
    {
        var (gateway, list) = Typed.Fake();
        list.Row(1, ("Title", "Read"), ("Tags", new List<string> { "Red", "Blue" }));
        await using var context = Typed.Context(gateway);

        Assert.Equal(["Red", "Blue"], Assert.Single(await context.Items.ToListAsync()).Tags);
        var ordered = await Record.ExceptionAsync(() => context.Items.OrderBy(t => t.Tags).ToListAsync());

        Assert.IsType<NotSupportedException>(ordered);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_Remove_writes_no_column_so_a_DateTime_of_unspecified_kind_does_not_stop_it()
    {
        var (gateway, list) = Typed.Fake();
        list.Row(1, ("Title", "Read"), ("owshiddenversion", 1));
        await using var context = Typed.Context(gateway);
        var item = Assert.Single(await context.Items.ToListAsync());

        item.Due = new DateTime(2026, 12, 21, 23, 30, 0);
        context.Items.Remove(item);
        await context.SaveChangesAsync();

        Assert.Empty(list.Rows);
    }

    [Fact]
    public async Task A_lookup_and_a_multi_value_lookup_are_updated_alone_by_naming_their_id_properties()
    {
        var (gateway, list) = Typed.Fake();
        list.Row(1, ("Title", "Read"), ("itEngagement", new FieldLookupValue(2)), ("itEngagements", new FieldValueCollection([new FieldLookupValue(1)])), ("owshiddenversion", 4));
        await using var context = Typed.Context(gateway);
        var item = Assert.Single(await context.Items.ToListAsync());

        item.EngagementId = null;
        item.EngagementIds = [2, 3];
        context.Items.Update(item, i => new { i.EngagementId, i.EngagementIds });
        await context.SaveChangesAsync();

        Assert.Equal(
            new WriteRequest.Update(list.Id, 1, new ItemVersion(4), """{"itEngagementId":null,"itEngagementsId":[2,3]}"""),
            Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)));
        var read = await ReadAsync(gateway, 1);
        Assert.Null(read.EngagementId);
        Assert.Equal([2, 3], read.EngagementIds);
    }

    [Fact]
    public async Task A_value_SharePoint_refuses_for_its_column_type_is_reported_for_that_change_alone()
    {
        var (gateway, list) = Typed.Fake();
        list.Row(1, ("Title", "Read"), ("Quantity", 2), ("owshiddenversion", 1));
        await using var context = new MismatchedContext(Options(gateway));
        var read = Assert.Single(await context.Items.ToListAsync());

        // A double property mapped to an Integer column: SharePoint refuses a fraction (verified on a tenant).
        read.Quantity = 2.5;
        context.Items.Update(read, i => i.Quantity);
        context.Items.Add(new MismatchedItem { Title = "Added", Quantity = 3 });
        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.Equal([ChangeOutcome.Failed, ChangeOutcome.Succeeded], error.Changes.Select(c => c.Outcome));
        Assert.Equal(400, error.Changes[0].Error!.StatusCode);
        Assert.Contains("Edm.Int32", error.Changes[0].Error!.Message);
        Assert.Equal([2, 3], list.Rows.Select(r => r.Values["Quantity"]));
    }


    public static TheoryData<FieldType, bool> ReadOnlyColumns => new()
    {
        { FieldType.Calculated, false },
        { FieldType.Computed, false },
        { FieldType.Text, true },
    };

    [Theory]
    [MemberData(nameof(ReadOnlyColumns))]
    public async Task A_read_only_column_mapped_to_read_it_is_left_out_of_an_Add_and_a_whole_Update_but_naming_it_fails_the_save_before_any_write(
        FieldType type, bool readOnlyField)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Typed.CustomerSiteUrl, "Lists/Links")
            .Column("Title", FieldType.Text)
            .Column("Website", type, readOnlyField: readOnlyField)
            .Row(3, ("Title", "Read"), ("Website", "computed"), ("owshiddenversion", 1));
        await using var context = new ComputedLinksContext(Options(gateway));
        var read = Assert.Single(await context.Links.ToListAsync());

        read.Title = "Edited";
        context.Links.Update(read);
        context.Links.Add(new ComputedLink { Title = "New", Website = "set" });
        Assert.Equal(2, await context.SaveChangesAsync());
        Assert.Equal(["""{"Title":"Edited"}""", """{"Title":"New"}"""], Assert.Single(gateway.WriteBatches).Requests.Select(r => r.Body));

        context.Links.Update(read, l => new { l.Title, l.Website });
        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("'ComputedLink.Website'", error.Message);
        Assert.Contains("read-only", error.Message);
        Assert.Contains("'Website'", error.Message);
        Assert.Contains("ComputedLink item 3", error.Message);
        Assert.Contains("Lists/Links", error.Message);
        Assert.Contains(Typed.CustomerSiteUrl, error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Single(gateway.WriteBatches);
        Assert.Equal("Edited", list.Rows[0].Values["Title"]);
    }

    [Fact]
    public async Task A_mapped_column_of_a_type_not_verified_for_writing_fails_the_save_before_any_write_naming_the_column_and_type()
    {
        const FieldType type = FieldType.Invalid;
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Typed.CustomerSiteUrl, "Lists/Links")
            .Column("Title", FieldType.Text)
            .Column("Website", type);
        await using var context = new LinksContext(Options(gateway));
        context.Links.Add(new Link { Title = "Contoso" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("Link.Website", error.Message);
        Assert.Contains($"{type} column 'Website'", error.Message);
        Assert.Contains("Lists/Links", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_column_of_a_type_without_a_kind_of_its_own_is_named_by_its_type_name_when_refused()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Typed.CustomerSiteUrl, "Lists/Links")
            .Column("Title", FieldType.Text)
            .Column("Website", FieldType.Invalid, typeAsString: "Location");
        await using var context = new LinksContext(Options(gateway));
        context.Links.Add(new Link { Title = "Contoso" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("Location column 'Website'", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Theory]
    [InlineData(FieldType.Text)]
    [InlineData(FieldType.Note)]
    [InlineData(FieldType.Choice)]
    [InlineData(FieldType.MultiChoice)]
    [InlineData(FieldType.Number)]
    [InlineData(FieldType.Currency)]
    [InlineData(FieldType.Integer)]
    [InlineData(FieldType.Boolean)]
    [InlineData(FieldType.DateTime)]
    [InlineData(FieldType.User)]
    [InlineData(FieldType.User, true)]
    public async Task A_value_that_does_not_fit_its_columns_type_fails_the_save_before_any_write_naming_both(FieldType type, bool allowsMultipleValues = false)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Typed.CustomerSiteUrl, "Lists/Links").Column("Title", FieldType.Text).Column("Website", type, allowsMultipleValues);
        await using var context = new LinksContext(Options(gateway));
        context.Links.Add(new Link { Website = new FieldUrlValue("https://contoso.com", "Contoso") });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("'Link.Website' of type IFieldUrlValue", error.Message);
        Assert.Contains("column 'Website' of List Lists/Links", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_mapped_column_the_List_lacks_fails_the_save_before_any_write()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Typed.CustomerSiteUrl, "Lists/Links").Column("Title", FieldType.Text);
        await using var context = new LinksContext(Options(gateway));
        context.Links.Add(new Link { Title = "Contoso" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("Property 'Link.Website' maps to column 'Website', but List Lists/Links", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task Text_mapped_to_a_Hyperlink_column_fails_the_save_before_any_write()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Typed.CustomerSiteUrl, "Lists/Links").Column("Title", FieldType.Text).Column("Website", FieldType.URL);
        await using var context = new ComputedLinksContext(Options(gateway));
        context.Links.Add(new ComputedLink { Website = "https://contoso.com" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("'ComputedLink.Website' of type String", error.Message);
        Assert.Contains("URL column 'Website'", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_lookup_value_mapped_as_a_column_fails_the_save_before_any_write_pointing_at_the_id_property()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Typed.CustomerSiteUrl, "Lists/Links")
            .Column("Title", FieldType.Text)
            .Column("Website", FieldType.Lookup)
            .Column("Summary", FieldType.Text);
        await using var context = new LookupValueContext(Options(gateway));
        context.Links.Add(new LookupValueLink { Title = "Contoso" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("LookupValueLink.Website", error.Message);
        Assert.Contains("Lookup column 'Website'", error.Message);
        Assert.Contains("ViaLookup", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task An_enum_value_naming_no_member_fails_the_save_before_any_write()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        context.Items.Add(new TypedItem { Stage = (Stage)99 });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("TypedItem.Stage", error.Message);
        Assert.Contains("names no member of Stage", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Theory]
    [InlineData(double.NaN)]
    [InlineData(double.PositiveInfinity)]
    public async Task A_number_that_is_not_finite_fails_the_save_before_any_write(double amount)
    {
        var (gateway, _) = Typed.Fake();
        await using var context = Typed.Context(gateway);
        context.Items.Add(new TypedItem { Amount = amount });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("TypedItem.Amount", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_float_that_is_not_finite_fails_the_save_before_any_write_too()
    {
        var (gateway, _) = Typed.Fake();
        await using var context = new MeasuresContext(Options(gateway));
        context.Measures.Add(new Measure { Amount = float.NaN });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Contains("'Measure.Amount', written to column 'Amount', it is not a finite number", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_lookup_id_property_whose_column_is_not_a_lookup_on_the_Site_fails_the_save_before_any_write()
    {
        var (gateway, list) = Typed.Fake();
        var lookup = list.Columns.FindIndex(c => c.InternalName == "itEngagement");
        list.Columns[lookup] = new ColumnSchema("itEngagement", FieldType.Text, AllowsMultipleValues: false);
        await using var context = Typed.Context(gateway);
        context.Items.Add(new TypedItem { EngagementId = 1 });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("TypedItem.EngagementId", error.Message);
        Assert.Contains("'itEngagement'", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task The_typed_model_validates_against_its_List_a_list_of_text_only_on_a_MultiChoice_column()
    {
        var (gateway, list) = Typed.Fake();
        await using (var context = Typed.Context(gateway))
        {
            await context.ValidateModelAsync();
        }

        var tags = list.Columns.FindIndex(c => c.InternalName == "Tags");
        list.Columns[tags] = new ColumnSchema("Tags", FieldType.Text, AllowsMultipleValues: false);
        await using var other = new TypedContext(Options(gateway.ForAnotherListContext()));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => other.ValidateModelAsync());

        Assert.Contains("Column 'Tags' of List Lists/Typed", error.Message);
    }

    private static async Task<TypedItem> ReadAsync(FakeSharePointGateway gateway, int id)
    {
        await using var reader = Typed.Context(gateway);
        return (await reader.Items.ToListAsync()).Single(i => i.Id == id);
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Typed.CustomerSiteUrl)).UseGateway(gateway);

    public sealed class Link
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public IFieldUrlValue? Website { get; set; }
    }

    private sealed class LinksContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Link> Links { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Link>().ToList("Lists/Links").InSiteRole("CustomerSite");
    }

    /// <summary>A link whose Website column SharePoint computes, or marks read-only: mapped to read it.</summary>
    public sealed class ComputedLink
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Website { get; set; }
    }

    private sealed class ComputedLinksContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<ComputedLink> Links { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<ComputedLink>().ToList("Lists/Links").InSiteRole("CustomerSite");
    }

    public sealed class LookupValueLink
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public IFieldLookupValue? Website { get; set; }
    }

    private sealed class LookupValueContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<LookupValueLink> Links { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<LookupValueLink>().ToList("Lists/Links").InSiteRole("CustomerSite");
    }

    /// <summary>The Typed List with its Number column Amount mapped to a float.</summary>
    public sealed class Measure
    {
        public int Id { get; set; }
        public float? Amount { get; set; }
    }

    private sealed class MeasuresContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Measure> Measures { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Measure>().ToList("Lists/Typed").InSiteRole("CustomerSite");
    }

    /// <summary>The Typed List with its Integer column Quantity mapped to a double.</summary>
    public sealed class MismatchedItem
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public double? Quantity { get; set; }
    }

    private sealed class MismatchedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<MismatchedItem> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<MismatchedItem>().ToList("Lists/Typed").InSiteRole("CustomerSite");
    }
}
