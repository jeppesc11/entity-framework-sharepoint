using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Writing Hyperlink and single-value Managed Metadata (Taxonomy) columns from the PnP.Core field value types,
/// as SharePoint takes them (verified on a tenant); multi-value Managed Metadata is refused before any request.
/// </summary>
public sealed class HyperlinkAndTaxonomyWriteTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";
    private static readonly Guid Cloud = Guid.Parse("1aeadc34-77b6-49a7-abd3-bd7e6f067b0d");
    private static readonly Guid Ai = Guid.Parse("881d7bab-2f10-4e57-aee6-94fa6393ed9b");

    [Fact]
    public async Task An_added_Entity_sends_a_hyperlink_as_its_url_and_description()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        context.Items.Add(new TaggedItem { Title = "Contoso", Website = new FieldUrlValue("https://contoso.com/a?b=1&c=%C3%A6", "Contoso \"quoted\"") });
        await context.SaveChangesAsync();

        Assert.Equal(
            """{"Title":"Contoso","Website":{"Url":"https://contoso.com/a?b=1\u0026c=%C3%A6","Description":"Contoso \u0022quoted\u0022"},"Department":null}""",
            Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
    }

    [Fact]
    public async Task A_hyperlink_with_half_an_emoji_in_its_description_is_refused_before_anything_is_sent()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        context.Items.Add(new TaggedItem { Title = "Contoso", Website = new StubUrlValue("https://contoso.com", "Contoso\uD83D") });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Equal("Website", error.PropertyName);
        Assert.Contains("it has half of a character such as an emoji (U+D83D)", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_hyperlink_added_then_updated_then_emptied_reads_back_as_written_and_each_Update_raises_the_Item_Version_by_one()
    {
        var (gateway, _) = Fake();
        var item = new TaggedItem { Title = "Contoso", Website = new FieldUrlValue("https://contoso.com/x") };
        await using (var context = Context(gateway))
        {
            context.Items.Add(item);
            await context.SaveChangesAsync();
        }

        await using var updating = Context(gateway);
        var read = Assert.Single(await updating.Items.ToListAsync());
        Assert.Equal(("https://contoso.com/x", "https://contoso.com/x"), (read.Website!.Url, read.Website.Description));

        read.Website = new FieldUrlValue("https://contoso.com/y", "Why");
        updating.Items.Update(read);
        await updating.SaveChangesAsync();
        Assert.Equal(2, read.Version);
        var updated = await ReadAsync(gateway);
        Assert.Equal(("https://contoso.com/y", "Why"), (updated.Website!.Url, updated.Website.Description));

        // An empty hyperlink, as a CAML query returns it, empties the column.
        read.Website = new StubUrlValue(null, null);
        updating.Items.Update(read, i => i.Website);
        await updating.SaveChangesAsync();
        Assert.Equal(3, read.Version);
        Assert.Equal("""{"Website":null}""", gateway.WriteBatches.Last().Requests.Single().Body);
        Assert.Null((await ReadAsync(gateway)).Website!.Url);
    }

    [Fact]
    public async Task A_term_is_sent_by_its_id_and_label_and_added_then_updated_then_emptied_reads_back_by_id_each_Update_raising_the_Item_Version_by_one()
    {
        var (gateway, list) = Fake();
        list.Terms[Cloud] = "Cloud";
        list.Terms[Ai] = "AI";
        var item = new TaggedItem { Title = "Tagged", Department = new FieldTaxonomyValue(Cloud, "Cloud") };
        await using (var context = Context(gateway))
        {
            context.Items.Add(item);
            await context.SaveChangesAsync();
        }

        Assert.Equal(
            """{"Title":"Tagged","Website":null,"Department":{"Label":"Cloud","TermGuid":"1aeadc34-77b6-49a7-abd3-bd7e6f067b0d","WssId":-1}}""",
            Assert.Single(gateway.WriteBatches.SelectMany(b => b.Requests)).Body);
        await using var updating = Context(gateway);
        var read = Assert.Single(await updating.Items.ToListAsync());
        Assert.Equal((Cloud, "Cloud"), (read.Department!.TermId, read.Department.Label));

        read.Department = new FieldTaxonomyValue(Ai, "AI");
        updating.Items.Update(read);
        await updating.SaveChangesAsync();
        Assert.Equal(2, read.Version);
        Assert.Equal((Ai, "AI"), ((await ReadAsync(gateway)).Department!.TermId, (await ReadAsync(gateway)).Department!.Label));

        // An empty term, as a CAML query returns it, empties the column.
        read.Department = new StubTermValue(Guid.Empty, null);
        updating.Items.Update(read, i => i.Department);
        await updating.SaveChangesAsync();
        Assert.Equal(3, read.Version);
        Assert.Equal("""{"Department":null}""", gateway.WriteBatches.Last().Requests.Single().Body);
        Assert.Equal(Guid.Empty, (await ReadAsync(gateway)).Department!.TermId);
    }

    [Fact]
    public async Task A_multi_value_managed_metadata_column_fails_the_save_before_any_request_naming_the_column_and_why()
    {
        var (gateway, list) = Fake();
        list.Column("Topics", FieldType.Invalid, allowsMultipleValues: true, typeAsString: "TaxonomyFieldTypeMulti");
        await using var context = new TopicsContext(Options(gateway));

        // A valid change registered first is not sent either.
        context.Tagged.Add(new TaggedItem { Title = "Valid" });
        context.Items.Add(new TopicsItem { Title = "Tagged" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("TopicsItem.Topics", error.Message);
        Assert.Contains("multi-value managed metadata column 'Topics'", error.Message);
        Assert.Contains("Lists/Tagged", error.Message);
        Assert.Contains(SiteUrl, error.Message);
        Assert.Contains("HasReadOnlyColumn(e => e.Topics)", error.Message);
        Assert.Contains("Nothing was sent", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_managed_metadata_column_mapped_to_text_fails_the_save_before_any_request_pointing_at_the_term_value_type()
    {
        var (gateway, _) = Fake();
        await using var context = new TopicsContext(Options(gateway));
        context.Labels.Add(new LabelItem { Title = "Tagged", Department = null });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("LabelItem.Department", error.Message);
        Assert.Contains("managed metadata column 'Department'", error.Message);
        Assert.Contains(nameof(IFieldTaxonomyValue), error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_Hyperlink_column_mapped_to_text_fails_the_save_before_any_request_even_when_empty()
    {
        var (gateway, _) = Fake();
        await using var context = new TopicsContext(Options(gateway));
        context.Links.Add(new LinkTextItem { Title = "Linked", Website = null });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("LinkTextItem.Website", error.Message);
        Assert.Contains("URL column 'Website'", error.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    private static async Task<TaggedItem> ReadAsync(FakeSharePointGateway gateway)
    {
        await using var context = Context(gateway);
        return Assert.Single(await context.Items.ToListAsync());
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Tagged")
            .Column("Title", FieldType.Text)
            .Column("Website", FieldType.URL)
            .Column("Department", FieldType.Invalid, typeAsString: "TaxonomyFieldType");
        return (gateway, list);
    }

    private static TaggedContext Context(FakeSharePointGateway gateway) => new(Options(gateway));

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway);

    public sealed class TopicsItem
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public IFieldValueCollection? Topics { get; set; }
    }

    /// <summary>The managed metadata column Department mapped to text.</summary>
    public sealed class LabelItem
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Department { get; set; }
    }

    /// <summary>The Hyperlink column Website mapped to text.</summary>
    public sealed class LinkTextItem
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Website { get; set; }
    }

    private sealed class TopicsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<TopicsItem> Items { get; set; } = null!;
        public ListSet<LabelItem> Labels { get; set; } = null!;
        public ListSet<TaggedItem> Tagged { get; set; } = null!;
        public ListSet<LinkTextItem> Links { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<TopicsItem>().ToList("Lists/Tagged").InSiteRole("CustomerSite");
            model.Entity<LabelItem>().ToList("Lists/Tagged").InSiteRole("CustomerSite");
            model.Entity<LinkTextItem>().ToList("Lists/Tagged").InSiteRole("CustomerSite");
            model.Entity<TaggedItem>().ToList("Lists/Tagged").InSiteRole("CustomerSite").HasVersion(i => i.Version);
        }
    }

    public sealed class TaggedItem
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public IFieldUrlValue? Website { get; set; }
        public IFieldTaxonomyValue? Department { get; set; }
        public int? Version { get; set; }
    }

    private sealed class TaggedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<TaggedItem> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<TaggedItem>().ToList("Lists/Tagged").InSiteRole("CustomerSite").HasVersion(i => i.Version);
    }
}
