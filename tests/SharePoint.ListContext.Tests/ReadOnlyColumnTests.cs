using System.Text.Json.Nodes;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>Columns the model marks as only read, though SharePoint would let them be written.</summary>
public sealed class ReadOnlyColumnTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Client
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? SiteUrl { get; set; }
        public IFieldValueCollection? Topics { get; set; }
        public int? OwnerRef { get; set; }
        public Client? Owner { get; set; }
        public Client? Parent { get; set; }
    }

    public sealed class ClientsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Client> Clients { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Client>().ToList("Lists/Clients").InSiteRole("CustomerSite")
                .HasReadOnlyColumn(c => c.SiteUrl)
                .HasReadOnlyColumn(c => c.Topics)
                .HasOne(c => c.Owner).ViaLookup("Owner", c => c.OwnerRef)
                .HasReadOnlyColumn(c => c.Owner)
                .HasOne(c => c.Parent).ViaLookup("Parent")
                .HasReadOnlyColumn(c => c.Parent);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, ClientsContext Context) Fake(bool siteUrlRequired = false)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Clients")
            .Column("Title", FieldType.Text)
            .Column("SiteUrl", FieldType.Text, required: siteUrlRequired)
            .Column("Topics", FieldType.Invalid, allowsMultipleValues: true, typeAsString: "TaxonomyFieldTypeMulti")
            .Column("Owner", FieldType.Lookup).Column("OwnerId", FieldType.Number).Column("Parent", FieldType.Lookup)
            .Row(1, ("Title", "a"), ("SiteUrl", "https://contoso.com"), ("Owner", new FieldLookupValue(7)), ("owshiddenversion", 1));
        return (gateway, list, new ClientsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    [Fact]
    public async Task They_are_read_and_filtered_on_and_left_out_of_every_whole_change()
    {
        var (gateway, list, context) = Fake();
        await using var _1 = context;

        // Owner stands next to a column OwnerId, and Topics cannot be written: neither matters for what is only read.
        await context.ValidateModelAsync();
        var client = await context.Clients.Where(c => c.SiteUrl != null && c.OwnerRef == 7).SingleAsync();
        Assert.Equal(("https://contoso.com", 7), (client.SiteUrl, client.OwnerRef));

        client.Title = "b";
        client.SiteUrl = "changed";
        client.OwnerRef = 8;
        context.Clients.Update(client);
        context.Clients.Add(new Client { Title = "new", SiteUrl = "ignored", Parent = client, Owner = client });
        await context.SaveChangesAsync();

        Assert.All(gateway.WriteBatches.Single().Requests, r => Assert.Equal(["Title"], JsonNode.Parse(r.Body!)!.AsObject().Select(p => p.Key)));
        Assert.Equal("https://contoso.com", list.Rows[0].Values["SiteUrl"]);
    }

    [Fact]
    public async Task Naming_one_is_refused_when_the_change_is_registered()
    {
        var (_, _, context) = Fake();
        await using var _1 = context;
        var client = await context.Clients.SingleAsync();

        foreach (var name in new Action[]
                 {
                     () => context.Clients.Update(client, c => c.SiteUrl), () => context.Clients.Update(client, c => new { c.Title, c.OwnerRef }),
                     () => context.Clients.Add(new Client(), c => c.Topics), () => context.Clients.Update(client, c => c.SiteUrl, overwrite: true),
                 })
        {
            Assert.Contains("which the model marks read-only with HasReadOnlyColumn", Assert.Throws<ArgumentException>(name).Message);
        }
    }

    [Fact]
    public async Task An_Add_is_refused_if_the_List_requires_one_without_a_default()
    {
        var (_, _, context) = Fake(siteUrlRequired: true);
        await using var _1 = context;
        context.Clients.Add(new Client { Title = "new", SiteUrl = "x" });

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("required column 'SiteUrl' is left empty, since the model marks it read-only", error.Message);
    }

    public sealed class UnmappedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Client> Clients { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Client>().ToList("Lists/Clients").InSiteRole("CustomerSite").Ignore(c => c.Owner).Ignore(c => c.Parent).HasReadOnlyColumn(c => c.Id);
    }

    [Fact]
    public async Task Of_two_lookups_that_share_an_id_property_the_one_declared_last_is_marked_by_it()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(SiteUrl, "Lists/Clients").Column("Title", FieldType.Text).Column("Owner", FieldType.Lookup).Column("Parent", FieldType.Lookup);
        await using var context = new SharedIdContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));

        context.Clients.Add(new Client { Title = "a", OwnerRef = 5 });
        await context.SaveChangesAsync();

        Assert.Equal("""{"Title":"a","OwnerId":5}""", Assert.Single(Assert.Single(gateway.WriteBatches).Requests).Body);
    }

    private sealed class SharedIdContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Client> Clients { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Client>().ToList("Lists/Clients").InSiteRole("CustomerSite").Ignore(c => c.SiteUrl).Ignore(c => c.Topics)
                .HasOne(c => c.Owner).ViaLookup("Owner", c => c.OwnerRef)
                .HasOne(c => c.Parent).ViaLookup("Parent", c => c.OwnerRef)
                .HasReadOnlyColumn(c => c.OwnerRef);
    }

    [Fact]
    public void The_model_refuses_one_that_maps_to_no_column()
    {
        var options = new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(new FakeSharePointGateway());

        Assert.Contains("is marked with HasReadOnlyColumn, but it maps to no column", Assert.Throws<InvalidOperationException>(() => new UnmappedContext(options)).Message);
    }
}
