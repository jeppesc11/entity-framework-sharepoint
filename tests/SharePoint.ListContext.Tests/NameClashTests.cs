using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A lookup or Person column <c>X</c> next to a column <c>XId</c>: SharePoint's REST API has one name for both, and
/// writes the second.
/// </summary>
public sealed class NameClashTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    public sealed class Ticket
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? OwnerRef { get; set; }
        public Ticket? Owner { get; set; }
        public int? Boss { get; set; }
        public IReadOnlyList<int>? Crew { get; set; }
    }

    public sealed class TicketsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Ticket> Tickets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Ticket>()
                .ToList("Lists/Tickets")
                .InSiteRole("CustomerSite")
                .HasOne(t => t.Owner).ViaLookup("Owner", t => t.OwnerRef);
    }

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List, TicketsContext Context) Fake(string? other = null)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(SiteUrl, "Lists/Tickets")
            .Column("Title", FieldType.Text)
            .Column("Owner", FieldType.Lookup)
            .Column("Boss", FieldType.User)
            .Column("Crew", FieldType.User, allowsMultipleValues: true);
        if (other is not null)
        {
            list.Column(other, FieldType.Number);
        }

        return (gateway, list, new TicketsContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway)));
    }

    [Theory]
    [InlineData("OwnerId", "OwnerRef", "Owner")]
    [InlineData("BossId", "Boss", "Boss")]
    [InlineData("CrewId", "Crew", "Crew")]
    public async Task Writing_one_by_id_is_refused_and_validation_reports_it_though_the_other_column_is_not_mapped(string other, string property, string column)
    {
        var (gateway, _, context) = Fake(other);
        await using var _1 = context;

        context.Tickets.Add(new Ticket { Title = "a", OwnerRef = 1, Boss = 2, Crew = [3] });
        var saving = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        var validating = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Contains($"property 'Ticket.{property}' writes column '{column}' by id, which SharePoint's REST API calls '{other}'", saving.Message);
        Assert.Contains($"Column '{column}' of List Lists/Tickets", validating.Message);
        Assert.Contains($"calls it '{other}'", validating.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task An_Update_that_does_not_name_it_works()
    {
        var (gateway, list, context) = Fake("OwnerId");
        await using var _1 = context;
        list.Row(1, ("Title", "a"), ("Owner", new FieldLookupValue(7)), ("owshiddenversion", 1));
        var ticket = await context.Tickets.SingleAsync();

        ticket.Title = "b";
        context.Tickets.Update(ticket, t => t.Title!);
        await context.SaveChangesAsync();

        Assert.Equal("b", list.Rows.Single().Values["Title"]);
        Assert.Single(gateway.WriteBatches);
    }

    [Fact]
    public async Task Without_such_a_column_everything_is_written()
    {
        var (_, list, context) = Fake();
        await using var _1 = context;
        await context.ValidateModelAsync();

        context.Tickets.Add(new Ticket { Title = "a", OwnerRef = 1, Boss = 2, Crew = [3] });
        await context.SaveChangesAsync();

        Assert.Equal(1, Assert.IsAssignableFrom<IFieldLookupValue>(list.Rows.Single().Values["Owner"]).LookupId);
    }
}
