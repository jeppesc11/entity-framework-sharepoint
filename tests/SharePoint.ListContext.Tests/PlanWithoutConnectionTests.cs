using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What the guide to testing has in its table: the queries whose Query Plan an application can see in its own tests, with a List Context that it creates
/// itself. Nothing here has a gateway, not even a fake one.
/// </summary>
public sealed class PlanWithoutConnectionTests
{
    [Fact]
    public async Task A_query_on_one_List_has_its_CAML()
    {
        await using var context = Create();
        var before = new DateTime(2026, 12, 31, 0, 0, 0, DateTimeKind.Utc);

        var plan = await context.Visits
            .Where(v => v.Id > 5 && v.Title!.StartsWith("A") && v.Begins < before && v.Hours >= 2 && v.Done == true && v.CustomerId == 7)
            .OrderBy(v => v.Begins)
            .Take(10)
            .Select(v => new { v.Title })
            .ToQueryPlanAsync();

        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><And><And><And><And><And><Gt><FieldRef Name="ID" /><Value Type="Counter">5</Value></Gt><BeginsWith><FieldRef Name="Title" /><Value Type="Text">A</Value></BeginsWith></And><Lt><FieldRef Name="Begins" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2026-12-31T00:00:00Z</Value></Lt></And><Geq><FieldRef Name="Hours" /><Value Type="Number">2</Value></Geq></And><Eq><FieldRef Name="Done" /><Value Type="Boolean">1</Value></Eq></And><Eq><FieldRef Name="Customer" LookupId="TRUE" /><Value Type="Lookup">7</Value></Eq></And></Where><OrderBy><FieldRef Name="Begins" /></OrderBy></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /></ViewFields><RowLimit Paged="TRUE">10</RowLimit></View>""",
            Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task A_query_that_SharePoint_joins_needs_a_connection()
    {
        await AssertNeedsConnectionAsync(visits => visits.Include(v => v.Customer).ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Customer!.City == "Aarhus").ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Select(v => v.Customer!.City).ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Customer == null).ToQueryPlanAsync());
    }

    [Fact]
    public async Task A_filter_whose_values_go_by_the_type_of_the_column_needs_a_connection()
    {
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Kind == VisitKind.Sale).ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Day == new DateOnly(2026, 12, 28)).ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Seller == 12).ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Seller == null).ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Hotel == null).ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Car != null).ToQueryPlanAsync());
    }

    [Fact]
    public async Task A_filter_on_an_Optional_Column_or_an_order_by_one_needs_a_connection()
    {
        await AssertNeedsConnectionAsync(visits => visits.Where(v => v.Note == "Bring samples").ToQueryPlanAsync());
        await AssertNeedsConnectionAsync(visits => visits.OrderBy(v => v.Note).ToQueryPlanAsync());
    }

    /// <summary>It is the filter that needs it: such a column can be read without.</summary>
    [Fact]
    public async Task What_a_filter_needs_a_connection_for_can_be_selected_without()
    {
        await using var context = Create();

        var plan = await context.Visits.Select(v => new { v.Kind, v.Day, v.Seller, v.Hotel, v.Car, v.Note }).ToQueryPlanAsync();

        Assert.Contains(
            """<FieldRef Name="Kind" /><FieldRef Name="Day" /><FieldRef Name="Seller" /><FieldRef Name="Hotel" /><FieldRef Name="Car" /><FieldRef Name="Note" />""", Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task A_filter_that_cannot_be_translated_is_refused_as_it_is_with_a_connection()
    {
        await AssertRefusedAsync(visits => visits.Where(v => v.Title!.Trim() == "Aarhus").ToQueryPlanAsync());
        await AssertRefusedAsync(visits => visits.Where(v => IsLarge(v.Title)).ToQueryPlanAsync());
        await AssertRefusedAsync(visits => visits.Where(v => v.Customer!.City!.Trim() == "Aarhus").ToQueryPlanAsync());
        await AssertRefusedAsync(visits => visits.Include(v => v.Customer).Where(v => IsLarge(v.Customer!.City)).ToQueryPlanAsync());
    }

    private static bool IsLarge(string? city) => city is "Aarhus";

    private static async Task AssertNeedsConnectionAsync(Func<ListSet<Visit>, Task<QueryPlan>> planAsync)
    {
        await using var context = Create();
        InvalidOperationException error = await Assert.ThrowsAsync<NotSetUpException>(() => planAsync(context.Visits));
        Assert.StartsWith("No SharePoint gateway is configured", error.Message);
    }

    private static async Task AssertRefusedAsync(Func<ListSet<Visit>, Task<QueryPlan>> planAsync)
    {
        await using var context = Create();
        await Assert.ThrowsAsync<NotSupportedException>(() => planAsync(context.Visits));
    }

    private static VisitsContext Create() => new(new ListContextOptions().BindSiteRole("Sales", new Uri("https://contoso.sharepoint.com")));

    private enum VisitKind
    {
        Sale,
        Service,
    }

    private sealed class Visit
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public DateTime? Begins { get; set; }
        public double? Hours { get; set; }
        public bool? Done { get; set; }
        public VisitKind? Kind { get; set; }
        public DateOnly? Day { get; set; }
        public int? Seller { get; set; }
        public LookupItemValue? Hotel { get; set; }
        public IFieldLookupValue? Car { get; set; }
        public string? Note { get; set; }
        public int? CustomerId { get; set; }
        public VisitedCustomer? Customer { get; set; }
    }

    private sealed class VisitedCustomer
    {
        public int Id { get; set; }
        public string? City { get; set; }
    }

    private sealed class VisitsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Visit> Visits { get; set; } = null!;
        public ListSet<VisitedCustomer> Customers { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Visit>().ToList("Lists/Visits").InSiteRole("Sales").HasOptionalColumn(v => v.Note)
                .HasOne(v => v.Customer).ViaLookup("Customer", v => v.CustomerId);
            model.Entity<VisitedCustomer>().ToList("Lists/Customers").InSiteRole("Sales");
        }
    }
}
