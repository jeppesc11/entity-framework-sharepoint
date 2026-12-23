using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class OfficeCountry
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Code { get; set; }
}

public sealed class Office
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? CountryId { get; set; }
    public OfficeCountry? Country { get; set; }
}

public sealed class StaffMember
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? OfficeId { get; set; }
    public Office? Office { get; set; }
    /// <summary>A navigation without an id property, so including a StaffMember needs no follow-up fetch for it.</summary>
    public StaffMember? Manager { get; set; }
}

/// <summary>The start of a three-hop chain of Lookup Relationships on one Site: Expense → StaffMember → Office → OfficeCountry.</summary>
public sealed class Expense
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? EmployeeId { get; set; }
    public StaffMember? Employee { get; set; }
}

public sealed class ChainsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Expense> Expenses { get; set; } = null!;

    public ListSet<StaffMember> Staff { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<OfficeCountry>().ToList("Lists/Countries").InSiteRole("CustomerSite");
        model.Entity<Office>()
            .ToList("Lists/Offices")
            .InSiteRole("CustomerSite")
            .HasOne(o => o.Country).ViaLookup("OfficeCountry");
        model.Entity<StaffMember>()
            .ToList("Lists/Staff")
            .InSiteRole("CustomerSite")
            .HasOne(s => s.Office).ViaLookup("StaffOffice")
            .HasOne(s => s.Manager).ViaLookup("StaffManager");
        model.Entity<Expense>()
            .ToList("Lists/Expenses")
            .InSiteRole("CustomerSite")
            .HasOne(e => e.Employee).ViaLookup("ExpenseEmployee");
    }
}

internal static class Chains
{
    public const string CustomerSiteUrl = Projects.CustomerSiteUrl;

    /// <summary>The four Lists of the chain, every mapped column Text unless <paramref name="countryCodeType"/> says otherwise.</summary>
    public static (FakeSharePointGateway Gateway, ChainLists Lists) Fake(
        FieldType countryCodeType = FieldType.Text)
    {
        var gateway = new FakeSharePointGateway();
        var countries = gateway.AddList(CustomerSiteUrl, "Lists/Countries")
            .Column("Title", FieldType.Text)
            .Column("Code", countryCodeType);
        var offices = gateway.AddList(CustomerSiteUrl, "Lists/Offices")
            .Column("Title", FieldType.Text)
            .Column("OfficeCountry", FieldType.Lookup);
        var staff = gateway.AddList(CustomerSiteUrl, "Lists/Staff")
            .Column("Title", FieldType.Text)
            .Column("StaffOffice", FieldType.Lookup)
            .Column("StaffManager", FieldType.Lookup);
        var expenses = gateway.AddList(CustomerSiteUrl, "Lists/Expenses")
            .Column("Title", FieldType.Text)
            .Column("ExpenseEmployee", FieldType.Lookup);
        return (gateway, new ChainLists(expenses, staff, offices, countries));
    }

    public static ChainsContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}

internal sealed record ChainLists(
    FakeSharePointGateway.FakeList Expenses,
    FakeSharePointGateway.FakeList Staff,
    FakeSharePointGateway.FakeList Offices,
    FakeSharePointGateway.FakeList Countries);
