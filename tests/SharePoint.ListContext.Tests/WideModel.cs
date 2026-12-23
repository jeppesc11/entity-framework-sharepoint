using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>An item a Hub points at through each of its fourteen lookups.</summary>
public sealed class Spoke
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public Wheel? Wheel { get; set; }
}

/// <summary>An item a Spoke points at, which a join from a Hub goes on to.</summary>
public sealed class Wheel
{
    public int Id { get; set; }
    public string? Title { get; set; }
}

/// <summary>An item with fourteen lookups, more than the twelve that SharePoint looks up for one query, though it reads any number of ids.</summary>
public sealed class Hub
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? L01Id { get; set; }
    public Spoke? L01 { get; set; }
    public int? L02Id { get; set; }
    public Spoke? L02 { get; set; }
    public int? L03Id { get; set; }
    public Spoke? L03 { get; set; }
    public int? L04Id { get; set; }
    public Spoke? L04 { get; set; }
    public int? L05Id { get; set; }
    public Spoke? L05 { get; set; }
    public int? L06Id { get; set; }
    public Spoke? L06 { get; set; }
    public int? L07Id { get; set; }
    public Spoke? L07 { get; set; }
    public int? L08Id { get; set; }
    public Spoke? L08 { get; set; }
    public int? L09Id { get; set; }
    public Spoke? L09 { get; set; }
    public int? L10Id { get; set; }
    public Spoke? L10 { get; set; }
    public int? L11Id { get; set; }
    public Spoke? L11 { get; set; }
    public int? L12Id { get; set; }
    public Spoke? L12 { get; set; }
    public int? L13Id { get; set; }
    public Spoke? L13 { get; set; }
    public int? L14Id { get; set; }
    public Spoke? L14 { get; set; }
}

/// <summary>The same item with what each of its lookups shows.</summary>
public sealed class ShownHub
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IFieldLookupValue? HubL01 { get; set; }
    public IFieldLookupValue? HubL02 { get; set; }
    public IFieldLookupValue? HubL03 { get; set; }
    public IFieldLookupValue? HubL04 { get; set; }
    public IFieldLookupValue? HubL05 { get; set; }
    public IFieldLookupValue? HubL06 { get; set; }
    public IFieldLookupValue? HubL07 { get; set; }
    public IFieldLookupValue? HubL08 { get; set; }
    public IFieldLookupValue? HubL09 { get; set; }
    public IFieldLookupValue? HubL10 { get; set; }
    public IFieldLookupValue? HubL11 { get; set; }
    public IFieldLookupValue? HubL12 { get; set; }
    public IFieldLookupValue? HubL13 { get; set; }
    public IFieldLookupValue? HubL14 { get; set; }

    /// <summary>Where the first lookup leads, twice.</summary>
    public Spoke? First { get; set; }
    public Spoke? FirstToo { get; set; }

    public IEnumerable<IFieldLookupValue?> Lookups =>
        [HubL01, HubL02, HubL03, HubL04, HubL05, HubL06, HubL07, HubL08, HubL09, HubL10, HubL11, HubL12, HubL13, HubL14];
}

/// <summary>An item pointing at a Hub, so a Hub can be included.</summary>
public sealed class HubRef
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? HubId { get; set; }
    public Hub? Hub { get; set; }
}

public sealed class WideContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Hub> Hubs { get; set; } = null!;
    public ListSet<ShownHub> ShownHubs { get; set; } = null!;
    public ListSet<HubRef> HubRefs { get; set; } = null!;
    public ListSet<Spoke> Spokes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<Wheel>().ToList("Lists/Wheels").InSiteRole("CustomerSite");
        model.Entity<Spoke>().ToList("Lists/Spokes").InSiteRole("CustomerSite").HasOne(s => s.Wheel).ViaLookup("SpokeWheel");
        model.Entity<Hub>()
            .ToList("Lists/Hubs")
            .InSiteRole("CustomerSite")
            .HasOne(h => h.L01).ViaLookup("HubL01")
            .HasOne(h => h.L02).ViaLookup("HubL02")
            .HasOne(h => h.L03).ViaLookup("HubL03")
            .HasOne(h => h.L04).ViaLookup("HubL04")
            .HasOne(h => h.L05).ViaLookup("HubL05")
            .HasOne(h => h.L06).ViaLookup("HubL06")
            .HasOne(h => h.L07).ViaLookup("HubL07")
            .HasOne(h => h.L08).ViaLookup("HubL08")
            .HasOne(h => h.L09).ViaLookup("HubL09")
            .HasOne(h => h.L10).ViaLookup("HubL10")
            .HasOne(h => h.L11).ViaLookup("HubL11")
            .HasOne(h => h.L12).ViaLookup("HubL12")
            .HasOne(h => h.L13).ViaLookup("HubL13")
            .HasOne(h => h.L14).ViaLookup("HubL14");
        model.Entity<ShownHub>()
            .ToList("Lists/Hubs")
            .InSiteRole("CustomerSite")
            .Ignore(h => h.Lookups)
            .HasOne(h => h.First).ViaLookup("HubL01")
            .HasOne(h => h.FirstToo).ViaLookup("HubL01");
        model.Entity<HubRef>()
            .ToList("Lists/HubRefs")
            .InSiteRole("CustomerSite")
            .HasOne(r => r.Hub).ViaLookup("RefHub");
    }
}

internal static class Wide
{
    public const string CustomerSiteUrl = Projects.CustomerSiteUrl;

    public static readonly string[] Lookups = [.. Enumerable.Range(1, 14).Select(i => $"HubL{i:00}")];

    /// <summary>
    /// Hubs 1 and 2, whose lookup HubL{n} points at Spoke n (Hub 1) or Spoke 100 + n (Hub 2), served as SharePoint
    /// serves them: only the fields a request names, and no request past the lookup column threshold.
    /// </summary>
    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Hubs, FakeSharePointGateway.FakeList HubRefs) Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Wheels").Column("Title", FieldType.Text);
        gateway.AddList(CustomerSiteUrl, "Lists/Spokes").Column("Title", FieldType.Text).Column("SpokeWheel", FieldType.Lookup);
        var hubs = gateway.AddList(CustomerSiteUrl, "Lists/Hubs").Column("Title", FieldType.Text);
        foreach (var lookup in Lookups)
        {
            hubs.Column(lookup, FieldType.Lookup);
        }

        foreach (var hub in new[] { 1, 2 })
        {
            hubs.Row(hub, [("Title", $"H{hub}"), .. Lookups.Select((l, i) => (l, (object?)Relations.Lookup((hub - 1) * 100 + i + 1)))]);
        }

        hubs.ServesLikeSharePoint = true;
        var refs = gateway.AddList(CustomerSiteUrl, "Lists/HubRefs").Column("Title", FieldType.Text).Column("RefHub", FieldType.Lookup);
        refs.ServesLikeSharePoint = true;
        return (gateway, hubs, refs);
    }

    public static WideContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway));
}
