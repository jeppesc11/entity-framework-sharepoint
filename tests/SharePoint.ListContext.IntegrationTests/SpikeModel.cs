using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// Project Charlie's spike Lists: SpikeTargets holds a Number, a DateTime and a Currency column with awkward
/// values (decimals, negatives, over a million, 1e20, near midnight UTC, empty); SpikeSources points at it through a
/// single lookup, a multi-value lookup and fourteen more lookups. T7, added later, holds a tiny Number, a date-only
/// DateTime and a percent Number.
/// </summary>
public sealed class SpikeTarget
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public double? Amount { get; set; }
    public DateTime? Due { get; set; }
    public decimal? Price { get; set; }
    public DateTime? Day { get; set; }
    public double? Percent { get; set; }
}

public sealed class SpikeSource
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? TargetId { get; set; }
    public SpikeTarget? Target { get; set; }
}

public sealed class SpikeContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<SpikeSource> Sources { get; set; } = null!;
    public ListSet<SpikeTarget> Targets { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.MapSpikeTargets();
        model.Entity<SpikeSource>()
            .ToList("Lists/SpikeSources")
            .InSiteRole("Project")
            .HasOne(s => s.Target).ViaLookup("spikeTarget");
    }
}

/// <summary>SpikeSources read with the ids of all fifteen of its single-value lookups.</summary>
public sealed class SpikeWideSource
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? TargetId { get; set; }
    public SpikeTarget? Target { get; set; }
    public int? L01Id { get; set; }
    public SpikeTarget? L01 { get; set; }
    public int? L02Id { get; set; }
    public SpikeTarget? L02 { get; set; }
    public int? L03Id { get; set; }
    public SpikeTarget? L03 { get; set; }
    public int? L04Id { get; set; }
    public SpikeTarget? L04 { get; set; }
    public int? L05Id { get; set; }
    public SpikeTarget? L05 { get; set; }
    public int? L06Id { get; set; }
    public SpikeTarget? L06 { get; set; }
    public int? L07Id { get; set; }
    public SpikeTarget? L07 { get; set; }
    public int? L08Id { get; set; }
    public SpikeTarget? L08 { get; set; }
    public int? L09Id { get; set; }
    public SpikeTarget? L09 { get; set; }
    public int? L10Id { get; set; }
    public SpikeTarget? L10 { get; set; }
    public int? L11Id { get; set; }
    public SpikeTarget? L11 { get; set; }
    public int? L12Id { get; set; }
    public SpikeTarget? L12 { get; set; }
    public int? L13Id { get; set; }
    public SpikeTarget? L13 { get; set; }
    public int? L14Id { get; set; }
    public SpikeTarget? L14 { get; set; }

    public IReadOnlyList<int?> LookupIds =>
        [TargetId, L01Id, L02Id, L03Id, L04Id, L05Id, L06Id, L07Id, L08Id, L09Id, L10Id, L11Id, L12Id, L13Id, L14Id];
}

/// <summary>SpikeSources read with what the same lookups show: more than the twelve columns SharePoint looks up for one query.</summary>
public sealed class SpikeShownSource
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public SpikeTarget? Target { get; set; }
    public IFieldLookupValue? TargetShown { get; set; }
    public IFieldLookupValue? L01 { get; set; }
    public IFieldLookupValue? L02 { get; set; }
    public IFieldLookupValue? L03 { get; set; }
    public IFieldLookupValue? L04 { get; set; }
    public IFieldLookupValue? L05 { get; set; }
    public IFieldLookupValue? L06 { get; set; }
    public IFieldLookupValue? L07 { get; set; }
    public IFieldLookupValue? L08 { get; set; }
    public IFieldLookupValue? L09 { get; set; }
    public IFieldLookupValue? L10 { get; set; }
    public IFieldLookupValue? L11 { get; set; }
    public IFieldLookupValue? L12 { get; set; }
    public IFieldLookupValue? L13 { get; set; }
    public IFieldLookupValue? L14 { get; set; }

    public IReadOnlyList<IFieldLookupValue?> Lookups =>
        [TargetShown, L01, L02, L03, L04, L05, L06, L07, L08, L09, L10, L11, L12, L13, L14];
}

public sealed class SpikeWideContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<SpikeWideSource> Sources { get; set; } = null!;
    public ListSet<SpikeShownSource> ShownSources { get; set; } = null!;
    public ListSet<SpikeTarget> Targets { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.MapSpikeTargets();
        model.Entity<SpikeShownSource>()
            .ToList("Lists/SpikeSources")
            .InSiteRole("Project")
            .Ignore(s => s.Lookups)
            .HasColumnName(s => s.TargetShown, "spikeTarget")
            .HasColumnName(s => s.L01, "spikeL01")
            .HasColumnName(s => s.L02, "spikeL02")
            .HasColumnName(s => s.L03, "spikeL03")
            .HasColumnName(s => s.L04, "spikeL04")
            .HasColumnName(s => s.L05, "spikeL05")
            .HasColumnName(s => s.L06, "spikeL06")
            .HasColumnName(s => s.L07, "spikeL07")
            .HasColumnName(s => s.L08, "spikeL08")
            .HasColumnName(s => s.L09, "spikeL09")
            .HasColumnName(s => s.L10, "spikeL10")
            .HasColumnName(s => s.L11, "spikeL11")
            .HasColumnName(s => s.L12, "spikeL12")
            .HasColumnName(s => s.L13, "spikeL13")
            .HasColumnName(s => s.L14, "spikeL14")
            .HasOne(s => s.Target).ViaLookup("spikeTarget");
        model.Entity<SpikeWideSource>()
            .ToList("Lists/SpikeSources")
            .InSiteRole("Project")
            .Ignore(s => s.LookupIds)
            .HasOne(s => s.Target).ViaLookup("spikeTarget")
            .HasOne(s => s.L01).ViaLookup("spikeL01")
            .HasOne(s => s.L02).ViaLookup("spikeL02")
            .HasOne(s => s.L03).ViaLookup("spikeL03")
            .HasOne(s => s.L04).ViaLookup("spikeL04")
            .HasOne(s => s.L05).ViaLookup("spikeL05")
            .HasOne(s => s.L06).ViaLookup("spikeL06")
            .HasOne(s => s.L07).ViaLookup("spikeL07")
            .HasOne(s => s.L08).ViaLookup("spikeL08")
            .HasOne(s => s.L09).ViaLookup("spikeL09")
            .HasOne(s => s.L10).ViaLookup("spikeL10")
            .HasOne(s => s.L11).ViaLookup("spikeL11")
            .HasOne(s => s.L12).ViaLookup("spikeL12")
            .HasOne(s => s.L13).ViaLookup("spikeL13")
            .HasOne(s => s.L14).ViaLookup("spikeL14");
    }
}

internal static class SpikeTargets
{
    public static void MapSpikeTargets(this ListModelBuilder model) =>
        model.Entity<SpikeTarget>()
            .ToList("Lists/SpikeTargets")
            .InSiteRole("Project")
            .HasColumnName(t => t.Amount, "spikeAmount")
            .HasColumnName(t => t.Due, "spikeDue")
            .HasColumnName(t => t.Price, "spikePrice")
            .HasColumnName(t => t.Day, "spikeDay")
            .HasColumnName(t => t.Percent, "spikePct");
}
