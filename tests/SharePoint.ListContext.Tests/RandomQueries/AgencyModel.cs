using System.Globalization;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests.RandomQueries;

public enum Level
{
    Junior,
    Senior,
    Lead,
}

/// <summary>Of a small type, as C# compares it: by its number, made an <c>int</c>.</summary>
public enum Grade : byte
{
    Basic = 1,
    Certified,
    Expert = 200,
}

/// <summary>What a filter that is shared between Entities reads them by.</summary>
public interface ITitled
{
    string? Title { get; }
}

/// <summary>
/// Has a Relationship of every kind: to its own List and to others, with an id property and without, and by keys of every type. It reads
/// what so many lookups show that a query with a few joins passes SharePoint's lookup column threshold. The Entities it leads to have
/// lookups with several values too, so that one can follow any kind of Relationship, and any kind can follow one.
/// </summary>
public sealed class Colleague : ITitled
{
    public int Id { get; set; }
    public int Version { get; set; }
    public string? Title { get; set; }
    public double? Rate { get; set; }
    public DateTime? Hired { get; set; }
    public DateOnly? Birthday { get; set; }

    /// <summary>Several choices.</summary>
    public IReadOnlyList<string>? Languages { get; set; }
    public bool? Active { get; set; }
    public bool IsRemote { get; set; }
    public Level? Level { get; set; }
    public int? OfficeId { get; set; }
    public Office? Office { get; set; }

    /// <summary>The same lookup, read as its id and what it shows. Others are read so in PnP.Core's type.</summary>
    public LookupItemValue? OfficeShown { get; set; }
    public Office? SecondOffice { get; set; }
    public IFieldLookupValue? SecondOfficeShown { get; set; }
    public int? ManagerId { get; set; }
    public Colleague? Manager { get; set; }
    public LookupItemValue? ManagerShown { get; set; }
    public Colleague? Mentor { get; set; }
    public IFieldLookupValue? MentorShown { get; set; }
    public int? MainSkillId { get; set; }
    public Skill? MainSkill { get; set; }
    public IFieldLookupValue? MainSkillShown { get; set; }
    public IReadOnlyList<int> SkillIds { get; set; } = [];
    public List<Skill> Skills { get; set; } = [];
    public IReadOnlyList<LookupItemValue>? SkillsShown { get; set; }

    /// <summary>A number, onto another Site.</summary>
    public int? ClientNumber { get; set; }
    public Client? Client { get; set; }

    /// <summary>A choice, which no Server Join projects, onto another Site.</summary>
    public string? RegionName { get; set; }
    public Region? Region { get; set; }

    /// <summary>A person.</summary>
    public int? AccountId { get; set; }
    public Client? OwnClient { get; set; }

    /// <summary>A text, onto its own List.</summary>
    public string? DeputyName { get; set; }
    public Colleague? Deputy { get; set; }
}

/// <summary>Names people, whose ids a query past SharePoint's lookup column threshold reads by those alone.</summary>
public sealed class Office : ITitled
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? City { get; set; }
    public int? Capacity { get; set; }

    /// <summary>What SharePoint calculates of the two before it, by <see cref="AgencyContext.LabelFormula"/>.</summary>
    public string? Label { get; set; }

    /// <summary>A hyperlink, which no Server Join projects.</summary>
    public HyperlinkValue? Website { get; set; }
    public DateTime? Opened { get; set; }
    public int? FrontDeskId { get; set; }
    public int? FacilitiesId { get; set; }
    public int? SecurityId { get; set; }
    public int? SupportId { get; set; }

    /// <summary>Several people.</summary>
    public IReadOnlyList<int> GuardIds { get; set; } = [];
    public int? HeadId { get; set; }
    public Colleague? Head { get; set; }
    public LookupItemValue? HeadShown { get; set; }
    public IReadOnlyList<int>? NeedIds { get; set; }
    public IReadOnlyList<Skill>? Needs { get; set; }
}

public sealed class Skill : ITitled
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Kind { get; set; }
    public Level Demand { get; set; }
    public Grade? Grade { get; set; }
    public IReadOnlyList<string>? Tools { get; set; }
    public bool IsCore { get; set; }
    public int? SponsorId { get; set; }
    public Colleague? Sponsor { get; set; }
    public LookupItemValue? SponsorShown { get; set; }

    /// <summary>Several of its own List, whose ids no property holds.</summary>
    public List<Skill>? Related { get; set; }

    /// <summary>A number, onto another Site.</summary>
    public int? BuyerNumber { get; set; }
    public Client? Buyer { get; set; }
}

public sealed class Client : ITitled
{
    public int Id { get; set; }
    public int? Version { get; set; }
    public string? Title { get; set; }
    public int? Number { get; set; }
    public decimal? Budget { get; set; }
    public DateTime? Since { get; set; }
    public DateTime Met { get; set; }
    public DateOnly Signed { get; set; }
    public bool IsPaying { get; set; }
    public int? OwnerId { get; set; }
    public int? RegionId { get; set; }
    public Region? Region { get; set; }
    public IFieldLookupValue? RegionShown { get; set; }
    public int? ParentId { get; set; }
    public Client? Parent { get; set; }
    public List<int>? MarketsIds { get; set; }
    public IEnumerable<Region>? Markets { get; set; }
}

public sealed class Region : ITitled
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int Priority { get; set; }
    public bool? Active { get; set; }
    public bool IsOpen { get; set; }
}

internal sealed class AgencyContext(ListContextOptions options) : ListContext(options)
{
    /// <summary>The types of the columns that the type of their property does not tell.</summary>
    public static readonly IReadOnlyDictionary<string, FieldType> ColumnTypes = new Dictionary<string, FieldType>
    {
        ["Label"] = FieldType.Calculated,
        ["RegionName"] = FieldType.Choice,
        ["Kind"] = FieldType.Choice,
        ["AccountId"] = FieldType.User,
        ["OwnerId"] = FieldType.User,
        ["FrontDeskId"] = FieldType.User,
        ["FacilitiesId"] = FieldType.User,
        ["SecurityId"] = FieldType.User,
        ["SupportId"] = FieldType.User,
        ["GuardIds"] = FieldType.User,
    };

    /// <summary>The formula of an office's label. The column gives text, but the formula also numbers and a yes, and a text of no characters where the city is empty.</summary>
    public const string LabelFormula = "=IF(ISBLANK([City]),\"\",IF([Capacity]>5,[Capacity],IF([Capacity]=5,TRUE,[City]&\"!\")))";

    /// <summary>What <see cref="LabelFormula"/> gives, as SharePoint keeps it.</summary>
    public static object ResultOf(object office) =>
        (Office)office switch
        {
            { City: null } => "",
            { Capacity: > 5 and var capacity } => (double)capacity,
            { Capacity: 5 } => true,
            { City: var city } => $"{city}!",
        };

    /// <summary>The same as the library reads it.</summary>
    public static string? LabelOf(object office) =>
        ResultOf(office) switch
        {
            "" => null,
            double number => number.ToString(CultureInfo.InvariantCulture),
            bool isSo => isSo ? "1" : "0",
            var text => (string)text,
        };

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<Colleague>().ToList("Lists/Colleagues").InSiteRole("Agency")
            .HasVersion(c => c.Version)
            .HasColumnName(c => c.Rate, "HourlyRate")
            .HasColumnName(c => c.OfficeShown, "ColleagueOffice")
            .HasColumnName(c => c.SecondOfficeShown, "ColleagueSecondOffice")
            .HasColumnName(c => c.ManagerShown, "ColleagueManager")
            .HasColumnName(c => c.MentorShown, "ColleagueMentor")
            .HasColumnName(c => c.MainSkillShown, "ColleagueMainSkill")
            .HasColumnName(c => c.SkillsShown, "ColleagueSkills")
            .HasOne(c => c.Office).ViaLookup("ColleagueOffice")
            .HasOne(c => c.SecondOffice).ViaLookup("ColleagueSecondOffice")
            .HasOne(c => c.Manager).ViaLookup("ColleagueManager")
            .HasOne(c => c.Mentor).ViaLookup("ColleagueMentor")
            .HasOne(c => c.MainSkill).ViaLookup("ColleagueMainSkill")
            .HasMany(c => c.Skills).ViaLookup("ColleagueSkills")
            .HasOne(c => c.Client).ViaKey(c => c.ClientNumber, c => c.Number)
            .HasOne(c => c.Region).ViaKey(c => c.RegionName, r => r.Title)
            .HasOne(c => c.OwnClient).ViaKey(c => c.AccountId, c => c.OwnerId)
            .HasOne(c => c.Deputy).ViaKey(c => c.DeputyName, c => c.Title);
        model.Entity<Office>().ToList("Lists/Offices").InSiteRole("Agency")
            .HasColumnName(o => o.HeadShown, "OfficeHead")
            .HasOne(o => o.Head).ViaLookup("OfficeHead")
            .HasMany(o => o.Needs).ViaLookup("OfficeNeeds");
        model.Entity<Skill>().ToList("Lists/Skills").InSiteRole("Agency")
            .HasColumnName(s => s.SponsorShown, "SkillSponsor")
            .HasOne(s => s.Sponsor).ViaLookup("SkillSponsor")
            .HasMany(s => s.Related).ViaLookup("SkillRelated")
            .HasOne(s => s.Buyer).ViaKey(s => s.BuyerNumber, c => c.Number);
        model.Entity<Client>().ToList("Lists/Clients").InSiteRole("Hub")
            .HasVersion(c => c.Version)
            .HasColumnName(c => c.RegionShown, "ClientRegion")
            .HasOne(c => c.Region).ViaLookup("ClientRegion")
            .HasOne(c => c.Parent).ViaLookup("ClientParent")
            .HasMany(c => c.Markets).ViaLookup("ClientMarkets");
        model.Entity<Region>().ToList("Lists/Regions").InSiteRole("Hub");
    }
}
