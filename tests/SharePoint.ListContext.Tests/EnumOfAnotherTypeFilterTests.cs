using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>Filters on enums that C# compares as another type than their own, since it has no comparison of a <c>byte</c> or a <c>short</c>, or since the filter says so.</summary>
public sealed class EnumOfAnotherTypeFilterTests
{
    private static readonly List<Size> Sizes = [Size.Small, Size.Big];
    private static readonly List<Shift?> Shifts = [Shift.Early, Shift.Late];
    private static readonly short[] Floors = [-300, 300];

    public static TheoryData<Expression<Func<Parcel, bool>>, string> Filters => new()
    {
        { p => p.Size == Size.Big, Is("Eq", "Size", "Big") },
        { p => p.Shift == Shift.Early, Is("Eq", "Shift", "Early") },
        { p => p.Floor == Floor.Cellar, Is("Eq", "Floor", "Cellar") },
        { p => p.Zone == Zone.Far, Is("Eq", "Zone", "Far") },
        { p => p.Size != Size.Big, OrEmpty("Size", "Big") },
        { p => p.Shift != Shift.Early, OrEmpty("Shift", "Early") },
        { p => p.Floor != Floor.Cellar, OrEmpty("Floor", "Cellar") },
        { p => p.Zone != Zone.Far, OrEmpty("Zone", "Far") },
        { p => Sizes.Contains(p.Size!.Value), In("Size", "Small", "Big") },
        { p => Shifts.Contains(p.Shift), In("Shift", "Early", "Late") },
        { p => new[] { Floor.Cellar, Floor.Attic }.Contains(p.Floor!.Value), In("Floor", "Cellar", "Attic") },
        { p => new[] { Zone.Near, Zone.Far }.Contains(p.Zone!.Value), In("Zone", "Near", "Far") },
        { p => Size.Big == p.Size!.Value, Is("Eq", "Size", "Big") },
        { p => (int?)p.Size == 2, Is("Eq", "Size", "Big") },
        { p => (long?)p.Shift == -1, Is("Eq", "Shift", "Early") },
        { p => (decimal?)p.Size == 2m, Is("Eq", "Size", "Big") },
        { p => (double?)p.Zone == 60000d, Is("Eq", "Zone", "Far") },
        { p => Floors.Contains((short)p.Floor!), In("Floor", "Cellar", "Attic") },
        { p => (long?)p.Color == 1, Is("Eq", "Color", "Green") },
    };

    [Theory]
    [MemberData(nameof(Filters))]
    public async Task It_sends_the_name_of_the_choice_as_for_an_enum_of_int(Expression<Func<Parcel, bool>> filter, string where)
    {
        await using var context = Context();

        var plan = await context.Parcels.Where(filter).ToQueryPlanAsync();

        Assert.Contains($"<Where>{where}</Where>", Assert.Single(plan.Steps).Caml);
    }

    /// <summary>The first keeps 2 of the number in a <c>byte</c>, which is <see cref="Size.Big"/>, and the others likewise.</summary>
    public static TheoryData<Expression<Func<Parcel, bool>>, string> NoMembers => new()
    {
        { p => (int?)p.Size == 258, "a value that is not a member of enum Size" },
        { p => (int?)p.Size != 258, "a value that is not a member of enum Size" },
        { p => (int?)p.Shift == 255, "a value that is not a member of enum Shift" },
        { p => (int?)p.Floor == 65236, "a value that is not a member of enum Floor" },
        { p => (int?)p.Zone == -5536, "a value that is not a member of enum Zone" }, // A number as the caller writes it.
        { p => new[] { 1, 258 }.Contains((int)p.Size!), "a value that is not a member of enum Size" },
        { p => (long?)p.Color == 4294967297, "a value that is not a member of enum Color" },
        { p => (decimal?)p.Size == 2.5m, "a value that is not a member of enum Size" },
    };

    [Theory]
    [MemberData(nameof(NoMembers))]
    public async Task A_number_that_no_member_has_is_refused(Expression<Func<Parcel, bool>> filter, string reason)
    {
        await using var context = Context();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Parcels.Where(filter).ToListAsync());

        Assert.Contains(reason, error.Message);
    }

    /// <summary>C# would find the members whose number is made another by the cast.</summary>
    [Fact]
    public async Task A_cast_to_a_type_that_does_not_hold_every_member_is_refused()
    {
        await using var context = Context();

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Parcels.Where(p => (byte?)p.Floor == 44).ToListAsync());

        Assert.Contains("a cast to byte may change which items match; ask of p.Floor itself", error.Message);
    }

    private static string Is(string comparison, string column, string choice) =>
        $"""<{comparison}><FieldRef Name="{column}" /><Value Type="Choice">{choice}</Value></{comparison}>""";

    private static string OrEmpty(string column, string choice) =>
        $"""<Or>{Is("Neq", column, choice)}<IsNull><FieldRef Name="{column}" /></IsNull></Or>""";

    private static string In(string column, params string[] choices) =>
        $"""<In><FieldRef Name="{column}" /><Values>{string.Concat(choices.Select(choice => $"""<Value Type="Choice">{choice}</Value>"""))}</Values></In>""";

    private static ParcelsContext Context()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Parcels")
            .Column("Size", FieldType.Choice).Column("Shift", FieldType.Choice).Column("Floor", FieldType.Choice).Column("Zone", FieldType.Choice)
            .Column("Color", FieldType.Choice);
        return new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));
    }

    public enum Size : byte
    {
        Small = 1,
        Big = 2,
    }

    public enum Shift : sbyte
    {
        Early = -1,
        Late = 1,
    }

    public enum Floor : short
    {
        Cellar = -300,
        Attic = 300,
    }

    public enum Zone : ushort
    {
        Near = 1,
        Far = 60000,
    }

    public enum Color
    {
        Red,
        Green,
    }

    public sealed class Parcel
    {
        public int Id { get; set; }
        public Size? Size { get; set; }
        public Shift? Shift { get; set; }
        public Floor? Floor { get; set; }
        public Zone? Zone { get; set; }
        public Color? Color { get; set; }
    }

    private sealed class ParcelsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Parcel> Parcels { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Parcel>().ToList("Lists/Parcels").InSiteRole("CustomerSite");
    }
}
