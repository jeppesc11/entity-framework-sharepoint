using System.Globalization;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>A number column keeps about 15 digits, so a longer whole number, such as a pallet number, would be saved as another one without a word.</summary>
public sealed class LongNumberTests
{
    /// <summary>Whole numbers that no number column keeps, and the property of their type.</summary>
    public static TheoryData<string, string, Action<Pallet>> TooLong => new()
    {
        { "a pallet number", "Code", p => p.Code = 370734000012345675 },
        { "one that a double does not hold", "Code", p => p.Code = 9007199254740993 },
        { "one of 16 digits", "Code", p => p.Code = 1000000000000001 },
        { "the smallest long", "Code", p => p.Code = long.MinValue },
        { "the largest long", "Code", p => p.Code = long.MaxValue },
        { "the largest ulong", "Serial", p => p.Serial = ulong.MaxValue },
        { "the largest decimal", "Price", p => p.Price = decimal.MaxValue },
        { "the smallest decimal", "Price", p => p.Price = decimal.MinValue },
        { "a decimal with zeros for a fraction", "Price", p => p.Price = 9007199254740993.00m },
    };

    [Theory]
    [MemberData(nameof(TooLong))]
    public async Task A_whole_number_of_more_than_15_digits_is_refused_in_an_Add_and_in_an_Update_and_nothing_is_sent(string number, string property, Action<Pallet> set)
    {
        _ = number;
        var gateway = Fake();
        await using var context = Context(gateway);
        var added = new Pallet();
        set(added);
        context.Pallets.Add(added);
        var addError = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        await using var other = Context(gateway.ForAnotherListContext());
        var read = await other.Pallets.SingleAsync(p => p.Id == 1);
        set(read);
        other.Pallets.Update(read);
        var updateError = await Assert.ThrowsAsync<InvalidChangeException>(() => other.SaveChangesAsync());

        foreach (var error in new[] { addError, updateError })
        {
            Assert.Equal(property, error.PropertyName);
            Assert.Contains($"'Pallet.{property}', written to column 'Its{property}'", error.Message);
            Assert.Contains("text column", error.Message);
            Assert.DoesNotMatch("[0-9]{4}", error.Message.Replace(Notes.CustomerSiteUrl, "", StringComparison.Ordinal));
        }

        const string leaveOut = "name the columns that the Update writes, without this one";
        Assert.DoesNotContain(leaveOut, addError.Message);
        Assert.Contains(leaveOut, updateError.Message);
        Assert.Empty(gateway.WriteBatches);
    }

    [Fact]
    public async Task A_number_that_the_column_keeps_is_saved_and_so_is_one_with_a_fraction()
    {
        var gateway = Fake();
        await using var context = Context(gateway);
        long[] codes = [999999999999999, -999999999999999, 5000000000000000000, 0];
        context.Pallets.AddRange(codes.Select(code => new Pallet { Code = code }));
        context.Pallets.Add(new Pallet { Serial = 5000000000000000000, Price = 1m / 3 });
        context.Pallets.Add(new Pallet { Price = 1234567890123456.78m });
        context.Pallets.Add(new Pallet { Weight = 370734000012345675d });

        Assert.Equal(7, await context.SaveChangesAsync());

        await using var reader = Context(gateway.ForAnotherListContext());
        Assert.Equal(codes, (await reader.Pallets.ToListAsync()).Where(p => p.Id != 1).Select(p => p.Code).OfType<long>());
    }

    [Fact]
    public async Task An_Update_that_does_not_write_the_column_is_not_refused_for_it()
    {
        var gateway = Fake();
        await using var context = Context(gateway);
        var pallet = await context.Pallets.SingleAsync(p => p.Id == 1);
        (pallet.Code, pallet.Weight) = (long.MaxValue, 12);
        context.Pallets.Update(pallet, p => p.Weight);

        Assert.Equal(1, await context.SaveChangesAsync());
    }

    /// <summary>PnP.Core gives a <c>double</c>, which holds 370734000012345984, and SharePoint shows and finds 370734000012346000.</summary>
    [Fact]
    public async Task A_number_past_what_a_double_counts_by_ones_is_read_as_SharePoint_shows_it_and_can_be_saved_again()
    {
        var gateway = Fake();
        gateway.ListAt("Lists/Pallets").Row(
            2, ("ItsCode", -370734000012346000d), ("ItsSerial", 12345678901234600000d), ("ItsPrice", 370734000012346000d), ("Weight", 370734000012346000d), ("owshiddenversion", 1));
        await using var context = Context(gateway);

        var pallet = (await context.Pallets.ToListAsync()).Single(p => p.Id == 2);

        Assert.Equal((-370734000012346000L, 12345678901234600000UL, 370734000012346000m, 370734000012346000d), (pallet.Code, pallet.Serial, pallet.Price, pallet.Weight));
        Assert.Equal([7, -370734000012346000], await context.Pallets.Select(p => p.Code).ToListAsync());
        context.Pallets.Update(pallet);
        Assert.Equal(1, await context.SaveChangesAsync());
        var saved = Assert.IsType<WriteRequest.Update>(Assert.Single(Assert.Single(gateway.WriteBatches).Requests)).Body;
        Assert.Contains("""
            "ItsCode":-370734000012346000,"ItsSerial":12345678901234600000,"ItsPrice":370734000012346000,
            """, saved);
    }

    [Theory]
    [InlineData("370734000012346000")]
    [InlineData("3.70734000012346E+17")]
    public async Task So_is_one_that_comes_through_a_Server_Join(string text)
    {
        var gateway = Fake();
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/Deliveries").Column("Pallet", FieldType.Lookup).Row(
            1, ("Pallet", Relations.Lookup(1)), ("Pallet_ItsCode", new Projected(1, text)), ("Pallet_ItsSerial", new Projected(1, text)), ("Pallet_ItsPrice", new Projected(1, text)),
            ("Pallet_Weight", new Projected(1, "")));
        await using var context = Context(gateway);

        var pallet = Assert.Single(await context.Deliveries.Include(d => d.Pallet).ToListAsync()).Pallet!;

        Assert.Equal((370734000012346000L, 370734000012346000UL, 370734000012346000m), (pallet.Code, pallet.Serial, pallet.Price));
        Assert.Equal(370734000012346000, Assert.Single(await context.Deliveries.Select(d => d.Pallet!.Code).ToListAsync()));
    }

    /// <summary>
    /// PnP.Core gives a <c>double</c>, and .NET before 11 rounds that to 15 digits when it becomes a <c>decimal</c>, but .NET 11 gives all that it holds: 1234.5599999999999454303178936.
    /// The library therefore rounds it itself. The number with more digits tells the two apart on every version, as .NET 10 rounds it to 868.327764267254.
    /// </summary>
    [Theory]
    [InlineData(1234.56, "1234.56")]
    [InlineData(-0.1, "-0.1")]
    [InlineData(1000, "1000")]
    [InlineData(999999999999.999, "999999999999.999")]
    [InlineData(0.0000001, "0.0000001")]
    [InlineData(868.3277642672546, "868.327764267255")]
    [InlineData(-0.0, "0")]
    [InlineData(1E-30, "0")]
    public async Task A_decimal_is_read_with_the_15_digits_that_SharePoint_keeps_whatever_NET_makes_of_a_double(double held, string price)
    {
        var gateway = Fake();
        gateway.ListAt("Lists/Pallets").Row(2, ("ItsPrice", held), ("owshiddenversion", 1));
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/Deliveries").Column("Pallet", FieldType.Lookup).Row(
            1, ("Pallet", Relations.Lookup(2)), ("Pallet_ItsPrice", new Projected(2, held.ToString("R", CultureInfo.InvariantCulture))));
        await using var context = Context(gateway);

        var pallet = (await context.Pallets.ToListAsync()).Single(p => p.Id == 2);
        decimal?[] read =
        [
            pallet.Price,
            (await context.Pallets.Select(p => p.Price).ToListAsync())[1],
            Assert.Single(await context.Deliveries.Include(d => d.Pallet).ToListAsync()).Pallet!.Price,
            Assert.Single(await context.Deliveries.Select(d => d.Pallet!.Price).ToListAsync()),
        ];
        context.Pallets.Update(pallet, p => p.Price);
        await context.SaveChangesAsync();
        var filter = await context.Pallets.Where(p => p.Price == pallet.Price).ToQueryPlanAsync();

        Assert.All(read, one => Assert.Equal(price, one!.Value.ToString(CultureInfo.InvariantCulture)));
        Assert.Equal($$"""{"ItsPrice":{{price}}}""", Assert.IsType<WriteRequest.Update>(Assert.Single(Assert.Single(gateway.WriteBatches).Requests)).Body);
        Assert.Contains($"""<Eq><FieldRef Name="ItsPrice" /><Value Type="Number">{price}</Value></Eq>""", Assert.Single(filter.Steps).Caml);
    }

    private static FakeSharePointGateway Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/Pallets")
            .Column("ItsCode", FieldType.Number)
            .Column("ItsSerial", FieldType.Number)
            .Column("ItsPrice", FieldType.Currency)
            .Column("Weight", FieldType.Number)
            .Row(1, ("ItsCode", 7d), ("owshiddenversion", 1));
        return gateway;
    }

    private static PalletsContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway));

    public sealed class Pallet
    {
        public int Id { get; set; }
        public long? Code { get; set; }
        public ulong? Serial { get; set; }
        public decimal? Price { get; set; }
        public double? Weight { get; set; }
    }

    public sealed class Delivery
    {
        public int Id { get; set; }
        public Pallet? Pallet { get; set; }
    }

    private sealed class PalletsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Pallet> Pallets { get; set; } = null!;
        public ListSet<Delivery> Deliveries { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Delivery>().ToList("Lists/Deliveries").InSiteRole("CustomerSite").HasOne(d => d.Pallet).ViaLookup("Pallet");
            model.Entity<Pallet>()
                .ToList("Lists/Pallets")
                .InSiteRole("CustomerSite")
                .HasColumnName(p => p.Code, "ItsCode")
                .HasColumnName(p => p.Serial, "ItsSerial")
                .HasColumnName(p => p.Price, "ItsPrice");
        }
    }
}
