using PnP.Core.Model.SharePoint;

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

    private sealed class PalletsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Pallet> Pallets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Pallet>()
                .ToList("Lists/Pallets")
                .InSiteRole("CustomerSite")
                .HasColumnName(p => p.Code, "ItsCode")
                .HasColumnName(p => p.Serial, "ItsSerial")
                .HasColumnName(p => p.Price, "ItsPrice");
    }
}
