using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What validation, reading and saving each say about a property type on a column type must agree: a pair that validates is
/// read, with a value and without, and saved, unless it is one of those known to be only read.
/// </summary>
public sealed class PropertyAndColumnPairsTests
{
    private const string SiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    /// <summary>Each column, with a value and with none as PnP.Core gives them. Validation does not judge Calculated and Computed ones.</summary>
    private static readonly (ColumnSchema Column, object Value, object? None)[] Columns =
    [
        (new("Text", FieldType.Text), "Red", null),
        (new("Note", FieldType.Note), "Red", null),
        (new("Choice", FieldType.Choice), "Red", null),
        (new("MultiChoice", FieldType.MultiChoice), new List<string> { "Red" }, null),
        (new("Boolean", FieldType.Boolean), true, null),
        (new("DateTime", FieldType.DateTime), new DateTime(2026, 6, 14, 22, 0, 0, DateTimeKind.Utc), null),
        (new("DateOnly", FieldType.DateTime) { IsDateOnly = true }, new DateTime(2026, 6, 15, 0, 0, 0, DateTimeKind.Utc), null),
        (new("Number", FieldType.Number), 7d, null),
        (new("Currency", FieldType.Currency), 7d, null),
        (new("Integer", FieldType.Integer), 7, null),
        (new("Lookup", FieldType.Lookup), new Projected(7, "Red"), new FieldLookupValue(-1)),
        (new("Lookups", FieldType.Lookup, true), new FieldValueCollection([new Projected(7, "Red")]), new FieldValueCollection()),
        (new("Person", FieldType.User), new StubPersonValue(7, "Ann"), new FieldUserValue(-1)),
        (new("People", FieldType.User, true), new FieldValueCollection([new StubPersonValue(7, "Ann")]), new FieldUserValue(-1)),
        (new("Hyperlink", FieldType.URL), new FieldUrlValue("https://contoso.com"), new StubUrlValue(null, null)),
        (new("Term", FieldType.Invalid, false, "TaxonomyFieldType"), new FieldTaxonomyValue(Guid.NewGuid(), "Red"), new StubTermValue(Guid.Empty, null)),
        (new("Terms", FieldType.Invalid, true, "TaxonomyFieldTypeMulti"), new FieldValueCollection([new FieldTaxonomyValue(Guid.NewGuid(), "Red")]), new FieldValueCollection()),
    ];

    /// <summary>The pairs that validate, and are read, but not saved.</summary>
    private static readonly string[] OnlyRead =
    [
        "IFieldLookupValue Lookup", "IFieldLookupValue Person", "IFieldValueCollection Lookups", "IFieldValueCollection Terms",
        "LookupItemValue Lookup", "LookupItemValue Person", "IReadOnlyList<LookupItemValue> Lookups", "IReadOnlyList<LookupItemValue> People", "IReadOnlyList<TermValue> Terms",
    ];

    public static TheoryData<Type> PropertyTypes =>
    [
        typeof(string), typeof(IReadOnlyList<string>), typeof(double?), typeof(decimal?), typeof(int?), typeof(IReadOnlyList<int>), typeof(bool?),
        typeof(DateTime?), typeof(DateTimeOffset?), typeof(DateOnly?), typeof(Color?), typeof(IFieldLookupValue), typeof(IFieldUserValue), typeof(IFieldUrlValue),
        typeof(IFieldTaxonomyValue), typeof(IFieldValueCollection), typeof(HyperlinkValue), typeof(TermValue), typeof(IReadOnlyList<TermValue>), typeof(LookupItemValue),
        typeof(IReadOnlyList<LookupItemValue>),
    ];

    /// <summary>One of the library's own types is for the columns that PnP.Core's type for the same is for, and for no other.</summary>
    [Theory]
    [InlineData(typeof(HyperlinkValue), "Hyperlink")]
    [InlineData(typeof(TermValue), "Term")]
    [InlineData(typeof(IReadOnlyList<TermValue>), "Terms")]
    [InlineData(typeof(LookupItemValue), "Lookup", "Person")]
    [InlineData(typeof(IReadOnlyList<LookupItemValue>), "Lookups", "People")]
    [InlineData(typeof(List<LookupItemValue>), "Lookups", "People")]
    public async Task An_own_type_validates_on_the_columns_it_is_for_and_on_no_other(Type propertyType, params string[] columns) =>
        Assert.Equal(columns, await (Task<List<string>>)typeof(PropertyAndColumnPairsTests)
            .GetMethod(nameof(ValidatedAsync), System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!
            .MakeGenericMethod(propertyType).Invoke(null, null)!);

    private static async Task<List<string>> ValidatedAsync<T>()
    {
        var validated = new List<string>();
        foreach (var (column, _, _) in Columns)
        {
            await using var context = Context<T>(column, out _);
            if (await Record.ExceptionAsync(() => context.ValidateModelAsync()) is null)
            {
                validated.Add(column.InternalName);
            }
        }

        return validated;
    }

    [Theory]
    [MemberData(nameof(PropertyTypes))]
    public async Task What_validates_is_read_and_saved(Type propertyType) =>
        Assert.Equal([], await (Task<List<string>>)typeof(PropertyAndColumnPairsTests)
            .GetMethod(nameof(DisagreementsAsync), System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static)!
            .MakeGenericMethod(propertyType).Invoke(null, null)!);

    private static async Task<List<string>> DisagreementsAsync<T>()
    {
        var disagreements = new List<string>();
        foreach (var (column, value, none) in Columns)
        {
            await using var context = Context<T>(column, out var list);
            list.Row(1, ("Value", value)).Row(2, ("Value", none));
            if (await Record.ExceptionAsync(() => context.ValidateModelAsync()) is not null)
            {
                continue;
            }

            var pair = $"{Modeling.PropertyTypes.NameOf(typeof(T))} {column.InternalName}";
            if (await Record.ExceptionAsync(() => context.Items.ToListAsync()) is not null)
            {
                disagreements.Add($"{pair} is not read");
            }

            context.Items.Add(new Item<T>());
            var saved = await Record.ExceptionAsync(() => context.SaveChangesAsync()) is null;
            if (saved == OnlyRead.Contains(pair))
            {
                disagreements.Add($"{pair} is {(saved ? "saved" : "not saved")}");
            }
        }

        return disagreements;
    }

    /// <summary>A context for a List with one column, which its Entity holds as a <typeparamref name="T"/>.</summary>
    private static ItemsContext<T> Context<T>(ColumnSchema column, out FakeSharePointGateway.FakeList list)
    {
        var gateway = new FakeSharePointGateway();
        list = gateway.AddList(SiteUrl, "Lists/Items");
        list.Columns.Add(column with { InternalName = "Value" });
        return new ItemsContext<T>(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));
    }

    public enum Color
    {
        Red,
    }

    public sealed class Item<T>
    {
        public int Id { get; set; }
        public T Value { get; set; } = default!;
    }

    private sealed class ItemsContext<T>(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Item<T>> Items { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Item<T>>().ToList("Lists/Items").InSiteRole("CustomerSite");
    }
}
