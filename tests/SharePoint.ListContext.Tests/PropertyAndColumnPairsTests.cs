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
        (new("Lookup", FieldType.Lookup), new FieldLookupValue(7), new FieldLookupValue(-1)),
        (new("Lookups", FieldType.Lookup, true), new FieldValueCollection([new FieldLookupValue(7)]), new FieldValueCollection()),
        (new("Person", FieldType.User), new FieldUserValue(7), new FieldUserValue(-1)),
        (new("People", FieldType.User, true), new FieldValueCollection([new FieldUserValue(7)]), new FieldUserValue(-1)),
        (new("Hyperlink", FieldType.URL), new FieldUrlValue("https://contoso.com"), new StubUrlValue(null, null)),
        (new("Term", FieldType.Invalid, false, "TaxonomyFieldType"), new FieldTaxonomyValue(Guid.NewGuid(), "Red"), new StubTermValue(Guid.Empty, null)),
        (new("Terms", FieldType.Invalid, true, "TaxonomyFieldTypeMulti"), new FieldValueCollection([new FieldTaxonomyValue(Guid.NewGuid(), "Red")]), new FieldValueCollection()),
    ];

    /// <summary>The pairs that validate, and are read, but not saved.</summary>
    private static readonly string[] OnlyRead = ["IFieldLookupValue Lookup", "IFieldLookupValue Person", "IFieldValueCollection Lookups", "IFieldValueCollection Terms"];

    public static TheoryData<Type> PropertyTypes =>
    [
        typeof(string), typeof(IReadOnlyList<string>), typeof(double?), typeof(decimal?), typeof(int?), typeof(IReadOnlyList<int>), typeof(bool?),
        typeof(DateTime?), typeof(DateTimeOffset?), typeof(DateOnly?), typeof(Color?), typeof(IFieldLookupValue), typeof(IFieldUserValue), typeof(IFieldUrlValue),
        typeof(IFieldTaxonomyValue), typeof(IFieldValueCollection),
    ];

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
            var gateway = new FakeSharePointGateway();
            var list = gateway.AddList(SiteUrl, "Lists/Items").Row(1, ("Value", value)).Row(2, ("Value", none));
            list.Columns.Add(column with { InternalName = "Value" });
            await using var context = new ItemsContext<T>(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(SiteUrl)).UseGateway(gateway));
            if (await Record.ExceptionAsync(() => context.ValidateModelAsync()) is not null)
            {
                continue;
            }

            var pair = $"{(Nullable.GetUnderlyingType(typeof(T)) ?? typeof(T)).Name} {column.InternalName}";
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
