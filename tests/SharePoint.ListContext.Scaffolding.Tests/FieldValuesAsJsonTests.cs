using System.Net;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// What the guides say of PnP.Core's field values in a web API. The real PnP.Core reads them here, over a stubbed connection, since it is what such a value
/// refers to that JSON stumbles on. If one of these goes red with another version of PnP.Core, the guides have to follow.
/// </summary>
public sealed partial class FieldValuesAsJsonTests
{
    /// <summary>What ASP.NET Core writes and reads JSON with, unless it is told otherwise.</summary>
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web);

    /// <summary>The columns of the products in the guide's sample: one of each type for which the tool writes a type of PnP.Core's, and a person.</summary>
    private static readonly ColumnSchema[] Columns =
    [
        new("Title", "Title", "Text"),
        new("Link", "Link", "URL"),
        new("Category", "Category", "TaxonomyFieldType"),
        new("Topics", "Topics", "TaxonomyFieldTypeMulti"),
        new("Supplier", "Supplier", "Lookup"),
        new("Suppliers", "Suppliers", "LookupMulti"),
        new("Seller", "Seller", "User"),
    ];

    /// <summary>
    /// A product with a value in every column, and one with none, as SharePoint answers a query that finds them. <c>GuideTests</c> reads such products from a tenant.
    /// </summary>
    private const string Items = """
        {
          "_ObjectType_": "SP.ListItem", "Id": 1, "Title": "Chairs",
          "Link": { "_ObjectType_": "SP.FieldUrlValue", "Url": "https://contoso.com/chairs", "Description": "Our chairs" },
          "Category": { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValue", "Label": "Furniture", "TermGuid": "d3ae298e-4ef5-489e-a572-26fa66dbc454", "WssId": 1 },
          "Topics": { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValueCollection", "_Child_Items_": [
            { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValue", "Label": "Office", "TermGuid": "91ef9969-e764-40c9-b77c-1db907b40363", "WssId": 2 },
            { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValue", "Label": "Wood", "TermGuid": "0c5d6f4b-1f0e-4f5b-9d2e-5b8a4a3f7c11", "WssId": 3 } ] },
          "Supplier": { "_ObjectType_": "SP.FieldLookupValue", "LookupId": 3, "LookupValue": "Fabrikam" },
          "Suppliers$SP.FieldLookupValue$  Array": [
            { "_ObjectType_": "SP.FieldLookupValue", "LookupId": 3, "LookupValue": "Fabrikam" },
            { "_ObjectType_": "SP.FieldLookupValue", "LookupId": 4, "LookupValue": "Northwind" } ],
          "Seller": { "_ObjectType_": "SP.FieldUserValue", "LookupId": 11, "LookupValue": "Ann", "Email": "ann@contoso.com" }
        },
        {
          "_ObjectType_": "SP.ListItem", "Id": 2, "Title": "Samples",
          "Link": null,
          "Category": null,
          "Topics": { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValueCollection", "_Child_Items_": [] },
          "Supplier": null,
          "Suppliers$SP.FieldLookupValue$  Array": [],
          "Seller": null
        }
        """;

    /// <summary>What the guide has you add to read a person's name.</summary>
    private const string SellerByName = """
        using PnP.Core.Model.SharePoint;
        using SharePoint.Lists;

        namespace Contoso.Sales;

        public partial class Product
        {
            /// <summary>The seller, by name.</summary>
            public IFieldUserValue? SellerUser { get; set; }
        }

        public partial class SalesContext
        {
            partial void OnModelCreatingPartial(ListModelBuilder model) =>
                model.Entity<Product>().Ignore(p => p.Seller).HasColumnName(p => p.SellerUser, "Seller");
        }
        """;

    /// <summary>What writing each property gives where the column has a value, and what where it has none.</summary>
    [Fact]
    public async Task A_field_value_cannot_be_written_as_JSON_not_even_an_empty_one_but_a_collection_can_while_it_holds_none()
    {
        var products = await RunAsync<object>("return await context.Products.ToListAsync();");

        Assert.Equal(
            [
                ("Link", "Property AutoIndexed was not yet loaded", "Property AutoIndexed was not yet loaded"),
                ("Category", "Property AutoIndexed was not yet loaded", "Property AutoIndexed was not yet loaded"),
                ("Topics", "Property AutoIndexed was not yet loaded", """{"values":[]}"""),
                ("Supplier", "Property AutoIndexed was not yet loaded", "Property LookupValue was not yet loaded"),
                ("Suppliers", "Property AutoIndexed was not yet loaded", """{"values":[]}"""),
                ("SellerUser", "Property Principal was not yet loaded", "Property Principal was not yet loaded"),
            ],
            FieldValuesOf(products[0].GetType()).Select(property => (property.Name, Written(property, products[0]), Written(property, products[1]))));
    }

    [Fact]
    public void An_Entity_cannot_be_read_from_JSON_that_has_a_field_value()
    {
        var product = Compile().Type("Contoso.Sales.Product");

        Assert.All(FieldValuesOf(product), property =>
        {
            Assert.Throws<NotSupportedException>(() => JsonSerializer.Deserialize($$$"""{"{{{property.Name}}}":{}}""", product, Json));
            Assert.NotNull(JsonSerializer.Deserialize($$$"""{"{{{property.Name}}}":null}""", product, Json));
        });
    }

    [Theory]
    [InlineData(Guides.Scaffolding)]
    [InlineData(Guides.Saving)]
    public void The_guides_name_every_type_that_is_tried_here_and_no_other(string guide) =>
        Assert.Equal(
            FieldValuesOf(Compile().Type("Contoso.Sales.Product")).Select(property => property.PropertyType.Name).Distinct().Order(StringComparer.Ordinal),
            TypeInText().Matches(Guides.Prose(guide)).Select(type => type.Groups[1].Value).Distinct().Order(StringComparer.Ordinal));

    [Fact]
    public async Task The_Select_of_the_guide_to_scaffolding_gives_the_parts_of_each_field_value_and_null_or_an_empty_list_where_there_is_none()
    {
        var products = await RunAsync<object>($"{Guides.FieldValues}\nreturn products;");

        Assert.Equal(
            [
                """{"title":"Chairs","url":"https://contoso.com/chairs","description":"Our chairs","category":"Furniture","topics":["Office","Wood"],"supplier":"Fabrikam","suppliers":["Fabrikam","Northwind"]}""",
                """{"title":"Samples","url":null,"description":null,"category":null,"topics":[],"supplier":null,"suppliers":[]}""",
            ],
            products.Select(product => JsonSerializer.Serialize(product, Json)));
    }

    [Fact]
    public async Task The_Select_in_the_text_of_the_guide_to_saving_gives_the_parts_of_a_hyperlink_and_null_where_there_is_none()
    {
        var select = Assert.Single(SelectInText().Matches(Guides.Prose(Guides.Saving))).Groups[1].Value;

        var products = await RunAsync<object>($"return await context.Products.Select({select}).ToListAsync();");

        Assert.Equal(
            [
                """{"title":"Chairs","url":"https://contoso.com/chairs","description":"Our chairs"}""",
                """{"title":"Samples","url":null,"description":null}""",
            ],
            products.Select(product => JsonSerializer.Serialize(product, Json)));
    }

    /// <summary>Why the guide's sample looks at the id of a lookup, and what it says of a person.</summary>
    [Theory]
    [InlineData("Supplier", "LookupValue", "Fabrikam")]
    [InlineData("SellerUser", "LookupValue", "Ann")]
    [InlineData("SellerUser", "Email", "ann@contoso.com")]
    public async Task What_an_empty_lookup_or_person_shows_ends_the_query_unless_its_id_is_looked_at_first(string property, string part, string value)
    {
        await Assert.ThrowsAsync<ClientException>(() => RunAsync<string>($"return await context.Products.Select(p => p.{property}!.{part}).ToListAsync();"));

        Assert.Equal([value, null], await RunAsync<string?>($"return await context.Products.Select(p => p.{property}!.LookupId > 0 ? p.{property}.{part} : null).ToListAsync();"));
    }

    /// <summary>What statements return that have a List Context of the products.</summary>
    private static async Task<IReadOnlyList<T>> RunAsync<T>(string statements)
    {
        var assembly = Compile($$"""
            using System.Linq;
            using System.Threading.Tasks;
            using Contoso.Sales;
            using PnP.Core.Model.SharePoint;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(SalesContext context)
                {
                    {{statements}}
                }
            }
            """);
        var list = HttpSharePoint.ListOf(
            Guid.NewGuid(), [.. Columns.Select(FakeSharePoint.SchemaOf).Select(column => new HttpSharePoint.Field(column.InternalName, column.Type, column.TypeAsString))]);
        await using var sharePoint = HttpSharePoint.ForListContexts();
        sharePoint.AnswerAlone = path => path.Contains("/_api/web/", StringComparison.Ordinal) ? (HttpStatusCode.OK, list) : null;
        sharePoint.Items = Items;
        await using var context = assembly.CreateContext(
            "Contoso.Sales.SalesContext",
            new ListContextOptions().BindSiteRole("Hub", HttpSharePoint.Site).UseGateway(sharePoint.CreateGateway()));
        return (IReadOnlyList<T>)await assembly.RunAsync(context);
    }

    /// <summary>The model scaffolded from a List of products with <see cref="Columns"/>, compiled together with this code.</summary>
    private static GeneratedAssembly Compile(params string[] code)
    {
        var products = Selected.List("Hub", "Lists/Products", Columns) with { EntityName = "Product" };
        return GeneratedAssembly.Compile(CodeGenerator.Generate([products], new ScaffoldOptions("SalesContext", "Contoso.Sales")).Files, [SellerByName, .. code]);
    }

    /// <summary>The properties of an Entity whose types are PnP.Core's.</summary>
    private static IEnumerable<PropertyInfo> FieldValuesOf(Type entity) =>
        entity.GetProperties().Where(property => property.PropertyType.Namespace == typeof(IFieldValue).Namespace);

    /// <summary>The JSON of what a property holds, or what PnP.Core says instead.</summary>
    private static string Written(PropertyInfo property, object entity)
    {
        try
        {
            return JsonSerializer.Serialize(property.GetValue(entity), property.PropertyType, Json);
        }
        catch (ClientException error)
        {
            return error.Message;
        }
    }

    [GeneratedRegex(@"`(IField\w+)\?`")]
    private static partial Regex TypeInText();

    [GeneratedRegex(@"`(p => new \{ [^`]*p\.Link[^`]*)`")]
    private static partial Regex SelectInText();
}
