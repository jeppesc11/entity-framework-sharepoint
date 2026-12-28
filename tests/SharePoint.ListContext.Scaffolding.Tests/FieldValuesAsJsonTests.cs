using System.Net;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// What the guides say of hyperlinks, terms, lookups and people as JSON, and of the files that have PnP.Core's types for them. The real PnP.Core reads them here, over a
/// stubbed connection, since it is what such a value of its own refers to that JSON stumbles on. If one of these goes red with another version of PnP.Core, the guides have to
/// follow.
/// </summary>
public sealed partial class FieldValuesAsJsonTests
{
    /// <summary>What ASP.NET Core writes and reads JSON with, unless it is told otherwise.</summary>
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web);

    /// <summary>The columns of the products that the guide speaks of, and of the List that <see cref="FieldValuesWrittenBy011"/> is of.</summary>
    private static readonly ColumnSchema[] Columns =
    [
        new("Title", "Title", "Text"),
        new("Link_x0020_", "Link", "URL"),
        new("Category", "Category", "TaxonomyFieldType"),
        new("Topics", "Topics", "TaxonomyFieldTypeMulti"),
        new("Supplier", "Supplier", "Lookup"),
        new("Suppliers", "Suppliers", "LookupMulti"),
        new("Seller", "Seller", "User"),
        new("Sellers", "Sellers", "UserMulti"),
        new("Colors", "Colors", "MultiChoice"),
    ];

    /// <summary>
    /// A product with a value in every column, and one with none, as SharePoint answers a query that finds them. <c>GuideTests</c> reads such products from a tenant.
    /// </summary>
    private const string Items = """
        {
          "_ObjectType_": "SP.ListItem", "Id": 1, "Title": "Chairs",
          "Link_x0020_": { "_ObjectType_": "SP.FieldUrlValue", "Url": "https://contoso.com/chairs", "Description": "Our chairs" },
          "Category": { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValue", "Label": "Furniture", "TermGuid": "d3ae298e-4ef5-489e-a572-26fa66dbc454", "WssId": 1 },
          "Topics": { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValueCollection", "_Child_Items_": [
            { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValue", "Label": "Office", "TermGuid": "91ef9969-e764-40c9-b77c-1db907b40363", "WssId": 2 },
            { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValue", "Label": "Wood", "TermGuid": "0c5d6f4b-1f0e-4f5b-9d2e-5b8a4a3f7c11", "WssId": 3 } ] },
          "Supplier": { "_ObjectType_": "SP.FieldLookupValue", "LookupId": 3, "LookupValue": "Fabrikam" },
          "Suppliers$SP.FieldLookupValue$  Array": [
            { "_ObjectType_": "SP.FieldLookupValue", "LookupId": 3, "LookupValue": "Fabrikam" },
            { "_ObjectType_": "SP.FieldLookupValue", "LookupId": 4, "LookupValue": "Northwind" } ],
          "Seller": { "_ObjectType_": "SP.FieldUserValue", "LookupId": 11, "LookupValue": "Ann", "Email": "ann@contoso.com" },
          "Sellers$SP.FieldUserValue$  Array": [ { "_ObjectType_": "SP.FieldUserValue", "LookupId": 11, "LookupValue": "Ann", "Email": "ann@contoso.com" } ],
          "Colors": [ "Red", "Blue" ]
        },
        {
          "_ObjectType_": "SP.ListItem", "Id": 2, "Title": "Samples",
          "Link_x0020_": null,
          "Category": null,
          "Topics": { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValueCollection", "_Child_Items_": [] },
          "Supplier": null,
          "Suppliers$SP.FieldLookupValue$  Array": [],
          "Seller": null,
          "Sellers$SP.FieldUserValue$  Array": [],
          "Colors": null
        }
        """;

    /// <summary>The file that the guide has you add to read a person's name, and the names of several.</summary>
    private static readonly ScaffoldedFile SellersShown = new("Product.Own.cs", """
        using System.Collections.Generic;
        using SharePoint.Lists;

        namespace Contoso.Sales;

        public partial class Product
        {
            /// <summary>The seller, by name. Save them through Seller.</summary>
            public LookupItemValue? SellerShown { get; set; }

            /// <summary>The sellers, by name. Save them through Sellers.</summary>
            public IReadOnlyList<LookupItemValue>? SellersShown { get; set; }
        }

        public partial class SalesContext
        {
            partial void OnModelCreatingPartial(ListModelBuilder model) =>
                model.Entity<Product>().HasColumnName(p => p.SellerShown, "Seller").HasColumnName(p => p.SellersShown, "Sellers");
        }
        """);

    /// <summary>The file that the guide has you add to read a person's e-mail.</summary>
    private static readonly ScaffoldedFile SellerWithEmail = new("Product.Own.cs", """
        using PnP.Core.Model.SharePoint;
        using SharePoint.Lists;

        namespace Contoso.Sales;

        public partial class Product
        {
            /// <summary>The seller, with the e-mail.</summary>
            public IFieldUserValue? SellerUser { get; set; }
        }

        public partial class SalesContext
        {
            partial void OnModelCreatingPartial(ListModelBuilder model) =>
                model.Entity<Product>().Ignore(p => p.Seller).HasColumnName(p => p.SellerUser, "Seller");
        }
        """);

    /// <summary>What the tool writes for the products now.</summary>
    private static IReadOnlyList<ScaffoldedFile> Files =>
        CodeGenerator.Generate([Selected.List("Hub", "Lists/Products", Columns) with { EntityName = "Product" }], new ScaffoldOptions("SalesContext", "Contoso.Sales")).Files;

    /// <summary>What 0.1.1 wrote for them.</summary>
    private static IReadOnlyList<ScaffoldedFile> FilesOf011 =>
        [new("Product.cs", FieldValuesWrittenBy011.Entity), new("SalesContext.cs", FieldValuesWrittenBy011.Context)];

    [Fact]
    public async Task A_product_is_written_as_the_JSON_that_the_guide_shows()
    {
        var chairs = (await RunAsync<object>(Files, "return await context.Products.ToListAsync();"))[0];

        var written = JsonNode.Parse(Written(chairs))!;
        var shown = JsonNode.Parse(Assert.Single(Guides.Samples(Guides.Scaffolding, "json")))!.AsObject();

        Assert.Equal(["title", "link", "category", "topics", "supplier"], shown.Select(property => property.Key));
        Assert.All(shown, property => Assert.Equal(property.Value!.ToJsonString(), written[property.Key]!.ToJsonString()));
    }

    [Fact]
    public async Task A_product_is_read_back_from_its_JSON_as_it_was_with_a_value_in_every_column_and_with_none()
    {
        var products = await RunAsync<object>(Files, "return await context.Products.ToListAsync();");

        Assert.Equal("""{"id":2,"title":"Samples","link":null,"category":null,"topics":[],"supplier":null,"suppliers":[],"seller":null,"sellers":[],"colors":null}""", Written(products[1]));
        Assert.All(products[0].GetType().GetProperties(), property => Assert.NotNull(property.GetValue(products[0])));
        Assert.All(products, product =>
        {
            var read = JsonSerializer.Deserialize(Written(product), product.GetType(), Json);
            Assert.All(product.GetType().GetProperties(), property => Assert.Equal(property.GetValue(product), property.GetValue(read)));
        });
    }

    [Fact]
    public async Task A_person_is_written_as_JSON_with_the_user_id_and_the_name_by_the_property_that_the_guide_has_you_add()
    {
        var products = await RunAsync<object>([.. Files, SellersShown], "return await context.Products.ToListAsync();");

        var written = products.Select(product => JsonNode.Parse(Written(product))!).ToList();
        Assert.Equal(["""{"lookupId":11,"lookupValue":"Ann"}""", null], written.Select(product => product["sellerShown"]?.ToJsonString()));
        Assert.Equal(["""[{"lookupId":11,"lookupValue":"Ann"}]""", "[]"], written.Select(product => product["sellersShown"]?.ToJsonString()));
        Assert.Equal([11, null], written.Select(product => (int?)product["seller"]));
    }

    /// <summary>What writing each property gives where the column has a value, and what where it has none.</summary>
    [Fact]
    public async Task A_value_of_PnP_Core_s_cannot_be_written_as_JSON_not_even_an_empty_one_but_a_collection_can_while_it_holds_none()
    {
        var products = await RunAsync<object>([.. FilesOf011, SellerWithEmail], "return await context.Products.ToListAsync();");

        Assert.Equal(
            [
                ("Link", "Property AutoIndexed was not yet loaded", "Property AutoIndexed was not yet loaded"),
                ("Category", "Property AutoIndexed was not yet loaded", "Property AutoIndexed was not yet loaded"),
                ("Topics", "Property AutoIndexed was not yet loaded", """{"values":[]}"""),
                ("Supplier", "Property AutoIndexed was not yet loaded", "Property LookupValue was not yet loaded"),
                ("Suppliers", "Property AutoIndexed was not yet loaded", """{"values":[]}"""),
                ("SellerUser", "Property Principal was not yet loaded", "Property Principal was not yet loaded"),
            ],
            ValuesOfPnPCore(products[0].GetType()).Select(property => (property.Name, WrittenOrRefused(property, products[0]), WrittenOrRefused(property, products[1]))));
    }

    [Fact]
    public void An_Entity_cannot_be_read_from_JSON_that_has_a_value_of_PnP_Core_s()
    {
        var product = GeneratedAssembly.Compile([.. FilesOf011, SellerWithEmail]).Type("Contoso.Sales.Product");

        Assert.All(ValuesOfPnPCore(product), property =>
        {
            Assert.Throws<NotSupportedException>(() => JsonSerializer.Deserialize($$$"""{"{{{property.Name}}}":{}}""", product, Json));
            Assert.NotNull(JsonSerializer.Deserialize($$$"""{"{{{property.Name}}}":null}""", product, Json));
        });
    }

    [Fact]
    public void The_guide_names_every_type_of_PnP_Core_s_that_is_tried_here_and_no_other() =>
        Assert.Equal(
            ValuesOfPnPCore(GeneratedAssembly.Compile([.. FilesOf011, SellerWithEmail]).Type("Contoso.Sales.Product")).Select(property => property.PropertyType.Name).Distinct().Order(StringComparer.Ordinal),
            TypeInText().Matches(Guides.Prose(Guides.Scaffolding)).Select(type => type.Groups[1].Value).Distinct().Order(StringComparer.Ordinal));

    [Fact]
    public async Task The_Select_in_the_text_of_the_guide_gives_a_person_s_e_mail_and_null_where_there_is_nobody()
    {
        var select = Assert.Single(SelectInText().Matches(Guides.Prose(Guides.Scaffolding))).Groups[1].Value;

        var products = await RunAsync<object>([.. Files, SellerWithEmail], $"return await context.Products.Select({select}).ToListAsync();");

        Assert.Equal(["""{"title":"Chairs","seller":"ann@contoso.com"}""", """{"title":"Samples","seller":null}"""], products.Select(Written));
    }

    /// <summary>Why the guide's <c>Select</c> looks at the id of a person, and what it says of one.</summary>
    [Theory]
    [InlineData("LookupValue", "Ann")]
    [InlineData("Email", "ann@contoso.com")]
    public async Task What_an_empty_person_shows_ends_the_query_unless_the_id_is_looked_at_first(string part, string value)
    {
        IReadOnlyList<ScaffoldedFile> files = [.. Files, SellerWithEmail];

        await Assert.ThrowsAsync<ClientException>(() => RunAsync<string>(files, $"return await context.Products.Select(p => p.SellerUser!.{part}).ToListAsync();"));

        Assert.Equal([value, null], await RunAsync<string?>(files, $"return await context.Products.Select(p => p.SellerUser!.LookupId > 0 ? p.SellerUser.{part} : null).ToListAsync();"));
    }

    [Fact]
    public async Task What_the_guide_has_you_change_does_with_the_files_of_today_what_it_did_with_those_of_0_1_1()
    {
        var before = await ShownAsync(FilesOf011, Changes, change => change.Before);
        var after = await ShownAsync(Files, Changes, change => change.After);

        Assert.Equal(
            [
                "https://contoso.com/chairs", "True", "Office, Wood", "https://contoso.com (Contoso)", "Furniture", "https://contoso.com (Contoso)",
                "", "False", "", "https://contoso.com (Contoso)", "Furniture", "https://contoso.com (Contoso)",
            ],
            before);
        Assert.Equal(before, after);
    }

    [Fact]
    public async Task What_the_guide_says_that_no_compiler_finds_throws_where_the_column_is_empty_but_not_in_a_Select_and_the_compiler_finds_the_rest()
    {
        foreach (var change in Changes.Take(2))
        {
            await Assert.ThrowsAsync<NullReferenceException>(() => ShownAsync(Files, [change], one => one.Before));
        }

        Assert.Equal(["https://contoso.com/chairs", null], await RunAsync<string?>(Files, "return await context.Products.Select(p => p.Link!.Url).ToListAsync();"));

        // It has no such member, cannot be converted, or can only be set when it is made.
        Assert.Equal(["CS1061", "CS0029", "CS0029", "CS8852"], Changes.Skip(2).Select(change => ErrorIn(ShowingOf([change], one => one.Before))));

        static string ErrorIn(string statements) =>
            CompilerError().Match(Assert.Throws<InvalidOperationException>(() => GeneratedAssembly.Compile(Files, ProgramOf(statements))).Message).Value;
    }

    /// <summary>The rows of the guide's table of what to change in one's code: how it was, and what it becomes.</summary>
    private static IReadOnlyList<(string Before, string After)> Changes { get; } =
        Change().Matches(Guides.Prose(Guides.Scaffolding)).Select(row => (row.Groups["before"].Value, row.Groups["after"].Value)).ToList();

    /// <summary>What the code of each change comes to for the first product, and then for the second.</summary>
    private static Task<IReadOnlyList<string>> ShownAsync(
        IReadOnlyList<ScaffoldedFile> files, IReadOnlyList<(string Before, string After)> changes, Func<(string Before, string After), string> code) =>
        RunAsync<string>(files, ShowingOf(changes, code));

    /// <summary>Statements that return what the code of each change gives, or what the property holds after it if it assigns one.</summary>
    private static string ShowingOf(IReadOnlyList<(string Before, string After)> changes, Func<(string Before, string After), string> code)
    {
        var shown = changes.Select(change => Assigned().Match(change.After) is { Success: true, Value: var property }
            ? $"{code(change)}; shown.Add(Show({property}));"
            : $"shown.Add(Show({code(change)}));");
        return $$"""
            var termId = Guid.Parse("d3ae298e-4ef5-489e-a572-26fa66dbc454");
            var shown = new List<string>();
            foreach (var product in await context.Products.ToListAsync())
            {
                {{string.Join('\n', shown)}}
            }

            return shown;
            """;
    }

    /// <summary>What statements return that have a List Context of the products.</summary>
    private static async Task<IReadOnlyList<T>> RunAsync<T>(IReadOnlyList<ScaffoldedFile> files, string statements)
    {
        var assembly = GeneratedAssembly.Compile(files, ProgramOf(statements));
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

    private static string ProgramOf(string statements) => $$"""
        using System;
        using System.Collections;
        using System.Collections.Generic;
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

            private static string Show(object? value) =>
                value switch
                {
                    IFieldUrlValue link => $"{link.Url} ({link.Description})",
                    HyperlinkValue link => $"{link.Url} ({link.Description})",
                    IFieldTaxonomyValue term => term.Label,
                    TermValue term => $"{term.Label}",
                    string text => text,
                    IEnumerable several => string.Join(", ", several.Cast<object>().Select(Show)),
                    _ => $"{value}",
                };
        }
        """;

    /// <summary>The properties of an Entity whose types are PnP.Core's.</summary>
    private static IEnumerable<PropertyInfo> ValuesOfPnPCore(Type entity) =>
        entity.GetProperties().Where(property => property.PropertyType.Namespace == typeof(IFieldValue).Namespace);

    private static string Written(object value) => JsonSerializer.Serialize(value, value.GetType(), Json);

    /// <summary>The JSON of what a property holds, or what PnP.Core says instead.</summary>
    private static string WrittenOrRefused(PropertyInfo property, object entity)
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

    [GeneratedRegex(@"`(p => new \{ [^`]*p\.SellerUser[^`]*)`")]
    private static partial Regex SelectInText();

    [GeneratedRegex(@"^\| `(?<before>[^`]*product[^`]*)` \| `(?<after>[^`]*product[^`]*)` \|$", RegexOptions.Multiline)]
    private static partial Regex Change();

    [GeneratedRegex(@"^product\.\w+(?= = )")]
    private static partial Regex Assigned();

    [GeneratedRegex(@"(?<=error )CS\d+")]
    private static partial Regex CompilerError();
}
