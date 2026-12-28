using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// How the production gateway asks for items, and what it makes of the columns and values in SharePoint's answers, with PnP.Core over a stubbed connection. The fake that
/// most unit tests put in its place starts from what it makes of them.
/// </summary>
public sealed class PnPCoreGatewayReadingTests
{
    private static readonly ResolvedList List = new(new("11111111-1111-1111-1111-111111111111"), ListIdentity.Url("Lists/Notes"));

    /// <summary>Otherwise SharePoint gives them in the time zone of the Site, and may give less than all items without saying so.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task A_query_asks_for_dates_in_UTC_and_for_an_answer_in_parts_only_if_it_allows_that(bool allowsParts)
    {
        await using var sharePoint = await ServingAsync(new HttpSharePoint.Field("Title", FieldType.Text));

        await QueryAsync(sharePoint, allowsParts);

        var query = sharePoint.SentAs.Last().Body;
        Assert.Contains("""<Property Name="DatesInUtc" Type="Boolean">true</Property>""", query);
        Assert.Equal(allowsParts, query.Contains("""<Property Name="AllowIncrementalResults" Type="Boolean">true</Property>""", StringComparison.Ordinal));
    }

    [Fact]
    public async Task A_column_has_the_name_and_the_type_that_SharePoint_gives_and_is_required_read_only_or_hidden_where_it_says_so()
    {
        var columns = await ReadAsync(
            new("Title", FieldType.Text) { Title = "Titel", Required = true },
            new("Created", FieldType.DateTime) { ReadOnlyField = true },
            new("ContentType", FieldType.Computed) { Hidden = true },
            new("Place", FieldType.Invalid, "Location"));

        Assert.Equal(
            [
                ("Title", FieldType.Text, "Text", true, false, false),
                ("Created", FieldType.DateTime, "DateTime", false, true, false),
                ("ContentType", FieldType.Computed, "Computed", false, false, true),
                ("Place", FieldType.Invalid, "Location", false, false, false),
            ],
            columns.Select(c => (c.InternalName, c.Type, c.TypeAsString, c.Required, c.ReadOnlyField, c.Hidden)));
    }

    /// <summary>An Add may leave out a required column with a default value, since SharePoint fills it. With an empty one it does not.</summary>
    [Fact]
    public async Task A_column_has_its_default_value_and_none_if_that_is_an_empty_text()
    {
        var columns = await ReadAsync(
            new("Stage", FieldType.Text) { DefaultValue = "Planned" },
            new("Note", FieldType.Text) { DefaultValue = "" },
            new("Title", FieldType.Text) { DefaultValue = null });

        Assert.Equal(["Planned", null, null], columns.Select(column => column.DefaultValue));
    }

    [Fact]
    public async Task A_Choice_column_has_its_choices_and_says_whether_it_takes_others_and_no_other_column_has_any()
    {
        var columns = await ReadAsync(
            new("Stage", FieldType.Choice) { Choices = ["Planned", "In progress"] },
            new("Tags", FieldType.MultiChoice) { Choices = ["Red"], FillInChoice = true },
            new("Title", FieldType.Text));

        Assert.Equal(["Planned", "In progress"], columns[0].Choices);
        Assert.Equal(["Red"], columns[1].Choices);
        Assert.Null(columns[2].Choices);
        Assert.Equal([false, true, false], columns.Select(column => column.FillInChoice));
    }

    /// <summary>SharePoint has the format of a column in one property. For a number, 0 says that it has no decimals.</summary>
    [Fact]
    public async Task A_DateTime_column_holds_only_a_date_if_SharePoint_shows_it_without_a_time()
    {
        var columns = await ReadAsync(
            new("Day", FieldType.DateTime) { DisplayFormat = 0 },
            new("Due", FieldType.DateTime) { DisplayFormat = 1 },
            new("Pieces", FieldType.Number) { DisplayFormat = 0 },
            new("Title", FieldType.Text));

        Assert.Equal(["Day"], columns.Where(column => column.IsDateOnly).Select(column => column.InternalName));
    }

    /// <summary>Its kind is the same for one value and for several.</summary>
    [Fact]
    public async Task A_lookup_person_or_managed_metadata_column_holds_several_values_if_its_type_by_name_says_so()
    {
        var columns = await ReadAsync(
            new("Customer", FieldType.Lookup),
            new("Customers", FieldType.Lookup, "LookupMulti"),
            new("Owner", FieldType.User),
            new("Reviewers", FieldType.User, "UserMulti"),
            new("Category", FieldType.Invalid, "TaxonomyFieldType"),
            new("Topics", FieldType.Invalid, "TaxonomyFieldTypeMulti"));

        Assert.Equal(["Customers", "Reviewers", "Topics"], columns.Where(column => column.AllowsMultipleValues).Select(column => column.InternalName));
    }

    [Fact]
    public async Task An_extra_column_that_a_lookup_shows_is_told_from_the_lookup()
    {
        var columns = await ReadAsync(
            new("Customer", FieldType.Lookup),
            new("Customer_x003a_City", FieldType.Lookup) { IsDependentLookup = true },
            new("Title", FieldType.Text));

        Assert.Equal(["Customer_x003a_City"], columns.Where(column => column.IsDependentLookup).Select(column => column.InternalName));
    }

    [Fact]
    public async Task A_calculated_column_says_what_it_gives_and_no_other_column_does()
    {
        var columns = await ReadAsync(
            new("Label", FieldType.Calculated) { OutputType = FieldType.Text },
            new("Total", FieldType.Calculated) { OutputType = FieldType.Number },
            new("Amount", FieldType.Number));

        Assert.Equal([FieldType.Text, FieldType.Number, null], columns.Select(column => column.ResultType));
    }

    [Fact]
    public async Task A_List_has_the_content_types_that_SharePoint_gives_it()
    {
        await using var sharePoint = await ServingAsync(new HttpSharePoint.Field("Title", FieldType.Text));

        var schema = await sharePoint.Gateway.LoadSchemaAsync(HttpSharePoint.Site, List, again: false, kept: null, CancellationToken.None);

        Assert.Equal([new ContentTypeSchema("0x0100A1", "Item")], schema!.ContentTypes);
    }

    /// <summary>PnP.Core does not know the type, and leaves it as SharePoint's answer has it (verified on a tenant).</summary>
    [Fact]
    public async Task The_id_of_an_items_content_type_becomes_a_text()
    {
        await using var sharePoint = await ServingAsync(new("Title", FieldType.Text), new("ContentTypeId", FieldType.ContentTypeId));
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":1,"Title":"A","ContentTypeId":{"_ObjectType_":"SP.ContentTypeId","StringValue":"0x0100A1"}}""";

        var values = Assert.Single((await QueryAsync(sharePoint)).Rows).Values;

        Assert.Equal("0x0100A1", values["ContentTypeId"]);
        Assert.Equal("A", values["Title"]);
    }

    /// <summary>
    /// CSOM writes a date and a GUID as texts too, and PnP.Core goes by the text alone. JSON has several ways to write a slash, and nothing says which one SharePoint uses where.
    /// </summary>
    [Theory]
    [InlineData("Date(tbd)", """\u002f""")]
    [InlineData("Date(tbd)", """\/""")]
    [InlineData("Date(tbd)", "/")]
    [InlineData("Date(0)", """\u002f""")]
    [InlineData("Date(0)", """\/""")]
    [InlineData("Date(0)", "/")]
    [InlineData("Date(2026,11,28,10,30,0,0)", """\/""")]
    [InlineData("Guid(d3ae298e-4ef5-489e-a572-26fa66dbc454)", """\u002f""")]
    [InlineData("Guid(d3ae298e-4ef5-489e-a572-26fa66dbc454)", """\/""")]
    [InlineData("Guid(d3ae298e-4ef5-489e-a572-26fa66dbc454)", "/")]
    public async Task A_text_that_looks_like_a_date_or_a_GUID_is_read_as_it_is_beside_the_other_items(string text, string slash)
    {
        await using var sharePoint = await ServingAsync(
            new("Title", FieldType.Text), new("Notes", FieldType.Note), new("Stage", FieldType.Choice), new("Label", FieldType.Calculated) { OutputType = FieldType.Text });
        var sent = $"\"{slash}{text}{slash}\"";
        sharePoint.Items =
            """{"_ObjectType_":"SP.ListItem","Id":1,"Title":"Chairs","Notes":"By \u002fDate(0)\u002f","Stage":"Open","Label":""},""" +
            $$"""{"_ObjectType_":"SP.ListItem","Id":2,"Title":{{sent}},"Notes":{{sent}},"Stage":{{sent}},"Label":{{sent}}},""" +
            """{"_ObjectType_":"SP.ListItem","Id":3,"Title":null,"Notes":null,"Stage":null,"Label":null}""";

        var rows = (await QueryAsync(sharePoint)).Rows;

        Assert.Equal(["Chairs", $"/{text}/", null], rows.Select(row => row.Values["Title"]));
        Assert.Equal(["By /Date(0)/", $"/{text}/", null], rows.Select(row => row.Values["Notes"]));
        Assert.Equal(["Open", $"/{text}/", null], rows.Select(row => row.Values["Stage"]));
        Assert.Equal(["", $"/{text}/", null], rows.Select(row => row.Values["Label"]));
        Assert.Single(sharePoint.Sent, url => url.EndsWith("ProcessQuery", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Beside_a_text_that_looks_like_a_date_every_other_value_is_read_as_before()
    {
        await using var sharePoint = await ServingAsync(
            new("Title", FieldType.Text),
            new("Description", FieldType.Text),
            new("Due", FieldType.DateTime),
            new("Next", FieldType.Calculated) { OutputType = FieldType.DateTime },
            new("GUID", FieldType.Guid),
            new("Tags", FieldType.MultiChoice),
            new("Link", FieldType.URL),
            new("Topics", FieldType.Invalid, "TaxonomyFieldTypeMulti"));
        sharePoint.Items =
            """
            {"_ObjectType_":"SP.ListItem","Id":1,"Title":"\u002fDate(tbd)\u002f","Description":"\u002fDate(0)\u002f",
             "Due":"\/Date(2026,11,28,10,30,0,0)\/","Next":"\/Date(1767225600000)\/","GUID":"\/Guid(d3ae298e-4ef5-489e-a572-26fa66dbc454)\/","Tags":["\u002fDate(0)\u002f"],
             "Link":{"_ObjectType_":"SP.FieldUrlValue","Description":"\u002fDate(0)\u002f","Url":"https://contoso.com"},
             "Customer_City":{"_ObjectType_":"SP.FieldLookupValue","LookupId":7,"LookupValue":"\u002fDate(tbd)\u002f"},
             "Topics":{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValueCollection","_Child_Items_":[{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValue","Label":"Cloud","TermGuid":"d3ae298e-4ef5-489e-a572-26fa66dbc454","WssId":1}]}}
            """;

        var values = Assert.Single((await QueryAsync(sharePoint)).Rows).Values;

        Assert.Equal("/Date(tbd)/", values["Title"]);
        Assert.Equal("/Date(0)/", values["Description"]);
        Assert.Equal(new DateTime(2026, 12, 28, 10, 30, 0), values["Due"]);
        Assert.Equal(new DateTime(2026, 1, 1), values["Next"]);
        Assert.Equal(new Guid("d3ae298e-4ef5-489e-a572-26fa66dbc454"), values["GUID"]);
        Assert.Equal(["/Date(0)/"], Assert.IsAssignableFrom<IEnumerable<string>>(values["Tags"]));
        Assert.Equal("/Date(0)/", Assert.IsAssignableFrom<IFieldUrlValue>(values["Link"]).Description);
        Assert.Equal("/Date(tbd)/", Assert.IsAssignableFrom<IFieldLookupValue>(values["Customer_City"]).LookupValue);
        Assert.Equal("Cloud", Assert.IsAssignableFrom<IFieldTaxonomyValue>(Assert.Single(Assert.IsAssignableFrom<IFieldValueCollection>(values["Topics"]).Values)).Label);
    }

    [Theory]
    [InlineData("370734000012346000")]
    [InlineData("3.70734000012346E+17")]
    public async Task A_long_whole_number_is_the_double_that_is_nearest_to_it(string json)
    {
        await using var sharePoint = await ServingAsync(new HttpSharePoint.Field("Amount", FieldType.Number));
        sharePoint.Items = $$"""{"_ObjectType_":"SP.ListItem","Id":1,"Amount":{{json}}}""";

        Assert.Equal(370734000012345984d, Assert.Single((await QueryAsync(sharePoint)).Rows).Values["Amount"]);
    }

    private static CamlQueryRequest Everything(bool allowsParts) => new(HttpSharePoint.Site, List.Id, "<View />", PagingInfo: null, allowsParts, ColumnsSince: default);

    private static Task<CamlQueryPage> QueryAsync(HttpSharePoint sharePoint, bool allowsParts = true) =>
        sharePoint.Gateway.ExecuteCamlQueryAsync(Everything(allowsParts), CancellationToken.None);

    /// <summary>What the gateway makes of these columns of a List.</summary>
    private static async Task<IReadOnlyList<ColumnSchema>> ReadAsync(params HttpSharePoint.Field[] columns)
    {
        await using var sharePoint = await ServingAsync(columns);
        return (await sharePoint.Gateway.LoadSchemaAsync(HttpSharePoint.Site, List, again: false, kept: null, CancellationToken.None))!.Columns;
    }

    /// <summary>A Site whose List has these columns.</summary>
    private static async Task<HttpSharePoint> ServingAsync(params HttpSharePoint.Field[] columns)
    {
        var sharePoint = await HttpSharePoint.ConnectAsync();
        sharePoint.Lists[List.Id] = HttpSharePoint.ListOf(List.Id, columns);
        return sharePoint;
    }
}
