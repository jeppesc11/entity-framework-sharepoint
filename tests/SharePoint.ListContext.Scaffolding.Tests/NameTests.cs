using System.Globalization;
using System.Reflection;
using System.Text.RegularExpressions;
using SharePoint.Lists.Gateway;
using SharePoint.Lists.Tests;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>What Entities, ListSets and properties are called: valid, readable C#, and the same names every time.</summary>
public sealed class NameTests
{
    private const string Site = "https://contoso.sharepoint.com/sites/customer-1";

    private static readonly ScaffoldOptions Options = new("PortalContext", "Contoso.Portal");

    /// <summary>What <see cref="char.ToUpperInvariant"/> makes of a letter and .NET Framework 4.8 knows, in ranges that also have the small letters in between.</summary>
    private static readonly IReadOnlyList<(char First, char Last)> CapitalsOfUnicode8 =
    [
        ('\u0041', '\u005A'), ('\u00C0', '\u00DE'), ('\u0100', '\u012E'), ('\u0132', '\u0136'), ('\u0139', '\u0147'), ('\u014A', '\u017D'),
        ('\u0181', '\u018B'), ('\u018E', '\u0198'), ('\u019C', '\u01A9'), ('\u01AC', '\u01B8'), ('\u01BC', '\u01BC'), ('\u01C4', '\u01C4'),
        ('\u01C7', '\u01C7'), ('\u01CA', '\u01CA'), ('\u01CD', '\u01DB'), ('\u01DE', '\u01EE'), ('\u01F1', '\u01F1'), ('\u01F4', '\u0232'),
        ('\u023A', '\u023E'), ('\u0241', '\u024E'), ('\u0370', '\u0372'), ('\u0376', '\u0376'), ('\u037F', '\u037F'), ('\u0386', '\u03AB'),
        ('\u03CF', '\u03CF'), ('\u03D8', '\u03EE'), ('\u03F7', '\u03FA'), ('\u03FD', '\u042F'), ('\u0460', '\u0480'), ('\u048A', '\u04CD'),
        ('\u04D0', '\u052E'), ('\u0531', '\u0556'), ('\u10A0', '\u10C7'), ('\u10CD', '\u10CD'), ('\u13A0', '\u13F5'), ('\u1E00', '\u1E94'),
        ('\u1EA0', '\u1EFE'), ('\u1F08', '\u1F0F'), ('\u1F18', '\u1F1D'), ('\u1F28', '\u1F2F'), ('\u1F38', '\u1F3F'), ('\u1F48', '\u1F4D'),
        ('\u1F59', '\u1F5F'), ('\u1F68', '\u1F6F'), ('\u1F88', '\u1F8F'), ('\u1F98', '\u1F9F'), ('\u1FA8', '\u1FAF'), ('\u1FB8', '\u1FBC'),
        ('\u1FC8', '\u1FCC'), ('\u1FD8', '\u1FDB'), ('\u1FE8', '\u1FEC'), ('\u1FF8', '\u1FFC'), ('\u2132', '\u2132'), ('\u2183', '\u2183'),
        ('\u2C00', '\u2C2E'), ('\u2C60', '\u2C64'), ('\u2C67', '\u2C72'), ('\u2C75', '\u2C75'), ('\u2C7E', '\u2CE2'), ('\u2CEB', '\u2CED'),
        ('\u2CF2', '\u2CF2'), ('\uA640', '\uA66C'), ('\uA680', '\uA69A'), ('\uA722', '\uA72E'), ('\uA732', '\uA76E'), ('\uA779', '\uA786'),
        ('\uA78B', '\uA78D'), ('\uA790', '\uA792'), ('\uA796', '\uA7AD'), ('\uA7B0', '\uA7B6'), ('\uFF21', '\uFF3A'),
    ];

    /// <summary>The internal names are the ones SharePoint gave these display names on the tenant.</summary>
    [Theory]
    [InlineData("Due_x0020_Date", "Due Date", "DueDate")]
    [InlineData("Kundenavn", "Kundenavn", "Kundenavn")]
    [InlineData("P_x00e5_mindelse", "Påmindelse", "Påmindelse")]
    [InlineData("E_x002d_mail", "E-mail", "EMail")]
    [InlineData("a_x002d_b_c", "a-b_c", "ABC")]
    [InlineData("class", "class", "Class")]
    [InlineData("_x0031_st_x0020_Quarter", "1st Quarter", "_1stQuarter")]
    [InlineData("_x0032_024", "2024", "_2024")]
    [InlineData("Q1_x0020_2024", "Q1 2024", "Q1_2024")]
    [InlineData("_x65e5__x672c__x8a9e_", "日本語", "日本語")]
    [InlineData("_x0001f600__x0020_Mood", "😀 Mood", "Mood")]
    [InlineData("_x10d5__x10d0__x10d3__x10d0_", "ვადა", "ვადა")] // Georgian, whose capitals the compiler on .NET Framework does not know.
    public async Task A_property_is_named_after_the_decoded_internal_name_and_mapped_to_it(string internalName, string displayName, string property)
    {
        var orders = Orders(new ColumnSchema(internalName, displayName, "Text"));

        Assert.Equal([property], await MappedPropertiesAsync(orders));
    }

    [Theory]
    [InlineData("Id", "Id2")]
    [InlineData("Order", "Order2")]
    [InlineData("ToString", "ToString2")]
    public async Task A_name_the_Entity_has_already_gets_a_number(string internalName, string property) =>
        Assert.Equal([property], await MappedPropertiesAsync(Orders(new ColumnSchema(internalName, internalName, "Text"))));

    /// <summary>
    /// Every letter that .NET knows, against the capitals that .NET Framework 4.8 does: those of Unicode 8, as its own <c>CharUnicodeInfo</c> has them. The C# compiler of Visual Studio
    /// runs on it, and refuses a name with any other. What .NET takes for a capital grows with Unicode, so a later .NET may bring one that is to be left alone too.
    /// </summary>
    [Fact]
    public void A_property_starts_with_a_capital_if_the_compiler_on_NET_Framework_knows_it_and_with_the_letter_itself_if_not()
    {
        var letters = Enumerable.Range(0, char.MaxValue + 1).Select(code => (char)code).Where(char.IsLetter).ToList();
        var columns = letters.Select(letter => new ColumnSchema($"_x{(int)letter:X4}_{(int)letter:X4}", "Letter", "Text")).ToArray();

        var entity = CodeGenerator.Generate([Orders(columns)], Options).Files[0].Content;

        var names = Regex.Matches(entity, @"public string\? (\w+) ").Select(match => match.Groups[1].Value).ToList();
        Assert.Equal(letters.Select(letter => $"{InName(letter)}{(int)letter:X4}"), names);
        Assert.Contains("ʂ0282", names); // Its capital, U+A7C5, came with Unicode 12.
        Assert.Contains("Ø00F8", names);

        static string InName(char letter)
        {
            // Some are another way to write a letter, which C# has instead, or one with an accent, which is left out. A few are for a letter that no name can have.
            var written = string.Concat(letter.ToString().Normalize().Where(char.IsLetter));
            var capital = written.Length == 0 ? '\0' : char.ToUpperInvariant(written[0]);
            return CapitalsOfUnicode8.Any(range => capital >= range.First && capital <= range.Last) ? capital + written[1..] : written;
        }
    }

    /// <summary>
    /// The property was called without a number until the other column came, and code using it would go on compiling, now with
    /// the other column's values.
    /// </summary>
    [Fact]
    public void A_property_that_gets_a_number_is_reported_with_the_column_that_has_the_name_without_it()
    {
        var customers = Selected.List("CustomerSite", "Lists/Customers", [], Guid.NewGuid());
        ColumnSchema[] columns =
        [
            new("Due_x0020_Date", "Due Date", "DateTime"),
            new("ID0", "Our id", "Text"),
            new("Customer_x0020_", "Customer", "Lookup") { LookupList = customers.Schema.Id },
        ];
        Assert.Empty(CodeGenerator.Generate([Orders(columns), customers], Options).Warnings);

        var code = CodeGenerator.Generate(
            [
                Orders([.. columns, new("DueDate", "Due", "Text"), new("Order", "Order", "Text"), new("ToString", "Text", "Text"), new("_x0049_d", "id", "Text"), new("CUSTOMERID", "Id of customer", "Text")]),
                customers,
            ],
            Options);

        const string list = "of List Lists/Orders in Site Role CustomerSite";
        Assert.Equal(
            [
                $"Order.DueDate2 is column 'Due_x0020_Date' ('Due Date') {list}. It is not called DueDate, since DueDate is column 'DueDate' ('Due').",
                $"Order.CustomerId2 is the id of lookup column 'Customer_x0020_' ('Customer') {list}. It is not called CustomerId, since CUSTOMERID is column 'CUSTOMERID' ('Id of customer').",
                $"Order.Order2 is column 'Order' ('Order') {list}. It is not called Order, since Order is the Entity itself.",
                $"Order.ToString2 is column 'ToString' ('Text') {list}. It is not called ToString, since ToString is a member every class has.",
                $"Order.Id2 is column '_x0049_d' ('id') {list}. It is not called Id, since Id is the item's id.",
            ],
            code.Warnings);
    }

    [Fact]
    public void An_Entity_and_a_ListSet_that_get_a_number_are_reported_with_what_has_the_name_without_it()
    {
        var code = CodeGenerator.Generate(
            [
                Selected.List("CustomerSite", "Lists/Orders", []), Selected.List("Hub", "Lists/Orders", []), Selected.List("Hub", "Lists/Sale", []) with { EntityName = "Client" }, Selected.List("Hub", "Lists/Client", []),
                Selected.List("Hub", "Lists/Id", []), Selected.List("Hub", "Lists/Set", []), Selected.List("Hub", "Lists/con", []), Selected.List("Hub", "Lists/DateTime", []), Selected.List("Hub", "Lists/PortalContext", []),
            ],
            Options);

        Assert.Equal(
            [
                "Orders2 is the Entity of List Lists/Orders in Site Role Hub. It is not called Orders, since Orders is the Entity of List Lists/Orders in Site Role CustomerSite.",
                "Client2 is the Entity of List Lists/Client in Site Role Hub. It is not called Client, since Client is the Entity of List Lists/Sale in Site Role Hub.",
                "Id2 is the Entity of List Lists/Id in Site Role Hub. It is not called Id, since Id is a property every Entity has.",
                "Con2 is the Entity of List Lists/con in Site Role Hub. It is not called Con, since CON is a name no file can have on Windows.",
                "DateTime2 is the Entity of List Lists/DateTime in Site Role Hub. It is not called DateTime, since DateTime is a type the generated code uses.",
                "PortalContext2 is the Entity of List Lists/PortalContext in Site Role Hub. It is not called PortalContext, since PortalContext is the List Context.",
                "PortalContext.Orders2 is the ListSet of List Lists/Orders in Site Role Hub. It is not called Orders, since Orders is the ListSet of List Lists/Orders in Site Role CustomerSite.",
                "PortalContext.Set2 is the ListSet of List Lists/Set in Site Role Hub. It is not called Set, since Set is a member every List Context has.",
                "PortalContext.PortalContext2 is the ListSet of List Lists/PortalContext in Site Role Hub. It is not called PortalContext, since PortalContext is the List Context.",
            ],
            code.Warnings);
    }

    [Fact]
    public async Task Columns_whose_names_collide_get_the_same_distinct_names_whatever_order_SharePoint_returns_them_in()
    {
        var expected = new Dictionary<string, string>
        {
            // Named like its property already, so it is the one that keeps the name.
            ["DueDate"] = "DueDate",
            ["Due_x0020_Date"] = "DueDate3",
            ["Due_x002d_Date"] = "DueDate4",
            // Nor does a number take a name another column would have had.
            ["Due_x0020_Date2"] = "DueDate2",
            ["Phase1"] = "Phase1",
            ["Phase_x0020_1"] = "Phase1_2",
        };
        var columns = expected.Keys.Select(name => new ColumnSchema(name, name, "Text")).ToArray();

        for (var i = 0; i < columns.Length; i++)
        {
            ColumnSchema[] rotated = [.. columns[i..], .. columns[..i]];
            foreach (var order in new[] { rotated, [.. Enumerable.Reverse(rotated)] })
            {
                Assert.Equal(order.Select(c => expected[c.InternalName]), await MappedPropertiesAsync(Orders(order)));
            }
        }
    }

    [Theory]
    [InlineData("field_7", "Order no.", "OrderNo")]
    [InlineData("_x0001f600_", "Mood", "Mood")]
    [InlineData("field_7", "???", "Field7")]
    [InlineData("_x0001f600_", "😀", "UnnamedColumn")]
    public async Task A_column_whose_internal_name_says_nothing_is_named_after_its_display_name(string internalName, string displayName, string property) =>
        Assert.Equal([property], await MappedPropertiesAsync(Orders(new ColumnSchema(internalName, displayName, "Text"))));

    /// <summary>SharePoint cuts an internal name at 32 characters, and puts the number of a second one like it after the cut.</summary>
    [Theory]
    [InlineData("Ansvarlig_x0020_medarbejder_x002", "AnsvarligMedarbejder")]
    [InlineData("_x00c6_rlig_x0020__x00f8_l_x0020", "ÆrligØl")]
    [InlineData("_x00c6_rlig_x0020__x00f8_l_x00200", "ÆrligØl")]
    [InlineData("A_x0020_very_x0020_long_x0020_co0", "AVeryLongCo0")]
    [InlineData("pos_x", "PosX")]
    public async Task Half_an_escape_at_the_end_of_an_internal_name_is_no_part_of_the_property_s_name(string internalName, string property) =>
        Assert.Equal([property], await MappedPropertiesAsync(Orders(new ColumnSchema(internalName, "Shown", "Text"))));

    [Theory]
    [InlineData("Lists/It orders", "ItOrders")]
    [InlineData("Lists/Påmindelser 2024", "Påmindelser2024")]
    [InlineData("Lists/class", "Class")]
    [InlineData("Lists/😀", "UnnamedList")]
    [InlineData("Lists/ახალი შეკვეთები", "ახალიშეკვეთები")]
    [InlineData("SharedStuff", "SharedStuff")]
    public void An_Entity_and_its_ListSet_are_named_after_the_last_part_of_the_Lists_URL(string url, string name) =>
        Assert.Equal([(name, name)], EntitiesOf(Selected.List("CustomerSite", url, [])));

    [Fact]
    public void A_ListSet_is_named_after_the_Lists_URL_also_when_its_Entity_was_given_a_name() =>
        Assert.Equal([("Order", "ItOrders")], EntitiesOf(Selected.List("CustomerSite", "Lists/It orders", []) with { EntityName = "Order" }));

    [Theory]
    [InlineData("PortalContext", "PortalContext2", "PortalContext2")]
    [InlineData("ListSet", "ListSet2", "ListSet")]
    [InlineData("DateTime", "DateTime2", "DateTime")]
    [InlineData("DateOnly", "DateOnly2", "DateOnly")]
    [InlineData("HyperlinkValue", "HyperlinkValue2", "HyperlinkValue")]
    [InlineData("TermValue", "TermValue2", "TermValue")]
    [InlineData("LookupItemValue", "LookupItemValue2", "LookupItemValue")]
    [InlineData("Uri", "Uri2", "Uri")]
    [InlineData("Set", "Set", "Set2")]
    [InlineData("OnConfiguring", "OnConfiguring", "OnConfiguring2")]
    [InlineData("OnModelCreatingPartial", "OnModelCreatingPartial", "OnModelCreatingPartial2")]
    [InlineData("con", "Con2", "Con")] // Con.cs cannot be a file on Windows.
    [InlineData("System", "System", "System")]
    [InlineData("Id", "Id2", "Id")] // Its class would have a property called like itself.
    [InlineData("ID", "ID", "ID")]
    public void A_List_whose_name_is_taken_gets_a_number(string list, string entity, string set) =>
        Assert.Equal([(entity, set)], EntitiesOf(Selected.List("CustomerSite", $"Lists/{list}", [new ColumnSchema("Title", "Title", "Text")])));

    /// <summary>A set of the same name would hide the member, without an error.</summary>
    [Fact]
    public void No_ListSet_is_called_as_a_member_of_the_List_Context()
    {
        var members = typeof(ListContext)
            .GetMethods(BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(method => method is { IsSpecialName: false } and ({ IsPublic: true } or { IsFamily: true }))
            .Select(method => method.Name).Distinct().ToList();
        Assert.Contains(nameof(ListContext.GetModelDeviationsAsync), members);

        var sets = EntitiesOf([.. members.Select(name => Selected.List("CustomerSite", $"Lists/{name}", []))]);

        Assert.Equal(members.Select(name => $"{name}2"), sets.Select(entity => entity.Set));
    }

    [Fact]
    public void Lists_whose_names_collide_get_the_same_distinct_names_whatever_order_they_come_in()
    {
        var expected = new Dictionary<SelectedList, (string Entity, string Set)>
        {
            [Selected.List("CustomerSite", "Lists/Orders", [])] = ("Orders", "Orders"),
            // By case only: their files would be the same one on Windows, and so would their names to a reader.
            [Selected.List("Hub", "Lists/ORDERS", [])] = ("ORDERS2", "ORDERS2"),
            // A name asked for is always given.
            [Selected.List("Hub", "Lists/Archive", []) with { EntityName = "Customers" }] = ("Customers", "Archive"),
            [Selected.List("CustomerSite", "Lists/Customers", [])] = ("Customers2", "Customers"),
        };
        SelectedList[] lists = [.. expected.Keys];

        foreach (var order in new[] { lists, [.. Enumerable.Reverse(lists)], [.. lists[2..], .. lists[..2]] })
        {
            Assert.Equal(order.Select(l => expected[l]), EntitiesOf(order));
        }
    }

    [Fact]
    public void The_same_name_asked_for_twice_is_refused()
    {
        SelectedList[] lists =
        [
            Selected.List("Hub", "Lists/Orders", []) with { EntityName = "Order" },
            Selected.List("CustomerSite", "Lists/Old orders", []) with { EntityName = "ORDER" },
        ];

        var error = Assert.Throws<ScaffoldingException>(() => CodeGenerator.Generate(lists, Options));

        Assert.Contains("'Order'", error.Message);
        Assert.Contains("Lists/Old orders", error.Message);
    }

    [Fact]
    public async Task Names_that_differ_by_case_only_are_the_same_name() =>
        Assert.Equal(["EMail2", "Email"], await MappedPropertiesAsync(Orders(
            new ColumnSchema("E_x002d_mail", "E-mail", "Text"), new ColumnSchema("Email", "Email", "Text"))));

    [Theory]
    [InlineData("\"); } } /* {x} {{y}} \\ */ </summary>\r\n\u2028public class Injected { } // \u202E&<c>")]
    [InlineData("_x0022__x0029__x003b__x007d__x000a_class_x0020_Injected_x007b__x007d_")]
    [InlineData("_xD83D__xFFFFFFFF__x00110000__x0000__xFFFF_")]
    [InlineData("\"\"\"$$\"\"\"{{code}}\\u0022\\")]
    [InlineData("a\u0301\u202Eb\u200Bc\u0085d")]
    public async Task A_hostile_name_is_only_ever_the_name_of_what_it_belongs_to(string hostile)
    {
        var column = new ColumnSchema(hostile, hostile, "Choice") { Choices = [hostile, "Planned"] };
        await MappedPropertiesAsync(Orders(column, column with { InternalName = "field_1" }) with { SiteRole = hostile });

        var id = Guid.NewGuid();
        var toItself = new ColumnSchema($"{hostile}2", hostile, "Lookup") { LookupList = id };
        var assembly = GeneratedAssembly.Compile(CodeGenerator.Generate([Selected.List(hostile, $"Lists/{hostile}", [column, toItself], id)], Options).Files);

        Assert.Equal(2, assembly.PublicTypes.Count());
        Assert.All(assembly.PublicTypes, type => Assert.Matches(@"^Contoso\.Portal\.[\p{L}\p{Nd}_]+\z", type));
    }

    [Fact]
    public async Task Every_character_is_part_of_a_name_or_left_out_of_it()
    {
        // Not with fewer in each: a call to HasColumnName for each of 656 columns is more than the compiler's stack holds on macOS.
        var columns = Enumerable.Range(0, char.MaxValue + 1).Select(c => (char)c).Chunk(256)
            .Select((some, i) => new ColumnSchema($"field_{i}", new string(some), "Text"));

        Assert.Equal(256, (await MappedPropertiesAsync(Orders([.. columns]))).Count);
    }

    [Fact]
    public void HasColumnName_is_written_where_the_property_is_not_named_like_the_column()
    {
        var code = CodeGenerator.Generate(
            [Orders(new ColumnSchema("Title", "Title", "Text"), new ColumnSchema("Due_x0020_Date", "Due Date", "Text"), new ColumnSchema("field_7", "Order no.", "Text"))],
            Options);

        Assert.Contains(
            """
                    model.Entity<Order>()
                        .ToList("Lists/Orders")
                        .InSiteRole("CustomerSite")
                        .HasColumnName(e => e.DueDate, "Due_x0020_Date")
                        .HasColumnName(e => e.OrderNo, "field_7");

            """.ReplaceLineEndings("\n"),
            code.Files[1].Content);
    }

    [Theory]
    [InlineData("da-DK")]
    [InlineData("tr-TR")]
    [InlineData("ar-SA")]
    public void The_same_schemas_give_byte_identical_files_whatever_the_machine_s_culture(string culture)
    {
        SelectedList[] lists =
        [
            Orders(new ColumnSchema("id_x0020_info", "id info", "Text"), new ColumnSchema("Id_x0020_Info", "Id Info", "Text"), new ColumnSchema("\u00f8_x0020_i", "ø i", "Text")),
            Selected.List("Hub", "Lists/Orders", []),
            Selected.List("CustomerSite", "Lists/Orders2", []),
        ];
        var expected = CodeGenerator.Generate(lists, Options).Files;
        var before = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = new CultureInfo(culture);

            Assert.Equal(expected, CodeGenerator.Generate(lists, Options).Files);
        }
        finally
        {
            CultureInfo.CurrentCulture = before;
        }
    }

    private static SelectedList Orders(params ColumnSchema[] columns) =>
        Selected.List("CustomerSite", "Lists/Orders", columns) with { EntityName = "Order" };

    /// <summary>Each List's Entity and ListSet, in the order of the Lists, read from the generated code after compiling it.</summary>
    private static IEnumerable<(string Entity, string Set)> EntitiesOf(params SelectedList[] lists)
    {
        var code = CodeGenerator.Generate(lists, Options);
        Assert.Equal(code.Files.Count, code.Files.Select(f => f.Name).Distinct(StringComparer.OrdinalIgnoreCase).Count());
        var assembly = GeneratedAssembly.Compile(code.Files);
        var options = lists.Select(l => l.SiteRole).Distinct().Aggregate(new ListContextOptions(), (o, role) => o.BindSiteRole(role, new Uri(Site)));
        using var context = assembly.CreateContext("Contoso.Portal.PortalContext", options.UseGateway(new FakeSharePointGateway()));
        var sets = context.GetType().GetProperties().ToDictionary(p => p.PropertyType.GetGenericArguments()[0], p => p.Name);
        return lists
            .Select(l => context.Model.Entities.Single(e => e.SiteRole == l.SiteRole && e.List == ListIdentity.Url(l.Schema.Url)).ClrType)
            .Select(e => (e.Name, sets[e]))
            .ToList();
    }

    /// <summary>
    /// The names of the Entity's properties besides <c>Id</c>, in the order of the List's columns. Each is checked to read
    /// the column it was generated for, through a real List Context.
    /// </summary>
    private static async Task<IReadOnlyList<string>> MappedPropertiesAsync(SelectedList list)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Site, list.Schema).Rows.Add(
            new SharePointRow(7, list.Schema.Columns.ToDictionary(c => c.InternalName, object? (c) => $"value of {c.InternalName}")));
        var code = CodeGenerator.Generate([list], Options);
        var assembly = GeneratedAssembly.Compile(code.Files, """
            using System.Linq;
            using System.Threading.Tasks;
            using Contoso.Portal;
            using SharePoint.Lists;

            internal static class Program
            {
                public static async Task<object> RunAsync(PortalContext context) => (await context.Set<Order>().ToListAsync()).Single();
            }
            """);
        await using var context = assembly.CreateContext(
            "Contoso.Portal.PortalContext",
            new ListContextOptions().BindSiteRole(list.SiteRole, new Uri(Site)).UseGateway(gateway));

        await context.ValidateModelAsync();
        var order = await assembly.RunAsync(context);
        var properties = order.GetType().GetProperties().Where(p => p.Name != "Id").ToList();

        Assert.All(code.Warnings, warning => Assert.Contains(" It is not called ", warning));
        Assert.Equal(list.Schema.Columns.Select(c => $"value of {c.InternalName}"), properties.Select(p => p.GetValue(order)));
        return properties.Select(p => p.Name).ToList();
    }
}
