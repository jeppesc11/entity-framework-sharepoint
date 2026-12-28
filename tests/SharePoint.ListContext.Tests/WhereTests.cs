using System.Collections;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Globalization;
using System.Linq.Expressions;
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class WhereTests
{
    private const string ViewFields =
        """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Budget" /><FieldRef Name="Cost" /><FieldRef Name="Deadline" /><FieldRef Name="Approved" /></ViewFields>""";

    /// <summary>The full CAML view for a query on ProjectRequests filtered by <paramref name="where"/>.</summary>
    private static string View(string where) => $"<View Scope=\"Recursive\"><Query><Where>{where}</Where></Query>{ViewFields}<RowLimit Paged=\"TRUE\">5000</RowLimit></View>";

    /// <summary>
    /// The CAML a query filtered by <paramref name="predicate"/> would send, without running it. Planning a filter on an
    /// enum or <c>int</c> property may load the List's schema, to type its values; it never fetches items.
    /// </summary>
    private static async Task<string> CamlOf(Expression<Func<ProjectRequest, bool>> predicate)
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);
        var caml = Assert.Single((await context.ProjectRequests.Where(predicate).ToQueryPlanAsync()).Steps).Caml;
        Assert.Empty(gateway.CamlRequests);
        return caml;
    }

    [Fact]
    public async Task Equality_on_a_text_column_becomes_a_CAML_Eq_that_is_sent_to_SharePoint()
    {
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", "New intranet"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        await using var context = Projects.Context(gateway);
        var query = context.ProjectRequests.Where(r => r.Title == "New intranet");

        var plan = await query.ToQueryPlanAsync();
        var results = await query.ToListAsync();

        var expected = View("""<Eq><FieldRef Name="Title" /><Value Type="Text">New intranet</Value></Eq>""");
        Assert.Equal(expected, Assert.Single(plan.Steps).Caml);
        Assert.Equal(expected, Assert.Single(gateway.CamlRequests).ViewXml);
        Assert.Equal("New intranet", Assert.Single(results).Title);
    }

    /// <summary>As ids come out of a database, of JSON or of a spreadsheet. What SharePoint does with an id written as 1.0 or 5.5, nobody has tried.</summary>
    [Fact]
    public async Task An_id_that_is_compared_with_another_kind_of_number_is_asked_for_as_an_id()
    {
        var decimals = new List<decimal> { 1.0m, 5.5m, 5_000_000_000m };
        var doubles = new List<double> { 5.5, 1e300 };
        var tooLarge = 5_000_000_000;

        Assert.Equal(View(Id("Eq", 1)), await CamlOf(r => r.Id == 1.0m));
        Assert.Equal(View(Id("Neq", 1)), await CamlOf(r => r.Id != 1.0));
        Assert.Equal(View(Id("Leq", 5)), await CamlOf(r => r.Id < 5.5));
        Assert.Equal(View(Id("Leq", 5)), await CamlOf(r => r.Id <= 5.5m));
        Assert.Equal(View(Id("Gt", 5)), await CamlOf(r => r.Id > 5.5f));
        Assert.Equal(View(Id("Gt", -6)), await CamlOf(r => r.Id >= -5.5));
        Assert.Equal(View(Id("Leq", int.MaxValue)), await CamlOf(r => r.Id < tooLarge));
        Assert.Equal(View(Id("Geq", int.MinValue)), await CamlOf(r => r.Id > -1e300));
        Assert.Equal(View("""<In><FieldRef Name="ID" /><Values><Value Type="Counter">1</Value></Values></In>"""), await CamlOf(r => decimals.Contains(r.Id)));

        const string nothing = """<IsNull><FieldRef Name="ID" /></IsNull>""";
        Assert.Equal(View(nothing), await CamlOf(r => r.Id == 5.5));
        Assert.Equal(View(nothing), await CamlOf(r => r.Id == tooLarge));
        Assert.Equal(View(nothing), await CamlOf(r => doubles.Contains(r.Id)));
        Assert.DoesNotContain("Where", await CamlOf(r => r.Id != 5.5));
        Assert.DoesNotContain("Where", await CamlOf(r => !doubles.Contains(r.Id)));

        static string Id(string comparison, int id) => FormattableString.Invariant($"""<{comparison}><FieldRef Name="ID" /><Value Type="Counter">{id}</Value></{comparison}>""");
    }

    [Fact]
    public async Task Comparisons_on_a_Number_column_become_CAML_comparisons()
    {
        Assert.Equal(View("""<Gt><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Gt>"""), await CamlOf(r => r.Budget > 1000));
        Assert.Equal(View("""<Geq><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Geq>"""), await CamlOf(r => r.Budget >= 1000));
        Assert.Equal(View("""<Lt><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Lt>"""), await CamlOf(r => r.Budget < 1000));
        Assert.Equal(View("""<Leq><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Leq>"""), await CamlOf(r => r.Budget <= 1000));
        Assert.Equal(
            View("""<Or><Neq><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Neq><IsNull><FieldRef Name="Budget" /></IsNull></Or>"""),
            await CamlOf(r => r.Budget != 1000));
    }

    [Fact]
    public async Task A_column_widened_to_compare_with_a_wider_value_is_compared_as_is()
    {
        Assert.Equal(View("""<Gt><FieldRef Name="Budget" /><Value Type="Number">1000.5</Value></Gt>"""), await CamlOf(r => r.Budget > 1000.5m));
        Assert.Equal(await CamlOf(r => r.Id == 5), await CamlOf(r => (long)r.Id == 5));
    }

    [Fact]
    public async Task A_value_on_the_left_flips_the_comparison()
    {
        Assert.Equal(View("""<Gt><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Gt>"""), await CamlOf(r => 1000 < r.Budget));
        Assert.Equal(View("""<Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq>"""), await CamlOf(r => "A" == r.Title));
    }

    /// <summary>An item that holds the very value it is compared with tells <c>&lt;</c> from <c>&lt;=</c>, and any other tells which way the comparison goes.</summary>
    public static TheoryData<Expression<Func<ProjectRequest, bool>>, string> TurnedRoundAndNegated => new()
    {
        { r => 1000 < r.Budget, "Gt" },
        { r => 1000 <= r.Budget, "Geq" },
        { r => 1000 > r.Budget, "Lt" },
        { r => 1000 >= r.Budget, "Leq" },
        { r => !(r.Budget < 1000), "Geq or empty" },
        { r => !(r.Budget <= 1000), "Gt or empty" },
        { r => !(r.Budget > 1000), "Leq or empty" },
        { r => !(r.Budget >= 1000), "Lt or empty" },
        { r => !(1000 < r.Budget), "Leq or empty" },
        { r => !(1000 <= r.Budget), "Lt or empty" },
        { r => !(1000 > r.Budget), "Geq or empty" },
        { r => !(1000 >= r.Budget), "Gt or empty" },
    };

    [Theory]
    [MemberData(nameof(TurnedRoundAndNegated))]
    public async Task A_comparison_turned_round_or_negated_finds_what_it_does_in_CSharp_also_at_the_value_itself(
        Expression<Func<ProjectRequest, bool>> predicate, string finds)
    {
        var sign = finds.Split(' ')[0];
        var comparison = $"""<{sign}><FieldRef Name="Budget" /><Value Type="Number">1000</Value></{sign}>""";

        Assert.Equal(
            View(finds.EndsWith("or empty", StringComparison.Ordinal) ? $"""<Or>{comparison}<IsNull><FieldRef Name="Budget" /></IsNull></Or>""" : comparison),
            await CamlOf(predicate));
    }

    [Fact]
    public async Task Captured_variables_are_sent_as_their_values()
    {
        var minimum = 2500;
        var title = "New intranet";

        Assert.Equal(View("""<Geq><FieldRef Name="Budget" /><Value Type="Number">2500</Value></Geq>"""), await CamlOf(r => r.Budget >= minimum));
        Assert.Equal(View("""<Eq><FieldRef Name="Title" /><Value Type="Text">New intranet</Value></Eq>"""), await CamlOf(r => r.Title == title));
    }

    [Fact]
    public async Task Fractional_values_on_a_nullable_Currency_column_are_written_in_the_invariant_culture()
    {
        var previous = CultureInfo.CurrentCulture;
        CultureInfo.CurrentCulture = new CultureInfo("da-DK");
        try
        {
            Assert.Equal(View("""<Lt><FieldRef Name="Cost" /><Value Type="Number">1234.5</Value></Lt>"""), await CamlOf(r => r.Cost < 1234.5m));
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    [Fact]
    public async Task A_DateTime_comparison_is_sent_as_UTC_including_the_time()
    {
        var deadline = new DateTime(2027, 3, 1, 12, 30, 0, DateTimeKind.Utc);

        Assert.Equal(
            View("""<Lt><FieldRef Name="Deadline" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2027-03-01T12:30:00Z</Value></Lt>"""),
            await CamlOf(r => r.Deadline < deadline));
    }

    [Theory]
    [InlineData(ExpressionType.LessThan, "Leq")]
    [InlineData(ExpressionType.LessThanOrEqual, "Leq")]
    [InlineData(ExpressionType.GreaterThan, "Gt")]
    [InlineData(ExpressionType.GreaterThanOrEqual, "Gt")]
    public async Task A_DateTime_between_two_seconds_finds_the_same_whole_seconds_SharePoint_keeps_as_CSharp_does(ExpressionType comparison, string caml)
    {
        var between = new DateTime(2027, 3, 1, 12, 30, 0, 500, DateTimeKind.Utc);
        var request = Expression.Parameter(typeof(ProjectRequest));
        var predicate = Expression.Lambda<Func<ProjectRequest, bool>>(
            Expression.MakeBinary(comparison, Expression.Property(request, nameof(ProjectRequest.Deadline)), Expression.Constant(between)), request);

        Assert.Equal(
            View($"""<{caml}><FieldRef Name="Deadline" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2027-03-01T12:30:00Z</Value></{caml}>"""),
            await CamlOf(predicate));
    }

    [Fact]
    public async Task A_DateTime_a_save_would_drop_the_fraction_of_equals_what_it_was_saved_as()
    {
        var saved = new DateTime(2027, 3, 1, 12, 30, 0, 500, DateTimeKind.Utc);

        Assert.Equal(
            View("""<Eq><FieldRef Name="Deadline" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2027-03-01T12:30:00Z</Value></Eq>"""),
            await CamlOf(r => r.Deadline == saved));
    }

    /// <summary>Every item has one, so <c>!=</c> does not ask for those without, as it does of any other column.</summary>
    [Fact]
    public async Task The_Entity_key_filters_on_the_item_id()
    {
        Assert.Equal(View("""<Eq><FieldRef Name="ID" /><Value Type="Counter">7</Value></Eq>"""), await CamlOf(r => r.Id == 7));
        Assert.Equal(View("""<Neq><FieldRef Name="ID" /><Value Type="Counter">7</Value></Neq>"""), await CamlOf(r => r.Id != 7));
        Assert.Equal(View("""<Leq><FieldRef Name="ID" /><Value Type="Counter">7</Value></Leq>"""), await CamlOf(r => !(r.Id > 7)));
    }

    [Fact]
    public async Task Text_values_are_escaped()
    {
        Assert.Equal(
            View("""<Eq><FieldRef Name="Title" /><Value Type="Text">R&amp;D &lt;2027&gt;</Value></Eq>"""),
            await CamlOf(r => r.Title == "R&D <2027>"));
    }

    [Fact]
    public async Task And_and_Or_nest_as_binary_CAML_And_and_Or()
    {
        Assert.Equal(
            View("""<Or><And><Gt><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Gt><Eq><FieldRef Name="Approved" /><Value Type="Boolean">1</Value></Eq></And><Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq></Or>"""),
            await CamlOf(r => r.Budget > 1000 && r.Approved == true || r.Title == "A"));
    }

    [Fact]
    public async Task Chained_Where_calls_are_combined_with_And()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        var plan = await context.ProjectRequests.Where(r => r.Budget > 1000).Where(r => r.Title == "A").ToQueryPlanAsync();

        Assert.Equal(
            View("""<And><Gt><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Gt><Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq></And>"""),
            Assert.Single(plan.Steps).Caml);
    }

    [Fact]
    public async Task A_Boolean_column_is_a_predicate_on_its_own_and_negated()
    {
        Assert.Equal(View("""<Eq><FieldRef Name="Approved" /><Value Type="Boolean">1</Value></Eq>"""), await CamlOf(r => r.Approved));
        Assert.Equal(
            View("""<Or><Eq><FieldRef Name="Approved" /><Value Type="Boolean">0</Value></Eq><IsNull><FieldRef Name="Approved" /></IsNull></Or>"""),
            await CamlOf(r => !r.Approved));
    }

    [Fact]
    public async Task Null_checks_become_IsNull_and_IsNotNull()
    {
        string? missing = null;

        Assert.Equal(View("""<IsNull><FieldRef Name="Title" /></IsNull>"""), await CamlOf(r => r.Title == null));
        Assert.Equal(View("""<IsNotNull><FieldRef Name="Title" /></IsNotNull>"""), await CamlOf(r => r.Title != null));
        Assert.Equal(View("""<IsNull><FieldRef Name="Cost" /></IsNull>"""), await CamlOf(r => r.Cost == null));
        Assert.Equal(View("""<IsNull><FieldRef Name="Cost" /></IsNull>"""), await CamlOf(r => !r.Cost.HasValue));
        Assert.Equal(View("""<IsNotNull><FieldRef Name="Cost" /></IsNotNull>"""), await CamlOf(r => r.Cost.HasValue));
        Assert.Equal(View("""<IsNull><FieldRef Name="Title" /></IsNull>"""), await CamlOf(r => r.Title == missing));
    }

    [Fact]
    public async Task Not_is_pushed_down_with_De_Morgan_and_inverted_comparisons()
    {
        Assert.Equal(
            View(
                """<Or><Or><Leq><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Leq><IsNull><FieldRef Name="Budget" /></IsNull></Or>""" +
                """<Or><Eq><FieldRef Name="Approved" /><Value Type="Boolean">0</Value></Eq><IsNull><FieldRef Name="Approved" /></IsNull></Or></Or>"""),
            await CamlOf(r => !(r.Budget > 1000 && r.Approved)));
        Assert.Equal(
            View(
                """<And><Or><Neq><FieldRef Name="Budget" /><Value Type="Number">1</Value></Neq><IsNull><FieldRef Name="Budget" /></IsNull></Or>""" +
                """<IsNotNull><FieldRef Name="Title" /></IsNotNull></And>"""),
            await CamlOf(r => !(r.Budget == 1 || r.Title == null)));
    }

    [Fact]
    public async Task Inequality_and_negated_comparisons_on_a_nullable_column_keep_empty_items_like_CSharp_does()
    {
        Assert.Equal(
            View("""<Or><Neq><FieldRef Name="Title" /><Value Type="Text">A</Value></Neq><IsNull><FieldRef Name="Title" /></IsNull></Or>"""),
            await CamlOf(r => r.Title != "A"));
        Assert.Equal(
            View("""<Or><Leq><FieldRef Name="Cost" /><Value Type="Number">5</Value></Leq><IsNull><FieldRef Name="Cost" /></IsNull></Or>"""),
            await CamlOf(r => !(r.Cost > 5)));
        Assert.Equal(View("""<Gt><FieldRef Name="Cost" /><Value Type="Number">5</Value></Gt>"""), await CamlOf(r => r.Cost!.Value > 5));
    }

    [Fact]
    public async Task String_Contains_and_StartsWith_become_CAML_Contains_and_BeginsWith()
    {
        var prefix = "New";

        Assert.Equal(View("""<Contains><FieldRef Name="Title" /><Value Type="Text">intra</Value></Contains>"""), await CamlOf(r => r.Title!.Contains("intra")));
        Assert.Equal(View("""<BeginsWith><FieldRef Name="Title" /><Value Type="Text">New</Value></BeginsWith>"""), await CamlOf(r => r.Title!.StartsWith(prefix)));
    }

    [Fact]
    public async Task Contains_on_a_local_collection_becomes_CAML_In()
    {
        var budgets = new List<int> { 100, 200 };
        int[] ids = [1, 2, 3];
        var titles = new HashSet<string> { "A", "B" };
        IEnumerable<int> sequence = budgets;

        Assert.Equal(
            View("""<In><FieldRef Name="Budget" /><Values><Value Type="Number">100</Value><Value Type="Number">200</Value></Values></In>"""),
            await CamlOf(r => budgets.Contains(r.Budget)));
        Assert.Equal(
            View("""<In><FieldRef Name="ID" /><Values><Value Type="Counter">1</Value><Value Type="Counter">2</Value><Value Type="Counter">3</Value></Values></In>"""),
            await CamlOf(r => ids.Contains(r.Id)));
        Assert.Equal(
            View("""<In><FieldRef Name="Title" /><Values><Value Type="Text">A</Value><Value Type="Text">B</Value></Values></In>"""),
            await CamlOf(r => titles.Contains(r.Title!)));
        Assert.Equal(
            View("""<In><FieldRef Name="Budget" /><Values><Value Type="Number">100</Value><Value Type="Number">200</Value></Values></In>"""),
            await CamlOf(r => sequence.Contains(r.Budget)));
    }

    /// <summary>The items of a lookup are its groupings, those of a keyed collection its values: neither is what the column holds.</summary>
    [Fact]
    public async Task A_Contains_that_takes_a_key_is_refused_rather_than_sent_with_the_items_of_its_collection()
    {
        var lookup = new[] { "A" }.ToLookup(title => title);
        var keyed = new ByTitle { new ProjectRequest { Title = "A" } };
        var table = new Hashtable { ["A"] = 1 };

        await Assert.ThrowsAsync<NotSupportedException>(() => CamlOf(r => lookup.Contains(r.Title!)));
        await Assert.ThrowsAsync<NotSupportedException>(() => CamlOf(r => keyed.Contains(r.Title!)));
        await Assert.ThrowsAsync<NotSupportedException>(() => CamlOf(r => table.Contains(r.Title!)));
    }

    /// <summary>SharePoint compares in its own way, whatever the comparer says. That goes for the one that C# would use without being told, too.</summary>
    [Fact]
    public async Task A_Contains_with_a_comparer_is_refused_rather_than_sent_without_it()
    {
        string?[] array = ["A"];
        List<string?> list = ["A"];

        await Assert.ThrowsAsync<NotSupportedException>(() => CamlOf(r => array.Contains(r.Title, StringComparer.Ordinal)));
        await Assert.ThrowsAsync<NotSupportedException>(() => CamlOf(r => list.Contains(r.Title, StringComparer.Ordinal)));
        await Assert.ThrowsAsync<NotSupportedException>(() => CamlOf(r => list.Contains(r.Title, StringComparer.OrdinalIgnoreCase)));
    }

    [Fact]
    public async Task A_collection_whose_type_does_not_say_what_it_holds_is_sent_with_what_it_does()
    {
        var strings = new StringCollection { "A" };
        var anything = new ArrayList { "A" };
        var one = View("""<In><FieldRef Name="Title" /><Values><Value Type="Text">A</Value></Values></In>""");

        Assert.Equal(one, await CamlOf(r => strings.Contains(r.Title)));
        Assert.Equal(one, await CamlOf(r => anything.Contains(r.Title)));
    }

    private sealed class ByTitle : KeyedCollection<string, ProjectRequest>
    {
        protected override string GetKeyForItem(ProjectRequest item) => item.Title!;
    }

    [Fact]
    public async Task Contains_on_an_empty_local_collection_matches_no_items_instead_of_all()
    {
        var none = new List<int>();

        Assert.Equal(View("""<IsNull><FieldRef Name="ID" /></IsNull>"""), await CamlOf(r => none.Contains(r.Budget)));
    }

    [Fact]
    public async Task None_of_a_local_collection_is_sent_as_a_Where_that_says_not_for_each_of_its_values()
    {
        var titles = new List<string?> { "A", "B", "C", "B" };
        int[] budgets = [100, 200];
        int[] ids = [1, 2];

        Assert.Equal(
            await CamlOf(r => r.Title != "A" && r.Title != "B" && r.Title != "C"),
            await CamlOf(r => !titles.Contains(r.Title)));
        Assert.Equal(await CamlOf(r => r.Budget != 100 && r.Budget != 200), await CamlOf(r => !budgets.Contains(r.Budget)));
        Assert.Equal(
            View("""<And><Neq><FieldRef Name="ID" /><Value Type="Counter">1</Value></Neq><Neq><FieldRef Name="ID" /><Value Type="Counter">2</Value></Neq></And>"""),
            await CamlOf(r => !ids.Contains(r.Id)));
        Assert.Equal(await CamlOf(r => r.Title != "A" || r.Approved), await CamlOf(r => !(titles.Take(1).Contains(r.Title) && !r.Approved)));
    }

    [Fact]
    public async Task None_of_an_empty_local_collection_leaves_out_nothing_and_none_of_one_with_null_also_the_empty_items()
    {
        string?[] none = [], onlyNull = [null], withNull = ["A", null];

        Assert.Equal(await CamlOf(_ => true), await CamlOf(r => !none.Contains(r.Title)));
        Assert.Equal(await CamlOf(r => r.Title != null), await CamlOf(r => !onlyNull.Contains(r.Title)));
        Assert.Equal(await CamlOf(r => r.Title != "A" && r.Title != null), await CamlOf(r => !withNull.Contains(r.Title)));
    }

    /// <summary>As with Entity Framework, a search whose fields may be left empty is one condition: city == null || o.City == city.</summary>
    [Theory]
    [InlineData(null, null, false, null)]
    [InlineData("A", null, false, """<Contains><FieldRef Name="Title" /><Value Type="Text">A</Value></Contains>""")]
    [InlineData(null, 5, false, """<Eq><FieldRef Name="Budget" /><Value Type="Number">5</Value></Eq>""")]
    [InlineData("A", 5, false, """<And><Contains><FieldRef Name="Title" /><Value Type="Text">A</Value></Contains><Eq><FieldRef Name="Budget" /><Value Type="Number">5</Value></Eq></And>""")]
    [InlineData("A", 5, true, null)]
    public async Task What_does_not_depend_on_the_item_is_decided_before_the_query_is_sent(string? title, int? budget, bool all, string? where) =>
        Assert.Equal(
            where is null ? $"""<View Scope="Recursive">{ViewFields}<RowLimit Paged="TRUE">5000</RowLimit></View>""" : View(where),
            await CamlOf(r => all || ((title == null || r.Title!.Contains(title)) && (r.Budget == budget || budget == null))));

    [Fact]
    public async Task So_it_is_where_it_is_negated()
    {
        int? budget = 5;
        Expression<Func<ProjectRequest, bool>> asked = r => !(budget != null && r.Budget != budget);

        Assert.Equal(View("""<Eq><FieldRef Name="Budget" /><Value Type="Number">5</Value></Eq>"""), await CamlOf(asked));
        budget = null;
        Assert.Equal($"""<View Scope="Recursive">{ViewFields}<RowLimit Paged="TRUE">5000</RowLimit></View>""", await CamlOf(asked));
    }

    [Fact]
    public async Task A_condition_that_no_item_meets_finds_none()
    {
        string? title = null;

        Assert.Equal(View("""<IsNull><FieldRef Name="ID" /></IsNull>"""), await CamlOf(r => title != null && r.Title!.StartsWith(title)));
        Assert.Equal(View("""<IsNull><FieldRef Name="ID" /></IsNull>"""), await CamlOf(_ => false));
    }

    [Fact]
    public async Task A_null_in_a_local_collection_also_matches_empty_items()
    {
        var titles = new[] { "A", null };

        Assert.Equal(
            View("""<Or><IsNull><FieldRef Name="Title" /></IsNull><In><FieldRef Name="Title" /><Values><Value Type="Text">A</Value></Values></In></Or>"""),
            await CamlOf(r => titles.Contains(r.Title)));
    }

    [Fact]
    public async Task A_local_collection_over_500_values_is_split_into_In_elements_of_at_most_500()
    {
        // Of ids it is split into queries instead: see ManyIdsTests.
        var ids = Enumerable.Range(1, 1001).ToList();

        var caml = XElement.Parse(await CamlOf(r => ids.Contains(r.Budget)));

        var ins = caml.Descendants("In").ToList();
        Assert.Equal([500, 500, 1], ins.Select(i => i.Descendants("Value").Count()));
        Assert.Equal(ids.Select(i => i.ToString(CultureInfo.InvariantCulture)), ins.SelectMany(i => i.Descendants("Value")).Select(v => v.Value));
        Assert.Equal(2, caml.Descendants("Or").Count());
    }

    [Fact]
    public async Task A_filter_on_a_property_mapped_to_a_differently_named_column_uses_the_internal_column_name()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/EmployeeTasks")
            .Column("Title", FieldType.Text)
            .Column("EmployeeTask_Done", FieldType.Boolean);
        await using var context = new EmployeeTasksContext(Options(gateway));

        await context.Tasks.Where(t => !t.Done && t.Title == "Onboard").ToListAsync();

        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><And><Or><Eq><FieldRef Name="EmployeeTask_Done" /><Value Type="Boolean">0</Value></Eq><IsNull><FieldRef Name="EmployeeTask_Done" /></IsNull></Or>""" +
            """<Eq><FieldRef Name="Title" /><Value Type="Text">Onboard</Value></Eq></And></Where></Query><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="EmployeeTask_Done" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task A_filter_on_an_ignored_property_throws_naming_the_property()
    {
        var gateway = new FakeSharePointGateway();
        await using var context = new EmployeeTasksContext(Options(gateway));

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Tasks.Where(t => t.Note == "x").ToQueryPlanAsync());

        Assert.Contains("EmployeeTask.Note", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Where_and_OrderBy_share_one_Query_element_and_Take_keeps_the_filter()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.OrderBy(r => r.Title).Where(r => r.Budget > 1000).Take(5).ToListAsync();

        Assert.Equal(
            $"""<View Scope="Recursive"><Query><Where><Gt><FieldRef Name="Budget" /><Value Type="Number">1000</Value></Gt></Where><OrderBy><FieldRef Name="Title" /></OrderBy></Query>{ViewFields}<RowLimit Paged="TRUE">5</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    /// <summary>The terminal operators' predicate overloads filter exactly as Where does. AnyAsync reads no column of what it finds.</summary>
    [Fact]
    public async Task Terminal_operator_predicates_translate_like_Where()
    {
        const string Where = """<Query><Where><Eq><FieldRef Name="Title" /><Value Type="Text">A</Value></Eq></Where></Query>""";
        var (gateway, list) = Projects.Fake();
        list.Row(1, ("Title", "A"), ("Budget", 1d), ("Cost", null), ("Deadline", DateTime.UtcNow), ("Approved", true));
        await using var context = Projects.Context(gateway);

        await context.ProjectRequests.FirstOrDefaultAsync(r => r.Title == "A");
        await context.ProjectRequests.FirstAsync(r => r.Title == "A");
        await context.ProjectRequests.SingleOrDefaultAsync(r => r.Title == "A");
        await context.ProjectRequests.SingleAsync(r => r.Title == "A");
        await context.ProjectRequests.AnyAsync(r => r.Title == "A");

        Assert.Equal(
            [
                $"<View Scope=\"Recursive\">{Where}{ViewFields}<RowLimit Paged=\"TRUE\">1</RowLimit></View>",
                $"<View Scope=\"Recursive\">{Where}{ViewFields}<RowLimit Paged=\"TRUE\">1</RowLimit></View>",
                $"<View Scope=\"Recursive\">{Where}{ViewFields}<RowLimit Paged=\"TRUE\">2</RowLimit></View>",
                $"<View Scope=\"Recursive\">{Where}{ViewFields}<RowLimit Paged=\"TRUE\">2</RowLimit></View>",
                $"""<View Scope="Recursive">{Where}<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /></ViewFields><RowLimit Paged="TRUE">1</RowLimit></View>""",
            ],
            gateway.CamlRequests.Select(r => r.ViewXml));
    }

    [Fact]
    public async Task A_terminal_operator_predicate_that_cannot_be_translated_throws_before_any_request()
    {
        var (gateway, _) = Projects.Fake();
        await using var context = Projects.Context(gateway);

        await Assert.ThrowsAsync<NotSupportedException>(() => context.ProjectRequests.FirstOrDefaultAsync(r => r.Title!.EndsWith("A")));

        Assert.Empty(gateway.Requests);
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway);

    public sealed class EmployeeTask
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public bool Done { get; set; }
        public string? Note { get; set; }
    }

    private sealed class EmployeeTasksContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<EmployeeTask> Tasks { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<EmployeeTask>()
                .ToList("Lists/EmployeeTasks")
                .InSiteRole("CustomerSite")
                .HasColumnName(t => t.Done, "EmployeeTask_Done")
                .Ignore(t => t.Note);
    }
}
