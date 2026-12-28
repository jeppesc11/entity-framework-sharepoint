using System.Globalization;
using PnP.Core.Model.SharePoint;
using static SharePoint.Lists.Tests.Accounts;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Number, Currency and DateTime columns of a Referenced List travel through a Server Join for reading, but a filter on
/// them never runs on the projected field: SharePoint compares projected non-Text values wrongly.
/// </summary>
public sealed class ProjectedColumnTypesTests
{
    [Fact]
    public async Task Projected_Number_Currency_and_DateTime_values_read_as_the_same_values_a_direct_read_gives()
    {
        var (gateway, orders, accounts) = Fake();
        // As SharePoint projects them: invariant numbers with 15 significant digits, ISO 8601 UTC dates, "" for empty.
        orders
            .Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "Contoso")),
                ("Account_Revenue", new Projected(7, "1250.50000000000")), ("Account_Since", new Projected(7, "2019-04-01T23:30:00Z")),
                ("Account_Balance", new Projected(7, "-0.250000000000000")))
            .Row(2, ("Title", "O2"), ("OrderAccount", Relations.Lookup(8)), ("Account_Title", new Projected(8, "Fabrikam")),
                ("Account_Revenue", new Projected(8, "")), ("Account_Since", new Projected(8, "")), ("Account_Balance", new Projected(8, "")))
            .Row(3, ("Title", "O3"), ("OrderAccount", Relations.Lookup(9)), ("Account_Title", new Projected(9, "Big")),
                ("Account_Revenue", new Projected(9, "100000000000000000000")), ("Account_Since", new Projected(9, "1900-01-01T00:00:00Z")),
                ("Account_Balance", new Projected(9, "123456789.123457")));
        accounts
            .Row(7, ("Title", "Contoso"), ("Notes", null), ("Revenue", 1250.5d), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()))
            .Row(8, ("Title", "Fabrikam"), ("Notes", null), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()))
            .Row(9, ("Title", "Big"), ("Notes", null), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));
        await using var context = Context(gateway);

        var result = await context.Orders.Include(o => o.Account).ToListAsync();

        var contoso = result[0].Account!;
        Assert.Equal(1250.5d, contoso.Revenue);
        Assert.Equal(new DateTime(2019, 4, 1, 23, 30, 0, DateTimeKind.Utc), contoso.Since);
        Assert.Equal(DateTimeKind.Utc, contoso.Since!.Value.Kind);
        Assert.Equal(-0.25m, contoso.Balance);
        var fabrikam = result[1].Account!;
        Assert.Null(fabrikam.Revenue);
        Assert.Null(fabrikam.Since);
        Assert.Null(fabrikam.Balance);
        var big = result[2].Account!;
        Assert.Equal(1e20, big.Revenue);
        Assert.Equal(new DateTime(1900, 1, 1, 0, 0, 0, DateTimeKind.Utc), big.Since);
        Assert.Equal(123456789.123457m, big.Balance);
    }

    /// <summary>
    /// SharePoint projects a calculated column that gives text. But where the formula gives a number, or fails, that is another text than a direct read has, and a filter there finds
    /// others too (<see cref="CalculatedTextTests"/>). So it is read and filtered on its own List.
    /// </summary>
    [Fact]
    public async Task A_calculated_column_is_not_taken_along_in_a_Server_Join_and_not_filtered_there()
    {
        var (gateway, orders, accounts) = Fake();
        accounts.Columns.RemoveAll(column => column.InternalName is "Notes");
        accounts.Column("Notes", FieldType.Calculated).Row(7, ("Title", "Contoso"), ("Notes", "DK/Gold"));
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)));
        await using var context = Context(gateway);

        var read = context.Orders.Select(o => o.Account!.Notes);
        var steps = (await read.ToQueryPlanAsync()).Steps;
        Assert.Equal([QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch], steps.Select(step => step.Kind));
        Assert.DoesNotContain("Account_Notes", steps[0].Caml);
        Assert.Equal(["DK/Gold"], await read.ToListAsync());

        foreach (var filtered in new[] { context.Orders.Where(o => o.Account!.Notes == "DK/Gold"), context.Orders.Where(o => o.Account!.Notes!.Contains("Gold")) })
        {
            Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query], (await filtered.ToQueryPlanAsync()).Steps.Select(step => step.Kind));
        }
    }

    [Theory]
    [InlineData("Revenue", """<Gt><FieldRef Name="Revenue" /><Value Type="Number">1000</Value></Gt>""")]
    [InlineData("Balance", """<Lt><FieldRef Name="Balance" /><Value Type="Number">1</Value></Lt>""")]
    [InlineData("Since", """<Eq><FieldRef Name="Since" /><Value Type="DateTime" IncludeTimeValue="TRUE" StorageTZ="TRUE">2019-04-01T23:30:00Z</Value></Eq>""")]
    public async Task A_filter_on_an_included_Number_Currency_or_DateTime_column_walks_the_Referenced_List_instead_of_filtering_the_projection(
        string property,
        string walkWhere)
    {
        var (gateway, _, _) = Fake();
        await using var context = Context(gateway);
        var since = new DateTime(2019, 4, 1, 23, 30, 0, DateTimeKind.Utc);
        var included = context.Orders.Include(o => o.Account);
        var query = property switch
        {
            "Revenue" => included.Where(o => o.Account!.Revenue > 1000),
            "Balance" => included.Where(o => o.Account!.Balance < 1),
            _ => included.Where(o => o.Account!.Since == since),
        };

        var plan = await query.ToQueryPlanAsync();

        Assert.Equal(QueryPlanStepKind.ReverseWalk, plan.Steps[0].Kind);
        Assert.Equal(
            $"""<View Scope="RecursiveAll"><Query><Where>{walkWhere}</Where></Query><ViewFields><FieldRef Name="ID" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        var keyed = plan.Steps[1];
        Assert.Equal("OrderAccount", keyed.KeyField);
        Assert.Equal(["Account"], keyed.ServerJoins);
        Assert.Contains($"""<FieldRef Name="Account_{property}" />""", keyed.Caml);
        Assert.DoesNotContain($"""<FieldRef Name="Account_{property}" /><Value""", keyed.Caml);
    }

    [Theory]
    [InlineData("1E-07", 0.0000001, "0.0000001")]
    [InlineData("-2.5E-05", -0.000025, "-0.000025")]
    [InlineData("1.5E+20", 150000000000000000000d, "150000000000000000000")]
    public async Task A_number_with_an_exponent_comes_through_a_Server_Join_as_it_is(string text, double number, string balance)
    {
        var (gateway, orders, accounts) = Fake();
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "Contoso")),
            ("Account_Revenue", new Projected(7, text)), ("Account_Since", new Projected(7, "")), ("Account_Balance", new Projected(7, text)));
        accounts.Row(7, ("Title", "Contoso"), ("Notes", null), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));
        await using var context = Context(gateway);

        var account = Assert.Single(await context.Orders.Include(o => o.Account).ToListAsync()).Account!;

        Assert.Equal(number, account.Revenue);
        Assert.Equal(balance, account.Balance?.ToString(CultureInfo.InvariantCulture));
    }

    [Theory]
    [InlineData("Account_Revenue", "1.234,5")]
    [InlineData("Account_Balance", "kr 12")]
    [InlineData("Account_Since", "2019-04-01 23:30:00")]
    public async Task A_projected_value_in_another_format_throws_instead_of_being_guessed_at(string field, string text)
    {
        var (gateway, orders, accounts) = Fake();
        var values = new List<(string, object?)>
        {
            ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "Contoso")),
            ("Account_Revenue", new Projected(7, "")), ("Account_Since", new Projected(7, "")), ("Account_Balance", new Projected(7, "")),
        };
        values[values.FindIndex(v => v.Item1 == field)] = (field, new Projected(7, text));
        orders.Row(1, [.. values]);
        accounts.Row(7, ("Title", "Contoso"), ("Notes", null), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Include(o => o.Account).ToListAsync());

        Assert.Contains($"projected through a Server Join as '{field}'", error.Message);
        Assert.Contains("holds a text that is not a ", error.Message);
        Assert.DoesNotContain(text, error.Message);
        Assert.Contains("List Lists/Accounts", error.Message);
    }
}
