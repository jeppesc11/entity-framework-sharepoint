using System.Globalization;
using System.Linq.Expressions;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>What a Select gives for an item where something that it reads is empty, or leads to no item, beside items that have it all.</summary>
public sealed class EmptyValueTests
{
    [Fact]
    public async Task What_can_be_null_is_null_where_an_own_column_is_empty()
    {
        await AssertOrdersAsync<string?>(["ACTIVE", null, "NEW"], o => o.Stage!.ToUpperInvariant());
        await AssertOrdersAsync<int?>([6, null, 3], o => (int?)o.Stage!.Length);
        await AssertOrdersAsync<int?>([7, null, 4], o => (int?)(o.Stage!.Length + 1));
        await AssertOrdersAsync<long?>([-6, null, -3], o => (long?)-o.Stage!.Length);
        await AssertOrdersAsync<int?>([2026, null, null], o => (int?)o.DueDate!.Value.Year);
        await AssertOrdersAsync<DateTime?>([Due.AddDays(3), null, null], o => (DateTime?)o.DueDate!.Value.AddDays(o.Count!.Value));
        await AssertOrdersAsync<string?>(["tive", null, null], o => o.Stage!.Substring(o.Count!.Value - 1));
        await AssertOrdersAsync<int?>([2, null, null], o => (int?)o.Marks!.Count);
        await AssertOrdersAsync<string?>(["A", null, null], o => o.Marks!.Select(m => m.ToUpperInvariant()).First());
        await AssertOrdersAsync<string?>(["Ac", null, "New"], o => o.Stage!.Split(new[] { 't' })[0]);
        await AssertOrdersAsync<int?>([2, null, 1], o => (int?)o.Stage!.Split(new[] { 't' }).Length);
    }

    [Fact]
    public async Task A_property_that_can_be_null_takes_what_is_missing()
    {
        await using var context = Context(Fake());

        var rows = await context.Orders.Select(o => new Row { Length = o.Stage!.Length, City = o.Customer!.City!.Trim() }).ToListAsync();

        Assert.Equal([6, null, 3], rows.Select(r => r.Length));
        Assert.Equal(["Aarhus", null, null], rows.Select(r => r.City));
    }

    [Fact]
    public async Task A_condition_on_an_empty_own_column_is_not_met_so_its_opposite_is()
    {
        await AssertOrdersAsync([true, false, false], o => o.Stage!.Length > 3);
        await AssertOrdersAsync([false, true, true], o => !(o.Stage!.Length > 3));
        await AssertOrdersAsync([false, false, true], o => o.Stage!.Length <= 3);
        await AssertOrdersAsync([true, false, false], o => o.Stage!.Contains("A"));
        await AssertOrdersAsync([false, true, true], o => !o.Stage!.Contains("A"));
        await AssertOrdersAsync([true, false, false], o => o.DueDate!.Value > Due.AddDays(-1));
        await AssertOrdersAsync([true, false, false], o => o.DueDate!.Value.Date == Due.Date && o.Count!.Value == 3);
        await AssertOrdersAsync(["some", "none", "none"], o => o.Marks!.Any() ? "some" : "none");
        await AssertOrdersAsync([true, false, false], o => o.Marks!.Any(m => m.StartsWith('a')));
        await AssertOrdersAsync([true, false, false], o => Counts.Contains(o.Count!.Value));
        await AssertOrdersAsync([true, false, false], o => CountsArray.Contains(o.Count!.Value));
    }

    /// <summary>The condition has its answer before the cast, so there is no value missing, unlike what <c>(bool?)o.Done!.Value</c> reads.</summary>
    [Fact]
    public async Task A_condition_on_an_empty_column_is_not_met_as_a_bool_that_can_be_null_either()
    {
        await AssertOrdersAsync<bool?>([true, false, true], o => (bool?)o.Stage!.Contains("e"));
        await AssertOrdersAsync<bool?>([true, false, false], o => (bool?)(o.Stage!.Length > 3));
        await AssertOrdersAsync<bool?>([true, null, null], o => (bool?)o.Done!.Value);
    }

    /// <summary>
    /// As a filter of the library's has it, and so Entity Framework: neither the condition nor its opposite finds an order where the yes/no column is empty, or that has no
    /// customer to ask.
    /// </summary>
    [Fact]
    public async Task A_yes_or_no_that_is_missing_meets_neither_the_condition_nor_its_opposite()
    {
        await AssertNorthAsync([1], s => s.Orders!.Where(o => o.Customer!.Regular).Select(o => o.Id));
        await AssertNorthAsync([3], s => s.Orders!.Where(o => !o.Customer!.Regular).Select(o => o.Id));
        await AssertNorthAsync([1], s => s.Orders!.Where(o => o.Done!.Value).Select(o => o.Id));
        await AssertNorthAsync<int>([], s => s.Orders!.Where(o => !o.Done!.Value).Select(o => o.Id));
        await AssertNorthAsync([1], s => s.Orders!.AsQueryable().Where(o => (bool)o.Done!).Select(o => o.Id));

        // In parts of a condition, each for itself.
        await AssertNorthAsync([1, 2], s => s.Orders!.Where(o => o.Done!.Value || o.Id == 2).Select(o => o.Id));
        await AssertNorthAsync([3], s => s.Orders!.Where(o => o.Id > 1 && !o.Customer!.Regular).Select(o => o.Id));
        await AssertNorthAsync([1, 3], s => s.Orders!.Where(o => !(o.Customer!.Regular && o.Id > 1)).Select(o => o.Id));
        await AssertNorthAsync([3], s => s.Orders!.Where(o => !(o.Customer!.Regular || o.Id == 2)).Select(o => o.Id));
        await AssertNorthAsync([1], s => s.Orders!.Where(o => !!o.Customer!.Regular).Select(o => o.Id));

        await AssertOrdersAsync(["yes", "no", "no"], o => o.Done!.Value ? "yes" : "no");
        await AssertOrdersAsync(["no", "no", "yes"], o => !o.Customer!.Regular ? "yes" : "no");

        await using var context = Context(Fake());
        Assert.Equal([(1, 1, true, false), (0, 0, false, true)], await context.Shipments.Select(s => new ValueTuple<int, int, bool, bool>(
            s.Orders!.Count(o => o.Done!.Value), s.Orders!.Count(o => !o.Customer!.Regular), s.Orders!.Any(o => o.Customer!.Regular), s.Orders!.All(o => o.Done!.Value))).ToListAsync());
        Assert.Equal([1, null], await context.Shipments.Select(s => (int?)s.Orders!.FirstOrDefault(o => o.Done!.Value)!.Id).ToListAsync());
    }

    /// <summary>As a value, it is one that cannot be null.</summary>
    [Fact]
    public async Task A_yes_or_no_that_is_missing_still_fails_where_it_is_not_a_condition()
    {
        AssertSays(await OrdersErrorAsync(o => !o.Done!.Value), 2, "(bool?)!o.Done.Value");
        await using var context = Context(Fake());
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.Shipments.Select(s => s.Orders!.Select(o => o.Done!.Value).ToList()).ToListAsync());
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.Shipments.Select(s => s.Orders!.OrderBy(o => o.Done!.Value).ToList()).ToListAsync());
    }

    /// <summary>As C# compares values that can be null, and as Entity Framework does.</summary>
    [Fact]
    public async Task What_is_missing_equals_only_what_is_missing_too()
    {
        await AssertOrdersAsync([false, false, true], o => o.Stage!.Length == 3);
        await AssertOrdersAsync([true, true, false], o => o.Stage!.Length != 3);
        await AssertOrdersAsync([false, true, false], o => o.Stage!.Length == o.Count!.Value);
        await AssertOrdersAsync([true, false, true], o => o.Stage!.Length != o.Count!.Value);
    }

    [Fact]
    public async Task Any_other_value_fails_for_an_empty_own_column_and_says_what_to_write()
    {
        AssertSays(await OrdersErrorAsync(o => o.Stage!.Length), 2, "'o.Stage.Length' of type int", "(int?)o.Stage.Length", "'o.Stage' for null");
        AssertSays(await OrdersErrorAsync(o => o.DueDate!.Value), 2, "'o.DueDate.Value' of type DateTime", "(DateTime?)o.DueDate.Value", "'o.DueDate' for null");
        AssertSays(await OrdersErrorAsync(o => new { Year = (long)o.DueDate!.Value.Year }), 2, "'o.DueDate.Value.Year' of type int", "(int?)o.DueDate.Value.Year", "'o.DueDate' for null");
        AssertSays(await OrdersErrorAsync(o => (int)o.Count!), 2, "'o.Count' of type int", "'o.Count' is null");
        AssertSays(await OrdersErrorAsync(o => o.Done!.Value), 2, "'o.Done.Value' of type bool", "(bool?)o.Done.Value");
        AssertSays(await OrdersErrorAsync(o => o.Stage!.Length + o.Count!.Value), 2, "'o.Stage' or 'o.Count' is null", "(int?)(o.Stage.Length + o.Count.Value)");
    }

    /// <summary>What the compiler makes of a cast is no C#, and a cast to <c>decimal</c> is a call of a method to it.</summary>
    [Fact]
    public async Task The_error_shows_a_cast_as_the_selector_has_it()
    {
        AssertSays(await OrdersErrorAsync(o => (decimal)o.Customer!.Id), 2, "'o.Customer.Id' of type int", "(int?)o.Customer.Id,", "'o.Customer' for null");
        AssertSays(await OrdersErrorAsync(o => (decimal)o.Count!), 2, "'o.Count' of type int", "(int?)o.Count,");
        AssertSays(await OrdersErrorAsync(o => (Pieces)o.Customer!.Id), 2, "'o.Customer.Id' of type int", "(int?)o.Customer.Id,");
        AssertSays(
            await OrdersErrorAsync(o => (decimal)o.Stage!.Length * 2),
            2,
            "'((decimal)o.Stage.Length * 2)' of type decimal", "(decimal?)((decimal)o.Stage.Length * 2),");
        AssertSays(await OrdersErrorAsync(o => ((IFormattable)o.Count!.Value).GetHashCode()), 2, "'((IFormattable)o.Count.Value).GetHashCode()' of type int");
        AssertSays(
            await OrdersErrorAsync(o => (decimal?)Math.Round((decimal)o.Count!.Value)),
            2,
            "'Math.Round((decimal)o.Count.Value)' cannot take null", "o.Count == null ? null : (decimal?)Math.Round((decimal)o.Count.Value)");
    }

    /// <summary>It is meant to be copied, and nobody can write what the compiler makes of a variable, a condition or a <c>let</c>.</summary>
    [Fact]
    public async Task The_error_shows_what_the_developer_wrote_and_not_what_the_compiler_made_of_it()
    {
        var factor = 2;
        var form = new Row { Length = 2 };
        AssertSays(await OrdersErrorAsync(o => o.Count!.Value * factor), 2, "(int?)(o.Count.Value * factor),");
        AssertSays(await OrdersErrorAsync(o => o.Count!.Value * form.Length!.Value), 2, "(int?)(o.Count.Value * form.Length.Value),");
        AssertSays(await OrdersErrorAsync(o => o.Id > 0 ? o.Count!.Value : 1), 2, "(int?)((o.Id > 0) ? o.Count.Value : 1),");
        AssertSays(await OrdersErrorAsync(o => (o.Id > 1 && !(o.Id > 2)) || o.Id == 0 ? o.Count!.Value : 1), 2, "(int?)((((o.Id > 1) && !(o.Id > 2)) || (o.Id == 0)) ? o.Count.Value : 1),");
        AssertSays(await OrdersErrorAsync(o => !o.Done!.Value), 2, "'!o.Done.Value' of type bool");
        AssertSays(await OrdersErrorAsync(o => o.Stage!.Split(new[] { 't' }).Length), 2, "(int?)o.Stage.Split(new [] {'t'}).Length,");
        AssertSays(await OrdersErrorAsync(o => Powers[o.Count!.Value]), 2, "(int?)EmptyValueTests.Powers[o.Count.Value],");
        AssertSays(await OrdersErrorAsync(o => Math.Abs(Math.Max(o.Count!.Value, 1))), 2, "o.Count == null ? null : (int?)Math.Max(o.Count.Value, 1)");
    }

    /// <summary>After a <c>let</c>, the compiler carries the order on in an object of its own.</summary>
    [Fact]
    public async Task The_error_names_the_order_that_lacks_the_value_after_a_let_too()
    {
        AssertSays(
            await ShipmentsErrorAsync(s => (from o in s.Orders let n = o.Title select new { n, Count = o.Count!.Value }).ToList()),
            2,
            "'o.Count.Value' of type int", "(int?)o.Count.Value,", "'o.Count' for null");
        AssertSays(
            await ShipmentsErrorAsync(s => (from o in s.Orders let n = o.Title let m = n + "m" where m != "" select o.DueDate!.Value.Year).ToList()),
            2,
            "'o.DueDate.Value.Year' of type int");
        AssertSays(await ShipmentsErrorAsync(s => s.Orders!.Select(o => new { Order = o, o.Title }).Select(x => x.Order.Count!.Value).ToList()), 2, "'x.Order.Count.Value' of type int");
        AssertSays(await ShipmentsErrorAsync(s => s.Orders!.Concat(s.Orders!).Select(o => o.Count!.Value).ToList()), 2, "'o.Count.Value' of type int");
    }

    /// <summary>C# makes two casts of <c>(long?)</c>, one to <c>long</c> before it, and writes them itself for a property of type <c>long?</c>.</summary>
    [Fact]
    public async Task What_is_missing_is_null_as_a_wider_number_too()
    {
        await AssertOrdersAsync<long?>([7, null, 8], o => (long?)o.Customer!.Id);
        await AssertOrdersAsync<decimal?>([7, null, 8], o => (decimal?)o.Customer!.Id);
        await AssertOrdersAsync<double?>([7, null, 8], o => (double?)o.Customer!.Id);
        await AssertOrdersAsync<long?>([2, null, null], o => (long?)o.Customer!.Rank!.Value);
        await AssertOrdersAsync<decimal?>([2, null, null], o => o.Customer!.Rank);
        await AssertOrdersAsync<double?>([2, null, null], o => (double?)o.Customer!.Rank!.Value);
        await using var context = Context(Fake());

        var rows = await context.Orders.Select(o => new Totals { Long = o.Customer!.Id, Decimal = o.Customer!.Id, Double = o.Customer!.Id }).ToListAsync();

        Assert.Equal([(7, 7, 7), (null, null, null), (8, 8, 8)], rows.Select(row => (row.Long, row.Decimal, row.Double)));
    }

    [Fact]
    public async Task What_is_read_through_a_navigation_goes_by_the_same_rules()
    {
        await AssertOrdersAsync<string?>(["AARHUS", null, null], o => o.Customer!.City!.Trim().ToUpperInvariant());
        await AssertOrdersAsync<int?>([4, null, null], o => (int?)(o.Customer!.Rank!.Value * 2));
        await AssertOrdersAsync<int?>([2026, null, null], o => (int?)o.Customer!.Since!.Value.Year);
        await AssertOrdersAsync<bool?>([true, null, false], o => (bool?)o.Customer!.Regular);
        await AssertOrdersAsync<int?>([8, null, 9], o => (int?)(o.Customer!.Id + 1));
        await AssertOrdersAsync([true, false, false], o => o.Customer!.City!.Contains("Aarhus"));
        await AssertOrdersAsync([false, true, true], o => !(o.Customer!.Rank!.Value > 1));
        await AssertOrdersAsync([false, false, true], o => o.Customer!.Id == 8);
        await AssertOrdersAsync([false, false, false], o => o.Customer!.Title!.Length > 3 && o.Payer!.Title!.Length > 3);

        AssertSays(await OrdersErrorAsync(o => o.Customer!.City!.Length), 2, "'o.Customer.City' for null", "(int?)o.Customer.City.Length");
        AssertSays(await OrdersErrorAsync(o => o.Customer!.Regular), 2, "'o.Customer' for null", "(bool?)o.Customer.Regular");
        AssertSays(await OrdersErrorAsync(o => o.Customer!.Id), 2, "'o.Customer' for null", "(int?)o.Customer.Id");
    }

    /// <summary>Order 2 has a title and no stage, and nothing by which .NET could look for it.</summary>
    [Fact]
    public async Task A_method_of_NETs_that_takes_no_null_is_not_called_with_an_empty_column()
    {
        await AssertOrdersAsync([false, false, false], o => o.Title!.Contains(o.Stage!));
        await AssertOrdersAsync([true, true, true], o => !o.Title!.StartsWith(o.Stage!));
        await AssertOrdersAsync([false, false, false], o => o.Title!.Contains(o.Customer!.City!));
        await AssertOrdersAsync<int?>([-1, null, -1], o => (int?)o.Title!.IndexOf(o.Stage!));
        await AssertOrdersAsync<string?>(["ActiveDesks", null, "NewLamps"], o => o.Title!.Insert(0, o.Stage!));
        await AssertOrdersAsync<string?>(["running", null, null], o => Meanings[o.Stage!]);
        await AssertOrdersAsync<int?>([3, null, null], o => (int?)o.Title!.Take(3).Concat(o.Stage!).Take(o.Count!.Value).Count());

        AssertSays(await OrdersErrorAsync(o => o.Title!.IndexOf(o.Stage!)), 2, "'o.Title.IndexOf(o.Stage)' of type int", "'o.Stage' is null", "(int?)o.Title.IndexOf(o.Stage)");
    }

    /// <summary>These hold their items by a key that cannot be null, though the interface does not say so.</summary>
    [Fact]
    public async Task A_dictionary_is_not_asked_for_an_empty_key_whatever_it_is_held_as()
    {
        IReadOnlyDictionary<string, string?> readOnly = Meanings;
        IDictionary<string, string?> any = Meanings;

        await AssertOrdersAsync<string?>(["running", null, null], o => readOnly[o.Stage!]);
        await AssertOrdersAsync<string?>(["running", null, null], o => any[o.Stage!]);
        await AssertOrdersAsync([true, false, true], o => readOnly.ContainsKey(o.Stage!));
        await AssertOrdersAsync([true, false, true], o => any.ContainsKey(o.Stage!));
        await AssertOrdersAsync<string?>(["running", null, null], o => o.Stage == null ? null : readOnly.GetValueOrDefault(o.Stage));
        AssertSays(await OrdersErrorAsync(o => readOnly.GetValueOrDefault(o.Stage!)), 2, "'o.Stage' of type string", "o.Stage == null ? null : ");
    }

    /// <summary>What .NET makes of a null, such as an order, counts.</summary>
    [Fact]
    public async Task A_method_of_NETs_that_takes_a_null_is_called_with_an_empty_column()
    {
        await AssertOrdersAsync<string?>(["Dks", "Chairs", "Lamps"], o => o.Title!.Replace("es", o.Marks!.FirstOrDefault(m => m == "c")));
        await AssertOrdersAsync([false, true, false], o => o.Title!.CompareTo(o.Stage) > 0 && o.Stage == null);
        await AssertOrdersAsync([false, false, false], o => o.Title!.Equals(o.Stage));
        await AssertOrdersAsync([true, true, false], o => Stages.Contains(o.Stage));
        await AssertOrdersAsync([true, true, false], o => StagesArray.Contains(o.Stage));
        await AssertOrdersAsync([1, 1, 1], o => o.Title!.Split(o.Stage, StringSplitOptions.None).Length);
    }

    [Fact]
    public async Task What_is_read_of_the_items_of_a_lookup_with_several_values_goes_by_the_same_rules()
    {
        await AssertNorthAsync<string?>(["ACTIVE", null, "NEW"], s => s.Orders!.Select(o => o.Stage!.ToUpperInvariant()));
        await AssertNorthAsync<string?>(["Aarhus", null, null], s => s.Orders!.Select(o => o.Customer!.City!.Trim()));
        await AssertNorthAsync<int?>([7, null, 4], s => s.Orders!.Select(o => (int?)(o.Stage!.Length + 1)));
        await AssertNorthAsync<int?>([6, null, 3], s => s.Orders!.Select(o => o.Stage).Select(stage => (int?)stage!.Length));
        await AssertNorthAsync([false, true, true], s => s.Orders!.Select(o => !(o.Stage!.Length > 3)));
        await AssertNorthAsync([1], s => s.Orders!.Where(o => o.Stage!.Contains("A")).Select(o => o.Id));
        await AssertNorthAsync([1, 3], s => s.Orders!.Where(o => o.Customer!.Title!.Length > 3).Select(o => o.Id));
    }

    /// <summary>A sequence runs when the caller reads it, and the error names the order and not the shipment, unless there is no item to name.</summary>
    [Fact]
    public async Task Any_other_value_fails_for_an_empty_column_of_one_of_several_and_names_that_item()
    {
        await using var context = Context(Fake());

        var lengths = await context.Shipments.Select(s => s.Orders!.Select(o => o.Stage!.Length)).ToListAsync();
        AssertSays(Assert.Throws<InvalidOperationException>(() => lengths[0].ToList()), 2, "'o.Stage.Length' of type int", "(int?)o.Stage.Length");

        var ranks = await context.Shipments.Select(s => s.Orders!.Select(o => o.Customer).Select(c => c!.Rank!.Value)).ToListAsync();
        var ofNoCustomer = Assert.Throws<InvalidOperationException>(() => ranks[0].Skip(1).First());
        Assert.Contains($"for item 1 in List Lists/Shipments on Site {Projects.CustomerSiteUrl}", ofNoCustomer.Message);
        var ofNoRank = Assert.Throws<InvalidOperationException>(() => ranks[0].Skip(2).First());
        Assert.Contains($"for item 8 in List Lists/Customers on Site {Projects.CustomerSiteUrl}", ofNoRank.Message);
    }

    [Fact]
    public async Task An_item_that_an_operator_does_not_find_has_nothing_either()
    {
        await AssertOrdersAsync<string?>([" Aarhus ", null, null], o => (o.Payer ?? o.Customer)!.City);
        await AssertOrdersAsync<string?>(["Aarhus", null, null], o => (o.Customer ?? o.Payer)!.City!.Trim());
        await AssertOrdersAsync<string?>(["Contoso", null, "Fabrikam"], o => (o.Id > 0 ? o.Customer : o.Payer)!.Title);
        await AssertNorthAsync<string?>([" Aarhus ", null, null], s => from o in s.Orders let customer = o.Customer select customer.City);
        await AssertNorthAsync<int?>([2, null, null], s => from o in s.Orders let customer = o.Customer select (int?)customer.Rank!.Value);

        await using var context = Context(Fake());
        Assert.Equal<string?>(["ACTIVE", null], await context.Shipments.Select(s => s.Orders!.FirstOrDefault()!.Stage!.ToUpperInvariant()).ToListAsync());
        Assert.Equal<string?>([null, null], await context.Shipments.Select(s => s.Orders!.FirstOrDefault(o => o.Id == 99)!.Customer!.City!.Trim()).ToListAsync());
        Assert.Equal([1, 1], (await context.Shipments.Select(s => s.Orders!.DefaultIfEmpty().Select(o => o!.Title!.Trim()).ToList()).ToListAsync()).Select(t => t.Count(x => x is null or "Desks")));
        Assert.Equal([3, 0], await context.Shipments.Select(s => s.Orders!.Count).ToListAsync());

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Shipments.Select(s => s.Orders!.DefaultIfEmpty().Select(o => o!.Id).ToList()).ToListAsync());
        Assert.Contains("'o' for null", error.Message);
        Assert.Contains("for item 2 in List Lists/Shipments", error.Message);
    }

    [Fact]
    public async Task What_the_selector_says_of_null_itself_counts()
    {
        await AssertOrdersAsync([6, -1, 3], o => (int?)o.Stage!.Length ?? -1);
        await AssertOrdersAsync([3, 0, 3], o => o.Count ?? (o.Stage == null ? 0 : o.Stage.Length));
        await AssertOrdersAsync<int?>([3, null, 3], o => (int?)(o.Count ?? o.Stage!.Length));
        await AssertOrdersAsync<long?>([3, null, 3], o => (long?)(o.Count ?? (long)o.Stage!.Length));
        await AssertOrdersAsync<int?>([6, null, 3], o => (int?)(o.Id == 0 ? 0 : o.Stage!.Length));
        await AssertOrdersAsync([true, false, false], o => o.DueDate.HasValue);
        await AssertOrdersAsync([3, 0, 0], o => o.Count.GetValueOrDefault());
        await AssertOrdersAsync([true, false, false], o => o.Done != null && o.Done.Value);
        await AssertOrdersAsync<bool?>([true, null, null], o => (bool?)(o.Id > 0 && o.Done!.Value));
        await AssertOrdersAsync<bool?>([true, true, true], o => (bool?)(o.Id > 0 || o.Done!.Value));
        await AssertOrdersAsync<bool?>([false, null, null], o => (bool?)!o.Done!.Value);
        await AssertOrdersAsync(["Active!", "!", "New!"], o => o.Stage!.Trim() + "!");
        await AssertOrdersAsync(["6", "", "3"], o => $"{o.Stage!.Length}");
    }

    [Fact]
    public async Task A_method_of_the_applications_own_is_called_with_null_and_what_it_throws_goes_through()
    {
        await AssertOrdersAsync(["Active", "(none)", "New"], o => OrNone(o.Stage));
        await AssertOrdersAsync(["Active", "(none)", "New"], o => o.Stage!.Trim().OrNoneOfIts());
        await AssertOrdersAsync(["Aarhus", "(none)", "(none)"], o => OrNone(o.Customer!.City!.Trim()));
        await AssertOrdersAsync(["6", "(none)", "3"], o => NumberOrNone(o.Stage!.Length));

        await using var context = Context(Fake());
        var own = await Assert.ThrowsAsync<ArgumentNullException>(() => context.Orders.Select(o => Required(o.Stage)).ToListAsync());
        Assert.Equal("stage", own.ParamName);
        await Assert.ThrowsAsync<NullReferenceException>(() => context.Orders.Select(o => Nothing(o.Stage)!.Length).ToListAsync());
    }

    [Fact]
    public async Task A_method_on_an_item_that_is_not_there_is_not_called()
    {
        await using var context = Context(Fake());

        Assert.Equal<string?>(["1: Desks", null], await context.Shipments.Select(s => s.Orders!.FirstOrDefault()!.Described()).ToListAsync());
    }

    [Fact]
    public async Task A_variable_of_the_applications_own_that_is_null_throws_as_before()
    {
        await using var context = Context(Fake());
        var form = new Row();

        await Assert.ThrowsAsync<NullReferenceException>(() => context.Orders.Select(o => new { o.Title, form.City!.Length }).ToListAsync());
        await Assert.ThrowsAsync<NullReferenceException>(() => context.Orders.Select(o => new { o.Title, City = form.City!.Trim() }).ToListAsync());
        var none = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Select(o => new { o.Title, form.Length!.Value }).ToListAsync());
        Assert.DoesNotContain("The projection reads", none.Message);
    }

    /// <summary>Entity Framework has the database give null here. The error has what to write, and that gives the same.</summary>
    [Fact]
    public async Task A_static_method_that_takes_no_null_fails_and_the_error_says_how_to_write_it()
    {
        AssertSays(await OrdersErrorAsync(o => (int?)Math.Abs(o.Count!.Value)), 2, "'o.Count.Value' of type int", "o.Count == null ? null : (int?)Math.Abs(o.Count.Value)");
        AssertSays(await OrdersErrorAsync(o => NumberOf(o.Count!.Value)), 2, "'o.Count.Value' of type int", "o.Count == null ? null : EmptyValueTests.NumberOf(o.Count.Value)");

        await AssertOrdersAsync<int?>([3, null, null], o => o.Count == null ? null : (int?)Math.Abs(o.Count.Value));
    }

    /// <summary>.NET's own error would name neither the order nor the column.</summary>
    [Fact]
    public async Task A_static_method_that_takes_no_null_text_fails_as_one_that_takes_a_number_does()
    {
        AssertSays(await OrdersErrorAsync(o => Path.Combine(o.Title!, o.Stage!)), 2, "'o.Stage' of type string", "where 'o.Stage' is null", "o.Stage == null ? null : Path.Combine(o.Title, o.Stage)");
        AssertSays(await OrdersErrorAsync(o => Uri.EscapeDataString(o.Customer!.City!)), 2, "'o.Customer.City' is null", "o.Customer.City == null ? null : Uri.EscapeDataString(o.Customer.City)");
        AssertSays(await OrdersErrorAsync(o => string.Join(", ", o.Marks!)), 2, "'o.Marks' is null");

        await AssertOrdersAsync<string?>(["Desks/Active", null, "Lamps/New"], o => o.Stage == null ? null : Path.Combine(o.Title!, o.Stage).Replace('\\', '/'));
        await AssertOrdersAsync([false, true, false], o => string.IsNullOrEmpty(o.Stage));
        await AssertOrdersAsync([0, 1, 0], o => string.Compare(o.Title, o.Stage, StringComparison.Ordinal) > 0 && o.Stage == null ? 1 : 0);
        await AssertOrdersAsync(["Desks-Active", "Chairs-", "Lamps-New"], o => string.Concat(o.Title, "-", o.Stage));
    }

    /// <summary>A column that takes several values is read as null where it is empty, and .NET's own operator would go on into that.</summary>
    [Fact]
    public async Task An_empty_column_of_several_values_adds_none_to_those_of_the_others()
    {
        await AssertNorthAsync(["a", "b"], s => s.Orders!.SelectMany(o => o.Marks!));
        await AssertNorthAsync(["a0", "b0"], s => s.Orders!.SelectMany((o, i) => o.Marks!, (o, mark) => mark).Select((mark, i) => mark + "0"));
        await AssertNorthAsync(["Desks a", "Desks b"], s => from o in s.Orders from mark in o.Marks! select o.Title + " " + mark);
        await AssertNorthAsync(["a", "b"], s => s.Orders!.AsQueryable().SelectMany(o => o.Marks!));

        await using var context = Context(Fake());
        var own = await Assert.ThrowsAnyAsync<Exception>(() => context.Shipments.Select(s => s.Orders!.SelectMany(o => NoMarks(o)!).ToList()).ToListAsync());
        Assert.True(own is NullReferenceException or ArgumentNullException, "It is .NET's own error, which each version has another of.");
    }

    [Fact]
    public async Task What_a_selector_takes_out_of_an_object_that_it_has_just_made_goes_by_the_same_rules()
    {
        await AssertOrdersAsync<string?>([" Aarhus ", null, null], o => new[] { o.Customer, o.Payer }.FirstOrDefault(c => c != null)!.City);
        await AssertOrdersAsync<string?>([" Aarhus ", null, null], o => new List<Customer?> { o.Customer, o.Payer }.FirstOrDefault(c => c != null)!.City);
        await AssertOrdersAsync<string?>([" Aarhus ", null, null], o => new { C = o.Customer }.C!.City);
        await AssertOrdersAsync<int?>([8, null, null], o => (int?)new Row { City = o.Customer!.City }.City!.Length);
    }

    [Fact]
    public async Task What_is_made_of_a_column_changes_no_request()
    {
        Assert.Equal(await RequestsAsync(o => new { o.Stage, o.Customer!.City }), await RequestsAsync(o => new { Stage = o.Stage!.Trim(), Length = (int?)o.Customer!.City!.Trim().Length }));
    }

    private static readonly List<int> Counts = [3, 4];

    private static readonly int[] CountsArray = [3, 4];

    private static readonly List<int> Powers = [1, 2, 4, 8, 16];

    private static readonly List<string?> Stages = ["Active", null];

    private static readonly string?[] StagesArray = ["Active", null];

    private static readonly Dictionary<string, string?> Meanings = new() { ["Active"] = "running", ["New"] = null };

    private static List<string>? NoMarks(Order order) => order.Id > 0 ? null : [];

    private static string OrNone(string? text) => text ?? "(none)";

    private static string NumberOrNone(int? number) => number?.ToString(CultureInfo.InvariantCulture) ?? "(none)";

    private static string? NumberOf(int number) => number.ToString(CultureInfo.InvariantCulture);

    private static string Required(string? stage) => stage ?? throw new ArgumentNullException(nameof(stage));

    private static string? Nothing(string? text) => text is null ? null : text;

    /// <summary>Asks for something of each order, and holds it against what is expected.</summary>
    private static async Task AssertOrdersAsync<T>(T[] expected, Expression<Func<Order, T>> selector)
    {
        await using var context = Context(Fake());

        Assert.Equal(expected, await context.Orders.Select(selector).ToListAsync());
    }

    /// <summary>Asks for something of each order of the first shipment, and holds it against what is expected.</summary>
    private static async Task AssertNorthAsync<T>(T[] expected, Expression<Func<Shipment, IEnumerable<T>>> selector)
    {
        await using var context = Context(Fake());

        var found = await context.Shipments.Select(selector).ToListAsync();

        Assert.Equal(expected, found[0]);
        Assert.Empty(found[1]);
    }

    private static async Task<InvalidOperationException> OrdersErrorAsync<T>(Expression<Func<Order, T>> selector)
    {
        await using var context = Context(Fake());

        return await Assert.ThrowsAsync<InvalidOperationException>(() => context.Orders.Select(selector).ToListAsync());
    }

    private static async Task<InvalidOperationException> ShipmentsErrorAsync<T>(Expression<Func<Shipment, T>> selector)
    {
        await using var context = Context(Fake());

        return await Assert.ThrowsAsync<InvalidOperationException>(() => context.Shipments.Select(selector).ToListAsync());
    }

    private static void AssertSays(InvalidOperationException error, int order, params string[] parts)
    {
        Assert.Contains($"for item {order} in List Lists/Orders on Site {Projects.CustomerSiteUrl}", error.Message);
        Assert.All(parts, part => Assert.Contains(part, error.Message));
    }

    private static async Task<List<string>> RequestsAsync<T>(Expression<Func<Order, T>> selector)
    {
        var gateway = Fake();
        await using var context = Context(gateway);
        await context.Orders.Select(selector).ToListAsync();
        return gateway.CamlRequests.Select(request => request.ViewXml).ToList();
    }

    /// <summary>
    /// Order 1 has it all, and is for Contoso in Aarhus. Order 2 has nothing and is for nobody. Order 3 has a stage and nothing else, and is for Fabrikam, of which only
    /// the title is known. Shipment 1 is of all three, and 2 of none.
    /// </summary>
    private static FakeSharePointGateway Fake()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Customers")
            .Column("Title", FieldType.Text).Column("City", FieldType.Text).Column("Rank", FieldType.Number).Column("Since", FieldType.DateTime).Column("Regular", FieldType.Boolean)
            .Row(7, ("Title", "Contoso"), ("City", " Aarhus "), ("Rank", 2d), ("Since", Due), ("Regular", true))
            .Row(8, ("Title", "Fabrikam"), ("City", null), ("Rank", null), ("Since", null), ("Regular", false));
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Orders")
            .Column("Title", FieldType.Text).Column("Stage", FieldType.Text).Column("DueDate", FieldType.DateTime).Column("Count", FieldType.Number)
            .Column("Done", FieldType.Boolean).Column("Marks", FieldType.MultiChoice).Column("Customer", FieldType.Lookup).Column("Payer", FieldType.Lookup)
            .Row(1,
                ("Title", "Desks"), ("Stage", "Active"), ("DueDate", Due), ("Count", 3d), ("Done", true), ("Marks", new List<string> { "a", "b" }),
                ("Customer", Relations.Lookup(7)), ("Payer", Relations.NoLookup()),
                ("Customer_Title", new Projected(7, "Contoso")), ("Customer_City", new Projected(7, " Aarhus ")), ("Customer_Rank", new Projected(7, "2.00000000000000")),
                ("Customer_Since", new Projected(7, "2026-05-04T10:00:00Z")))
            .Row(2, ("Title", "Chairs"), ("Customer", Relations.NoLookup()), ("Payer", Relations.NoLookup()))
            .Row(3,
                ("Title", "Lamps"), ("Stage", "New"), ("Customer", Relations.Lookup(8)), ("Payer", Relations.NoLookup()),
                ("Customer_Title", new Projected(8, "Fabrikam")));
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Shipments")
            .Column("Title", FieldType.Text).Column("Orders", FieldType.Lookup, allowsMultipleValues: true).Column("Main", FieldType.Lookup)
            .Row(1, ("Title", "North"), ("Orders", Catalog.Lookups(1, 2, 3)), ("Main", Relations.NoLookup()))
            .Row(2, ("Title", "South"), ("Orders", Catalog.Lookups()), ("Main", Relations.NoLookup()));
        return gateway;
    }

    private static readonly DateTime Due = new(2026, 5, 4, 10, 0, 0, DateTimeKind.Utc);

    private static SalesContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("Sales", new Uri(Projects.CustomerSiteUrl)).UseGateway(gateway));

    public sealed class Customer
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? City { get; set; }
        public int? Rank { get; set; }
        public DateTime? Since { get; set; }
        public bool Regular { get; set; }
    }

    public sealed class Order
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Stage { get; set; }
        public DateTime? DueDate { get; set; }
        public int? Count { get; set; }
        public bool? Done { get; set; }
        public List<string>? Marks { get; set; }
        public Customer? Customer { get; set; }
        public Customer? Payer { get; set; }

        public string Described() => $"{Id}: {Title}";
    }

    public sealed class Shipment
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public List<Order>? Orders { get; set; }
        public Order? Main { get; set; }
    }

    public sealed class Row
    {
        public int? Length { get; set; }
        public string? City { get; set; }
    }

    public readonly record struct Pieces(int Count)
    {
        public static explicit operator Pieces(int count) => new(count);
    }

    public sealed class Totals
    {
        public long? Long { get; set; }
        public decimal? Decimal { get; set; }
        public double? Double { get; set; }
    }

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Order> Orders { get; set; } = null!;
        public ListSet<Shipment> Shipments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Customer>().ToList("Lists/Customers").InSiteRole("Sales");
            model.Entity<Order>().ToList("Lists/Orders").InSiteRole("Sales").HasOne(o => o.Customer).ViaLookup("Customer").HasOne(o => o.Payer).ViaLookup("Payer");
            model.Entity<Shipment>().ToList("Lists/Shipments").InSiteRole("Sales").HasMany(s => s.Orders).ViaLookup("Orders").HasOne(s => s.Main).ViaLookup("Main");
        }
    }
}

file static class OwnExtensions
{
    public static string OrNoneOfIts(this string? text) => text ?? "(none)";
}
