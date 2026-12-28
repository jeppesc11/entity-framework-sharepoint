using System.Globalization;
using System.Xml.Linq;
using Microsoft.Extensions.Logging;
using SharePoint.Lists.Tests.RandomQueries;
using static SharePoint.Lists.Tests.Engagements;

namespace SharePoint.Lists.Tests;

public sealed class InMemoryJoinTests
{
    [Fact]
    public async Task Including_a_Logical_Relationship_plans_two_steps_on_two_Sites_joined_by_an_In_Memory_Join()
    {
        var (gateway, _, _, _) = Fake();
        await using var context = Context(gateway);

        var plan = await context.Engagements.Include(e => e.Client).ToQueryPlanAsync();

        Assert.Equal(2, plan.Steps.Count);
        var query = plan.Steps[0];
        Assert.Equal(QueryPlanStepKind.Query, query.Kind);
        Assert.Equal("Lists/Engagements", query.List);
        Assert.Equal(new Uri(CustomerSiteUrl), query.Site);
        Assert.Empty(query.ServerJoins);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ClientNumber" /><FieldRef Name="LedgerNumber" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            query.Caml);

        var join = plan.Steps[1];
        Assert.Equal(QueryPlanStepKind.InMemoryJoin, join.Kind);
        Assert.Equal("Lists/Clients", join.List);
        Assert.Equal("Hub", join.SiteRole);
        Assert.Equal(new Uri(HubUrl), join.Site);
        Assert.Equal("Client", join.Navigation);
        Assert.Equal("ClientNumber", join.KeyField);
        Assert.Equal(500, join.ChunkSize);
        Assert.Null(join.Chunks);
        Assert.Equal(
            """<View Scope="Recursive"><Query><Where><In><FieldRef Name="ClientNumber" /><Values><!--at most 500 ClientNumber values per chunk--></Values></In></Where></Query>""" +
            """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="ClientNumber" /><FieldRef Name="Revenue" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            join.Caml);

        var text = plan.ToString();
        Assert.Contains($"In-Memory Join of HubClient for Client from List Lists/Clients on Site {new Uri(HubUrl)} (Hub)", text);
        Assert.Contains("matching Engagement.ClientNumber to ClientNumber, in chunks of at most 500 keys: number of chunks determined at run time", text);

        // Planning an In-Memory Join needs no schema: it sends no request at all.
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task Navigations_are_filled_by_matching_key_values_and_an_unmatched_or_empty_key_yields_null()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-200"), ("LedgerNumber", null))
            .Row(3, ("Title", "E3"), ("ClientNumber", "C-100"), ("LedgerNumber", null))
            .Row(4, ("Title", "E4"), ("ClientNumber", "C-999"), ("LedgerNumber", null))
            .Row(5, ("Title", "E5"), ("ClientNumber", null), ("LedgerNumber", null));
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", 1250.5d))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-200"), ("Revenue", null))
            .Row(90, ("Title", "Not referenced"), ("ClientNumber", "C-300"), ("Revenue", 1d));
        await using var context = Context(gateway);

        var result = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal(["E1", "E2", "E3", "E4", "E5"], result.Select(e => e.Title));
        var contoso = result[0].Client!;
        Assert.Same(contoso, result[2].Client);
        Assert.Equal(70, contoso.Id);
        Assert.Equal("Contoso", contoso.Title);
        Assert.Equal("C-100", contoso.ClientNumber);
        Assert.Equal(1250.5d, contoso.Revenue);
        Assert.Equal(80, result[1].Client!.Id);
        Assert.Null(result[3].Client);
        Assert.Null(result[4].Client);
        Assert.All(result, e => Assert.Null(e.Ledger));

        // One request per Site: the query on the customer Site, then one chunk of the distinct keys on the hub.
        Assert.Equal(2, gateway.CamlRequests.Count());
        var join = gateway.CamlRequests.Last();
        Assert.Equal(new Uri(HubUrl), join.Site);
        Assert.Equal(clients.Id, join.ListId);
        Assert.Equal(["C-100", "C-200", "C-999"], KeysIn(join.ViewXml, "Text"));
    }

    [Fact]
    public async Task A_whole_number_key_matches_the_double_SharePoint_returns_for_a_Number_column()
    {
        var (gateway, engagements, _, ledger) = Fake();
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", null), ("LedgerNumber", 4100d))
            .Row(2, ("Title", "E2"), ("ClientNumber", null), ("LedgerNumber", 4200d));
        ledger
            .Row(5, ("Title", "Sales"), ("LedgerNumber", 4100d))
            .Row(6, ("Title", "Services"), ("LedgerNumber", 4200d));
        await using var context = Context(gateway);

        var result = await context.Engagements.Include(e => e.Ledger).ToListAsync();

        Assert.Equal(["Sales", "Services"], result.Select(e => e.Ledger!.Title));
        Assert.Equal(4100, result[0].Ledger!.LedgerNumber);
        Assert.Equal(["4100", "4200"], KeysIn(gateway.CamlRequests.Last().ViewXml, "Number"));
    }

    /// <summary>A client without a number is not the one of the engagements without one.</summary>
    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("\u200E")]
    public async Task No_request_is_sent_to_the_Referenced_List_when_no_item_holds_a_key(string? empty)
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", empty), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", empty), ("Revenue", null));
        await using var context = Context(gateway);

        var engagement = Assert.Single(await context.Engagements.Include(e => e.Client).ToListAsync());

        Assert.Null(engagement.Client);
        Assert.Single(gateway.CamlRequests);
    }

    [Fact]
    public async Task A_key_held_by_two_items_of_the_Referenced_List_fails_naming_the_List_and_the_items()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", null));
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null))
            .Row(71, ("Title", "Contoso (copy)"), ("ClientNumber", "C-100"), ("Revenue", null));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Engagements.Include(e => e.Client).ToListAsync());

        Assert.Contains("Lists/Clients", error.Message);
        Assert.Contains("items 70 and 71", error.Message);
        Assert.Contains("Engagement.Client", error.Message);
    }

    /// <summary>Two ways to write what a Site in a language takes for one text, as <c>TextKeyTests</c> hold on a tenant.</summary>
    public static TheoryData<string, string, string> OneKeyWrittenInTwoWays
    {
        get
        {
            var data = new TheoryData<string, string, string>();
            foreach (var language in new[] { "English", "Danish" })
            {
                data.Add(language, "c-100", "C-100");
                data.Add(language, "C-100 ", "C-100");
                data.Add(language, "C-100", "C-100  ");
                data.Add(language, "c-100 ", "C-100");
                data.Add(language, "Straße 1", "STRASSE 1");
                data.Add(language, "STRASSE 1", "Straße 1");
                data.Add(language, "Cœur 7", "Coeur 7");
                data.Add(language, "COEUR 7", "Cœur 7");
                data.Add(language, "ﬁn 7", "fin 7");
                data.Add(language, "ĳs 7", "IJS 7");
                data.Add(language, "Σ 7", "ς 7");
                data.Add(language, "K\u00E1 7", "Ka\u0301 7");
                data.Add(language, "Þor 7", "THOR 7");
                data.Add(language, "Thor 7", "þor 7");
                data.Add(language, "C-100\u200E", "C-100"); // Marks and joiners that nobody sees, as they come along from Outlook or Excel.
                data.Add(language, "C-100", "\u202AC-\u2060100\u202C ");
            }

            data.Add("English", "Kærby", "Kaerby");
            data.Add("English", "Kaerby", "KÆRBY");
            data.Add("Danish", "H²O", "H2O");
            data.Add("Danish", "２", "2");
            return data;
        }
    }

    [Theory]
    [MemberData(nameof(OneKeyWrittenInTwoWays))]
    public async Task The_item_that_SharePoint_finds_by_a_text_key_is_the_one_the_navigation_holds(string language, string referencing, string referenced)
    {
        var (gateway, engagements, clients, _) = Fake(language);
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", referencing), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", referenced), ("Revenue", 1250.5d));
        await using var context = Context(gateway);

        var engagement = Assert.Single(await context.Engagements.Where(e => e.Client!.Title == "Contoso").Include(e => e.Client).ToListAsync());
        var before = gateway.CamlRequests.Count();
        var selected = Assert.Single(await context.Engagements.Select(e => new { e.Client!.Title, e.Client.Revenue }).ToListAsync());

        Assert.Equal((referencing, 70, referenced), (engagement.ClientNumber, engagement.Client?.Id, engagement.Client?.ClientNumber));
        Assert.Equal(("Contoso", 1250.5d), (selected.Title, selected.Revenue));
        Assert.Equal(2, gateway.CamlRequests.Count() - before);
    }

    [Theory]
    [MemberData(nameof(OneKeyWrittenInTwoWays))]
    public async Task Both_ways_to_write_a_key_lead_to_the_one_item_of_it_on_one_page_or_on_two(string language, string one, string other)
    {
        var (gateway, engagements, clients, _) = Fake(language);
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", one), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", other), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", other), ("Revenue", null));
        await using var context = Context(gateway);
        var query = context.Engagements.Include(e => e.Client);

        var together = await query.ToListAsync();
        engagements.PageSize = 1;
        var apart = await query.ToListAsync();

        Assert.All([together, apart], result =>
        {
            Assert.Equal([70, 70], result.Select(e => e.Client?.Id));
            Assert.Same(result[0].Client, result[1].Client);
        });
    }

    /// <summary>What nobody would call one key is told apart by SharePoint too, or by some Sites. The library does not decide it: it asks for the one key alone.</summary>
    [Theory]
    [InlineData("Danish", "Kærby", "Kaerby")]
    [InlineData("Danish", "Kaerby", "Kærby")]
    [InlineData("English", "H²O", "H2O")]
    [InlineData("English", "①", "1")]
    [InlineData("Danish", "①", "1")]
    public async Task A_key_that_the_Site_tells_from_the_items_own_leads_to_none(string language, string one, string other)
    {
        var (gateway, engagements, clients, _) = Fake(language);
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", one), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", other), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", other), ("Revenue", null));
        await using var context = Context(gateway);
        var query = context.Engagements.Include(e => e.Client);

        var together = await query.ToListAsync();
        engagements.PageSize = 1;
        var apart = await query.ToListAsync();

        Assert.Equal([null, 70], together.Select(e => e.Client?.Id));
        Assert.Equal([null, 70], apart.Select(e => e.Client?.Id));
    }

    /// <summary>
    /// Characters that count as nothing to SharePoint, so that it finds either by the other, as <c>TextKeyTests</c> hold on a tenant. A reader takes them for two all the same, and so whoever
    /// points at the one is not given the other.
    /// </summary>
    [Theory]
    [InlineData("Mureș", "Mureț")]
    [InlineData("Mureș", "Mure")]
    [InlineData("Mure", "Mures\u0326")]
    [InlineData("STRAẞE", "STRAE")]
    [InlineData("5 ₿", "5")]
    [InlineData("Straße 🔴", "Strasse 🟢")]
    [InlineData("🔴", "🟢")]
    [InlineData("🔴", " ")] // Its number is read as none.
    public async Task Keys_that_SharePoint_finds_for_each_other_but_a_reader_tells_apart_lead_each_to_its_own_item(string one, string other)
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", one), ("LedgerNumber", null));
        clients.Row(71, ("Title", "Fabrikam"), ("ClientNumber", other), ("Revenue", null));
        await using var context = Context(gateway);
        var query = context.Engagements.Include(e => e.Client);

        var ofTheOther = Assert.Single(await query.ToListAsync());
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", one), ("Revenue", null));
        var ofItsOwn = Assert.Single(await query.ToListAsync());

        Assert.Null(ofTheOther.Client);
        Assert.Equal(70, ofItsOwn.Client?.Id);
        Assert.Equal(4, gateway.CamlRequests.Count());
    }

    /// <summary>SharePoint does not say by which key it found an item, so it is asked once more, for as little as can be.</summary>
    [Fact]
    public async Task One_more_request_is_sent_only_for_a_key_that_may_be_another_ones_item()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "Cœur 7"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "Coeur 7"), ("LedgerNumber", null))
            .Row(3, ("Title", "E3"), ("ClientNumber", "C-100"), ("LedgerNumber", null))
            .Row(4, ("Title", "E4"), ("ClientNumber", "C-999"), ("LedgerNumber", null))
            .Row(5, ("Title", "E5"), ("ClientNumber", "Straße 9"), ("LedgerNumber", null))
            .Row(6, ("Title", "E6"), ("ClientNumber", "Strasse 9"), ("LedgerNumber", null))
            .Row(7, ("Title", "E7"), ("ClientNumber", "Kærby"), ("LedgerNumber", null))
            .Row(8, ("Title", "E8"), ("ClientNumber", "Kaerby"), ("LedgerNumber", null));
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "Coeur 7"), ("Revenue", null))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "C-100"), ("Revenue", null))
            .Row(90, ("Title", "Tailspin"), ("ClientNumber", "Kærby"), ("Revenue", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal([70, 70, 80, null, null, null, 90, 90], result.Select(e => e.Client?.Id));
        Assert.Equal(
            [["Cœur 7", "Coeur 7", "C-100", "C-999", "Straße 9", "Strasse 9", "Kærby", "Kaerby"], ["Cœur 7", "Kaerby"]],
            gateway.CamlRequests.Where(r => r.ListId == clients.Id).Select(r => KeysIn(r.ViewXml, "Text")));
    }

    /// <summary>In one request, it could not be told which of two keys found the item.</summary>
    [Fact]
    public async Task Keys_that_may_be_one_are_each_asked_for_alone()
    {
        var (gateway, engagements, clients, _) = Fake("Danish");
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "Kaerby 2"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "Kærby 2"), ("LedgerNumber", null))
            .Row(3, ("Title", "E3"), ("ClientNumber", "Kaerby ²"), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "Kaerby 2"), ("Revenue", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal([70, null, 70], result.Select(e => e.Client?.Id));
        Assert.Equal(4, gateway.CamlRequests.Count());
    }

    /// <summary>The client was found by the key of the first engagement, which has a client of its own, and not by that of the second.</summary>
    [Fact]
    public async Task An_item_is_not_given_to_a_key_that_did_not_find_it()
    {
        var (gateway, engagements, clients, _) = Fake("Danish");
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "Kaerby 2"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "Kærby 2"), ("LedgerNumber", null));
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "Kaerby 2"), ("Revenue", null))
            .Row(71, ("Title", "Fabrikam"), ("ClientNumber", "Kaerby ²"), ("Revenue", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal([70, null], result.Select(e => e.Client?.Id));
    }

    [Theory]
    [InlineData("English", "Kærby", "Kaerby")]
    [InlineData("Danish", "Kærby", "Kaerby")]
    [InlineData("English", "Straße 1", "STRASSE 1")]
    [InlineData("Danish", "Straße 1", "STRASSE 1")]
    public async Task Of_two_items_whose_keys_are_written_otherwise_each_is_that_of_the_key_written_like_its_own(string language, string one, string other)
    {
        var (gateway, engagements, clients, _) = Fake(language);
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", one), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", other), ("LedgerNumber", null));
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", one), ("Revenue", null))
            .Row(71, ("Title", "Fabrikam"), ("ClientNumber", other), ("Revenue", null));
        await using var context = Context(gateway);
        var query = context.Engagements.Include(e => e.Client);

        var together = await query.ToListAsync();
        engagements.PageSize = 1;
        var apart = await query.ToListAsync();

        Assert.Equal([70, 71], together.Select(e => e.Client?.Id));
        Assert.Equal([70, 71], apart.Select(e => e.Client?.Id));
        Assert.Equal(2 + 4, gateway.CamlRequests.Count());
    }

    [Theory]
    [InlineData("C-100", "C-100", "c-100 ")]
    [InlineData("C-100", "C-100", "c-100\u200E")]
    [InlineData("Cœur 7", "Coeur 7", "COEUR 7 ")]
    [InlineData("œﬁ", "oefi", "œfi")]
    public async Task Two_items_that_one_key_leads_to_alike_fail_the_query(string key, string one, string other)
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", key), ("LedgerNumber", null));
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", one), ("Revenue", null))
            .Row(71, ("Title", "Contoso (copy)"), ("ClientNumber", other), ("Revenue", null));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Engagements.Include(e => e.Client).ToListAsync());

        Assert.Contains("items 70 and 71", error.Message);
        Assert.Contains("differ only in case or in spaces at the end are one key", error.Message);
        Assert.DoesNotContain(one, error.ToString());
    }

    /// <summary>Random keys that are written much alike, held against what one key at a time leads to.</summary>
    [Theory]
    [InlineData("English")]
    [InlineData("Danish")]
    public async Task However_keys_are_written_each_leads_where_it_does_alone(string language)
    {
        string[] parts = ["æ", "ae", "AE", "œ", "oe", "2", "²", "ﬁ", "fi", "ß", "ss", "ς", "Σ", "Þ", "th", "ș", "ț", "s\u0326", "🔴", "🟢", "\u200E"];
        var compares = SharePointText.In(language);
        var failed = 0;
        for (var seed = 0; seed < 2000; seed++)
        {
            var random = new Random(seed);
            var (gateway, engagements, clients, _) = Fake(language);
            var few = Enumerable.Range(0, 5).Select(_ => random.Pick(parts)).ToList(); // Of all of them, hardly two keys would be alike.
            var referencing = Enumerable.Range(0, 6).Select(_ => Key()).ToList();
            var referenced = Enumerable.Range(0, random.Next(1, 5)).Select(_ => Key()).ToList();
            referencing.ForEach(key => engagements.Row(engagements.Rows.Count + 1, ("Title", "E"), ("ClientNumber", key), ("LedgerNumber", null)));
            referenced.ForEach(key => clients.Row(clients.Rows.Count + 1, ("Title", "C"), ("ClientNumber", key), ("Revenue", null)));
            engagements.PageSize = random.Next(1, 7);
            clients.PageSize = random.Next(1, 5);
            await using var context = Context(gateway);
            var query = context.Engagements.Include(e => e.Client);

            var expected = referencing.Select(ClientsOf).ToList();
            if (expected.Exists(found => found.Count > 1))
            {
                failed++;
                Assert.Contains("found more than one item with the same key", (await Assert.ThrowsAsync<InvalidOperationException>(() => query.ToListAsync())).Message);
                continue;
            }

            Assert.Equal(expected.Select(found => found.Cast<int?>().SingleOrDefault()), (await query.ToListAsync()).Select(e => e.Client?.Id));

            string Key() => random.Pick(few) + random.Pick(few) + (random.Next(4) == 0 ? " " : "");

            List<int> ClientsOf(string key)
            {
                var ids = Written(key) == "" ? [] : Enumerable.Range(1, referenced.Count).ToList();
                var alike = ids.FindAll(id => string.Equals(Written(referenced[id - 1]), Written(key), StringComparison.OrdinalIgnoreCase));
                return alike.Count > 0 ? alike : ids.FindAll(id => compares.Equals(Told(referenced[id - 1]), Told(key)));
            }
        }

        static string Written(string key) => key.Replace("\u200E", "").TrimEnd();

        // What SharePoint would find if it told apart what a reader does.
        static string Told(string key) => key.Replace("ș", "<1>").Replace("s\u0326", "<1>").Replace("ț", "<2>").Replace("🔴", "<3>").Replace("🟢", "<4>");

        Assert.InRange(failed, 1, 1000);
    }

    /// <summary>Nobody knows all that SharePoint takes for one text. Of ø and oe, it has been tried that it does not.</summary>
    [Fact]
    public async Task An_item_that_SharePoint_finds_though_it_fits_none_of_the_keys_asked_for_fails_the_query_naming_it_but_not_its_key()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "Bølge 7"), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "Boelge 7"), ("Revenue", null));
        clients.AreOneText = (one, other) => one.Replace("ø", "oe") == other.Replace("ø", "oe");
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Engagements.Include(e => e.Client).ToListAsync());

        Assert.Contains("Logical Relationship 'Engagement.Client'", error.Message);
        Assert.Contains($"item 70 of List Lists/Clients on Site {new Uri(HubUrl)}", error.Message);
        Assert.Contains("'ClientNumber'", error.Message);
        Assert.DoesNotContain("lge 7", error.ToString());
    }

    [Fact]
    public async Task Text_keys_that_differ_only_in_case_are_one_key_as_SharePoint_compares_text()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "c-100"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-100"), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Same(result[0].Client, result[1].Client);
        Assert.Equal(70, result[0].Client!.Id);
        Assert.Equal(["c-100"], KeysIn(gateway.CamlRequests.Last().ViewXml, "Text"));

        clients.Row(71, ("Title", "Contoso (lower case)"), ("ClientNumber", "c-100"), ("Revenue", null));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Engagements.Include(e => e.Client).ToListAsync());
        Assert.Contains("items 70 and 71", error.Message);
    }

    /// <summary>
    /// Sites in all ten languages that were tried disregard spaces at the end. Should one in another language not, an engagement whose key is
    /// written just like the client's must not lose it because another one writes it differently.
    /// </summary>
    [Fact]
    public async Task Each_way_a_key_is_written_is_asked_for_in_case_SharePoint_tells_them_apart()
    {
        var (gateway, engagements, clients, _) = Fake();
        clients.AreOneText = StringComparer.OrdinalIgnoreCase.Equals;
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "C-100 "), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "C-100"), ("LedgerNumber", null));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null));
        await using var context = Context(gateway);
        var query = context.Engagements.Include(e => e.Client);

        var ofOne = await query.ToListAsync();
        clients.Row(71, ("Title", "Fabrikam"), ("ClientNumber", "C-100 "), ("Revenue", null));
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => query.ToListAsync());
        engagements.PageSize = 1;
        var ofTwo = await query.ToListAsync();

        Assert.Equal([70, 70], ofOne.Select(e => e.Client?.Id));
        Assert.Contains("items 70 and 71", error.Message);
        Assert.Equal([71, 70], ofTwo.Select(e => e.Client?.Id));
    }

    [Fact]
    public async Task Text_keys_that_SharePoint_tells_apart_are_two()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements
            .Row(1, ("Title", "E1"), ("ClientNumber", "Ål"), ("LedgerNumber", null))
            .Row(2, ("Title", "E2"), ("ClientNumber", "Aal"), ("LedgerNumber", null));
        clients
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "ål"), ("Revenue", null))
            .Row(80, ("Title", "Fabrikam"), ("ClientNumber", "aal"), ("Revenue", null));
        await using var context = Context(gateway);

        var result = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.Equal([70, 80], result.Select(e => e.Client?.Id));
    }

    [Fact]
    public async Task Twelve_hundred_keys_are_fetched_in_three_chunks_of_at_most_500_and_the_logged_plan_reports_three_chunks()
    {
        var (gateway, engagements, clients, _) = Fake();
        for (var id = 1; id <= 1200; id++)
        {
            engagements.Row(id, ("Title", $"E{id}"), ("ClientNumber", $"C-{id}"), ("LedgerNumber", null));
            clients.Row(id + 10_000, ("Title", $"Client {id}"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = Context(gateway, new ListContextOptions().UseLoggerFactory(loggerFactory));

        var result = await context.Engagements.Include(e => e.Client).ToListAsync();

        Assert.All(result, e => Assert.Equal(e.Id + 10_000, e.Client!.Id));
        var chunks = gateway.CamlRequests.Where(r => r.ListId == clients.Id).Select(r => KeysIn(r.ViewXml, "Text")).ToList();
        Assert.Equal(3, chunks.Count);
        Assert.All(chunks, chunk => Assert.InRange(chunk.Count, 1, 500));
        Assert.Equal(1200, chunks.SelectMany(c => c).Distinct().Count());

        var logged = log.QueryPlan;
        Assert.Contains($"1. Query List Lists/Engagements (Engagement) on Site {new Uri(CustomerSiteUrl)} (CustomerSite)", logged);
        Assert.Contains($"2. In-Memory Join of HubClient for Client from List Lists/Clients on Site {new Uri(HubUrl)} (Hub)", logged);
        Assert.Contains("in chunks of at most 500 keys: 3 chunks", logged);
    }

    [Fact]
    public async Task While_streaming_each_page_is_joined_before_it_is_yielded_and_a_key_is_fetched_once()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements.PageSize = 2;
        foreach (var (id, client) in new[] { (1, "C-7"), (2, "C-8"), (3, "C-7"), (4, "C-8"), (5, "C-9") })
        {
            engagements.Row(id, ("Title", $"E{id}"), ("ClientNumber", client), ("LedgerNumber", null));
        }

        foreach (var id in new[] { 7, 8, 9 })
        {
            clients.Row(id, ("Title", $"Client {id}"), ("ClientNumber", $"C-{id}"), ("Revenue", null));
        }

        await using var context = Context(gateway);

        var result = new List<Engagement>();
        await foreach (var engagement in context.Engagements.Include(e => e.Client).AsAsyncEnumerable())
        {
            Assert.Equal(engagement.ClientNumber, engagement.Client!.ClientNumber);
            result.Add(engagement);
        }

        Assert.Same(result[0].Client, result[2].Client);
        Assert.Same(result[1].Client, result[3].Client);
        Assert.Equal(
            [["C-7", "C-8"], ["C-9"]],
            gateway.CamlRequests.Where(r => r.ListId == clients.Id).Select(r => KeysIn(r.ViewXml, "Text")));
    }

    [Fact]
    public async Task The_In_Memory_Join_step_carries_the_incremental_results_flag_and_its_threshold_failure_names_its_List()
    {
        var (gateway, engagements, clients, _) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", null));
        clients.FailsOverThreshold = request => !request.AllowIncrementalResults;
        await using var context = Context(gateway);

        var plan = await context.Engagements.Include(e => e.Client).ToQueryPlanAsync();
        var error = await Assert.ThrowsAsync<ListViewThresholdException>(
            () => context.Engagements.WithoutIncrementalResults().Include(e => e.Client).ToListAsync());

        Assert.All(plan.Steps, step => Assert.True(step.AllowIncrementalResults));
        Assert.Equal("Lists/Clients", error.List);
    }

    [Fact]
    public async Task Two_Logical_Relationships_are_included_together_as_two_In_Memory_Joins()
    {
        var (gateway, engagements, clients, ledger) = Fake();
        engagements.Row(1, ("Title", "E1"), ("ClientNumber", "C-100"), ("LedgerNumber", 4100d));
        clients.Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null));
        ledger.Row(5, ("Title", "Sales"), ("LedgerNumber", 4100d));
        await using var context = Context(gateway);
        var query = context.Engagements.Include(e => e.Client).Include(e => e.Ledger);

        var plan = await query.ToQueryPlanAsync();
        var engagement = Assert.Single(await query.ToListAsync());

        Assert.Equal(
            [QueryPlanStepKind.Query, QueryPlanStepKind.InMemoryJoin, QueryPlanStepKind.InMemoryJoin],
            plan.Steps.Select(s => s.Kind));
        Assert.Equal(["Client", "Ledger"], plan.Steps.Skip(1).Select(s => s.Navigation));
        Assert.Equal("Contoso", engagement.Client!.Title);
        Assert.Equal("Sales", engagement.Ledger!.Title);
    }

    [Fact]
    public async Task A_Lookup_Relationship_with_a_follow_up_fetch_and_a_Logical_Relationship_are_included_together()
    {
        var (gateway, orders, accounts) = Accounts.Fake();
        orders.Column("ClientNumber", PnP.Core.Model.SharePoint.FieldType.Text);
        var clients = gateway.AddList(HubUrl, "Lists/Clients")
            .Column("Title", PnP.Core.Model.SharePoint.FieldType.Text)
            .Column("ClientNumber", PnP.Core.Model.SharePoint.FieldType.Text)
            .Column("Revenue", PnP.Core.Model.SharePoint.FieldType.Number)
            .Row(70, ("Title", "Contoso"), ("ClientNumber", "C-100"), ("Revenue", null));
        orders.Row(1, ("Title", "O1"), ("OrderAccount", Relations.Lookup(7)), ("Account_Title", new Projected(7, "A7")), ("ClientNumber", "C-100"));
        accounts.Row(7, ("Notes", "Notes 7"), ("Revenue", null), ("Since", null), ("Tier", "Gold"), ("AccountRegion", Relations.NoLookup()));
        var log = new RecordingLoggerProvider();
        using var loggerFactory = LoggerFactory.Create(logging => logging.AddProvider(log).SetMinimumLevel(LogLevel.Debug));
        await using var context = new MixedOrdersContext(new ListContextOptions()
            .BindSiteRole("Hub", new Uri(HubUrl))
            .BindSiteRole("CustomerSite", new Uri(Accounts.CustomerSiteUrl))
            .UseGateway(gateway)
            .UseLoggerFactory(loggerFactory));
        var query = context.Orders.Include(o => o.Account).Include(o => o.Client);

        var plan = await query.ToQueryPlanAsync();
        var order = Assert.Single(await query.ToListAsync());

        Assert.Equal(
            [QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch, QueryPlanStepKind.InMemoryJoin],
            plan.Steps.Select(s => s.Kind));
        Assert.Equal(["Account"], plan.Steps[0].ServerJoins);
        Assert.Equal("A7", order.Account!.Title);
        Assert.Equal("Notes 7", order.Account.Notes);
        Assert.Equal("Contoso", order.Client!.Title);
        Assert.Equal([accounts.Id, clients.Id], gateway.CamlRequests.Skip(1).Select(r => r.ListId));

        var logged = log.QueryPlan;
        Assert.Contains("2. Follow-up fetch of Account for Account", logged);
        Assert.Contains("3. In-Memory Join of HubClient for Client", logged);
        Assert.Equal(2, logged.Split("in chunks of at most 500 keys: 1 chunk").Length - 1);
    }

    [Fact]
    public async Task Validating_a_model_with_Logical_Relationships_checks_the_key_columns_on_each_Site()
    {
        var (gateway, _, clients, _) = Fake();
        await using var context = Context(gateway);

        await context.ValidateModelAsync();

        clients.Columns.RemoveAll(c => c.InternalName == "ClientNumber");
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());
        Assert.Contains($"List Lists/Clients on Site {new Uri(HubUrl)} has no column 'ClientNumber' for property 'HubClient.ClientNumber'", error.Message);
    }

    [Fact]
    public void A_Logical_Relationship_whose_referencing_key_property_does_not_exist_fails_at_model_build()
    {
        var gateway = new FakeSharePointGateway();

        var error = Assert.Throws<InvalidOperationException>(() => new MissingReferencingKeyContext(Options(gateway)));

        Assert.Contains("Engagement.Client", error.Message);
        Assert.Contains("'Engagement.ClientNo'", error.Message);
        Assert.Contains("referencing key", error.Message);
        Assert.Contains("Lists/Engagements", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public void A_Logical_Relationship_whose_referenced_key_property_is_not_mapped_to_a_column_fails_at_model_build()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new IgnoredReferencedKeyContext(Options(new FakeSharePointGateway())));

        Assert.Contains("Engagement.Client", error.Message);
        Assert.Contains("'HubClient.ClientNumber'", error.Message);
        Assert.Contains("referenced key", error.Message);
        Assert.Contains("Lists/Clients", error.Message);
    }

    [Fact]
    public void A_Logical_Relationship_whose_keys_differ_in_type_fails_at_model_build()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new MismatchedKeysContext(Options(new FakeSharePointGateway())));

        Assert.Contains("Engagement.Ledger", error.Message);
        Assert.Contains("'Engagement.ClientNumber' of type String", error.Message);
        Assert.Contains("'LedgerAccount.LedgerNumber' of type Int32", error.Message);
    }

    [Fact]
    public async Task A_Logical_Relationship_may_key_on_the_referenced_item_id_and_its_key_property_stays_an_ordinary_column()
    {
        var gateway = new FakeSharePointGateway();
        var clients = gateway.AddList(HubUrl, "Lists/Clients")
            .Column("Title", PnP.Core.Model.SharePoint.FieldType.Text)
            .Row(70, ("Title", "Contoso"));
        gateway.AddList(CustomerSiteUrl, "Lists/Contracts")
            .Column("ClientId", PnP.Core.Model.SharePoint.FieldType.Number)
            .Row(1, ("ClientId", 70d))
            .Row(2, ("ClientId", 71d));
        await using var context = new ContractsContext(Options(gateway));

        var plan = await context.Contracts.Include(c => c.Client).ToQueryPlanAsync();
        var result = await context.Contracts.Include(c => c.Client).ToListAsync();

        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="ClientId" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            plan.Steps[0].Caml);
        Assert.Equal("ID", plan.Steps[1].KeyField);
        Assert.Equal([70, 71], result.Select(c => c.ClientId));
        Assert.Equal("Contoso", result[0].Client!.Title);
        Assert.Null(result[1].Client);
        Assert.Equal(["70", "71"], KeysIn(gateway.CamlRequests.Last(r => r.ListId == clients.Id).ViewXml, "Counter"));
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions()
            .BindSiteRole("Hub", new Uri(HubUrl))
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway);

    public sealed class Contract
    {
        public int Id { get; set; }
        public int ClientId { get; set; }
        public HubClient? Client { get; set; }
    }

    public sealed class MixedOrder
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? AccountId { get; set; }
        public Account? Account { get; set; }
        public string? ClientNumber { get; set; }
        public HubClient? Client { get; set; }
    }

    private sealed class MixedOrdersContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<MixedOrder> Orders { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<HubClient>().ToList("Lists/Clients").InSiteRole("Hub");
            model.Entity<SalesRegion>().ToList("Lists/Regions").InSiteRole("CustomerSite");
            model.Entity<Account>().ToList("Lists/Accounts").InSiteRole("CustomerSite")
                .HasOne(a => a.Region).ViaLookup("AccountRegion");
            model.Entity<MixedOrder>().ToList("Lists/Orders").InSiteRole("CustomerSite")
                .HasOne(o => o.Account).ViaLookup("OrderAccount")
                .HasOne(o => o.Client).ViaKey(o => o.ClientNumber, c => c.ClientNumber);
        }
    }

    private sealed class ContractsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Contract> Contracts { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<HubClient>().ToList("Lists/Clients").InSiteRole("Hub").Ignore(c => c.ClientNumber).Ignore(c => c.Revenue);
            model.Entity<Contract>().ToList("Lists/Contracts").InSiteRole("CustomerSite")
                .HasOne(c => c.Client).ViaKey(c => c.ClientId, c => c.Id);
        }
    }

    private sealed class MissingReferencingKeyContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Engagement> Engagements { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<HubClient>().ToList("Lists/Clients").InSiteRole("Hub");
            model.Entity<Engagement>().ToList("Lists/Engagements").InSiteRole("CustomerSite")
                .Ignore(e => e.Ledger)
                .HasOne(e => e.Client).ViaKey("ClientNo", nameof(HubClient.ClientNumber));
        }
    }

    private sealed class IgnoredReferencedKeyContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Engagement> Engagements { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<HubClient>().ToList("Lists/Clients").InSiteRole("Hub").Ignore(c => c.ClientNumber);
            model.Entity<Engagement>().ToList("Lists/Engagements").InSiteRole("CustomerSite")
                .Ignore(e => e.Ledger)
                .HasOne(e => e.Client).ViaKey(e => e.ClientNumber, c => c.ClientNumber);
        }
    }

    private sealed class MismatchedKeysContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Engagement> Engagements { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<LedgerAccount>().ToList("Lists/LedgerAccounts").InSiteRole("Hub");
            model.Entity<Engagement>().ToList("Lists/Engagements").InSiteRole("CustomerSite")
                .Ignore(e => e.Client)
                .HasOne(e => e.Ledger).ViaKey(e => e.ClientNumber, l => l.LedgerNumber);
        }
    }

    /// <summary>The keys a keyed request's <c>In</c> asks for, with the CAML type they are sent as.</summary>
    private static List<string> KeysIn(string caml, string type) =>
        XElement.Parse(caml).Descendants("In").Single().Element("Values")!.Elements("Value")
            .Select(v =>
            {
                Assert.Equal(type, v.Attribute("Type")!.Value);
                return v.Value;
            })
            .ToList();
}
