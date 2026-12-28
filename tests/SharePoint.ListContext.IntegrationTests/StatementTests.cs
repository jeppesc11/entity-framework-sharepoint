using System.Linq.Expressions;
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>An item of ItStatements, with a calculated column, multiple lines that allow formatting, a person, and lookups.</summary>
public sealed class ItStatement
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? Notes { get; set; }
    public string? Remark { get; set; }
    public double? Amount { get; set; }
    public double? Doubled { get; set; }

    /// <summary>A calculated text, of no characters where the remark is empty.</summary>
    public string? Echo { get; set; }
    public int? Owner { get; set; }
    public int? EngagementId { get; set; }
    public ItTypedEngagement? Engagement { get; set; }
    public IReadOnlyList<int>? EngagementsIds { get; set; }
    public IReadOnlyList<ItTypedEngagement>? Engagements { get; set; }
}

/// <summary>The same with its person and its lookup as what they show.</summary>
public sealed class ItShownStatement
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IFieldUserValue? Owner { get; set; }
    public IFieldLookupValue? Engagement { get; set; }
}

/// <summary>The same with its number as a whole one.</summary>
public sealed class ItCountedStatement
{
    public int Id { get; set; }
    public long? Amount { get; set; }
}

public sealed class ItStatementsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItStatement> Statements { get; set; } = null!;
    public ListSet<ItShownStatement> Shown { get; set; } = null!;
    public ListSet<ItCountedStatement> Counted { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTypedEngagement>().ToList("Lists/ItEngagements").InSiteRole("CustomerSite");
        model.Entity<ItShownStatement>().ToList("Lists/ItStatements").InSiteRole("CustomerSite");
        model.Entity<ItCountedStatement>().ToList("Lists/ItStatements").InSiteRole("CustomerSite");
        model.Entity<ItStatement>()
            .ToList("Lists/ItStatements")
            .InSiteRole("CustomerSite")
            .HasOne(s => s.Engagement).ViaLookup("Engagement", s => s.EngagementId)
            .HasMany(s => s.Engagements).ViaLookup("Engagements", s => s.EngagementsIds);
    }
}

/// <summary>What the guides say of SharePoint that neither their samples nor another test shows, on a List of its own on customer Site 1.</summary>
[Collection(CrossSitesCollection.Name)]
public sealed class StatementTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private const int NoItem = 999_999;

    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItStatementsContext>());

    /// <summary>Makes the List for the first of the tests.</summary>
    public async Task InitializeAsync()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        if (await site.Web.Lists.GetByTitleAsync("ItStatements") is not null)
        {
            return;
        }

        var engagements = (await site.Web.Lists.GetByTitleAsync("ItEngagements", l => l.Id)).Id;
        var list = await site.Web.Lists.AddAsync("ItStatements", ListTemplateType.GenericList);
        await list.Fields.AddMultilineTextAsync("Notes", new FieldMultilineTextOptions { RichText = true });
        await list.Fields.AddTextAsync("Remark", new FieldTextOptions());
        await list.Fields.AddNumberAsync("Amount", new FieldNumberOptions());
        await list.Fields.AddCalculatedAsync("Doubled", new FieldCalculatedOptions { Formula = "=[Amount]*2", OutputType = FieldType.Number });
        await list.Fields.AddCalculatedAsync("Echo", new FieldCalculatedOptions { Formula = "=IF(ISBLANK([Remark]),\"\",[Remark])", OutputType = FieldType.Text });
        await list.Fields.AddUserAsync("Owner", new FieldUserOptions());
        await list.Fields.AddLookupAsync("Engagement", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
        await list.Fields.AddLookupMultiAsync("Engagements", new FieldLookupOptions { LookupListId = engagements, LookupFieldName = "Title" });
    }

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task A_calculated_column_is_read_filtered_and_ordered_by_and_never_written()
    {
        await using var context = Context();
        await context.ValidateModelAsync();
        await AddAsync(context, new[] { 1d, 3, 2 }.Select(amount => new ItStatement { Title = $"calculated {amount}", Amount = amount, Doubled = 100 }));

        var found = await context.Statements.Where(s => s.Doubled > 2 && s.Title!.StartsWith("calculated")).OrderByDescending(s => s.Doubled).ToListAsync();
        Assert.Equal([6d, 4], found.Select(s => s.Doubled));

        found[0].Amount = 5;
        context.Statements.Update(found[0]);
        await context.SaveChangesAsync();
        Assert.Equal(10, (await context.Statements.FindAsync(found[0].Id))!.Doubled);
    }

    /// <summary>As Excel does.</summary>
    [TenantFact]
    public async Task A_formula_takes_an_empty_column_for_0()
    {
        await using var context = Context();
        await AddAsync(context, [new ItStatement { Title = "no amount" }]);

        var statements = context.Statements.Where(s => s.Title == "no amount");

        Assert.Equal(0, (await statements.SingleAsync()).Doubled);
        Assert.True(await statements.Where(s => s.Doubled == 0).AnyAsync());
    }

    [TenantFact]
    public async Task A_text_that_was_never_filled_or_was_emptied_is_found_as_it_is_read()
    {
        await using var context = Context();
        var (emptied, noCharacters) = (new ItStatement { Title = "remark emptied", Remark = "some" }, new ItStatement { Title = "remark of no characters", Remark = "some" });
        await AddAsync(context, [new ItStatement { Title = "remark never filled" }, new ItStatement { Title = "remark filled", Remark = "some" }, emptied, noCharacters]);
        (emptied.Remark, noCharacters.Remark) = (null, "");
        context.Statements.UpdateRange([emptied, noCharacters]);
        await context.SaveChangesAsync();

        var remarks = context.Statements.Where(s => s.Title!.StartsWith("remark"));
        var all = await remarks.ToListAsync();
        foreach (var statement in all)
        {
            output.WriteLine($"{statement.Title}: {(statement.Remark is { } remark ? $"'{remark}'" : "null")}");
        }

        Assert.Equal(4, all.Count);
        await FindsAsReadAsync(s => s.Remark == "");
        await FindsAsReadAsync(s => s.Remark != "");
        await FindsAsReadAsync(s => s.Remark == null);
        await FindsAsReadAsync(s => s.Remark == null || s.Remark == "");
        await FindsAsReadAsync(s => s.Remark != null && s.Remark != "");
        await FindsAsReadAsync(s => string.IsNullOrEmpty(s.Remark));
        await FindsAsReadAsync(s => !string.IsNullOrEmpty(s.Remark));
        await FindsAsReadAsync(s => s.Remark != null && s.Remark.Contains(""));
        await FindsAsReadAsync(s => s.Remark != null && s.Remark.StartsWith(""));
        Assert.Equal(["remark filled"], (await remarks.Where(s => s.Remark!.Contains("")).ToListAsync()).Select(s => s.Title));

        // Each title has a space in it.
        Assert.Equal(all.Count, (await remarks.Where(s => s.Title!.Contains(" ")).ToListAsync()).Count);

        // The library reads a calculated text of no characters as null, as SharePoint finds it.
        Assert.Equal(all.Select(s => s.Remark), all.Select(s => s.Echo));
        await FindsAsReadAsync(s => s.Echo == "");
        await FindsAsReadAsync(s => s.Echo != "");
        await FindsAsReadAsync(s => s.Echo == null);
        await FindsAsReadAsync(s => s.Echo != null);
        await FindsAsReadAsync(s => s.Echo == null || s.Echo == "");
        await FindsAsReadAsync(s => s.Echo != "some");
        await FindsAsReadAsync(s => new[] { "", "some" }.Contains(s.Echo));

        async Task FindsAsReadAsync(Expression<Func<ItStatement, bool>> condition) =>
            Assert.Equal(all.Where(condition.Compile()).Select(s => s.Title).Order(), (await remarks.Where(condition).ToListAsync()).Select(s => s.Title).Order());
    }

    [TenantFact]
    public async Task A_text_with_white_space_in_it_is_found_as_it_is_read()
    {
        await using var context = Context();
        string[] remarks = ["a\r\nb", "a\nb", "a\rb", "x y", " x", "xy", "  ", "\t"];
        await AddAsync(context, remarks.Select((remark, i) => new ItStatement { Title = $"white space {i}", Remark = remark }));

        var some = context.Statements.Where(s => s.Title!.StartsWith("white space"));
        var all = await some.ToListAsync();
        Assert.Equal([.. remarks[..^2], null, null], all.OrderBy(s => s.Title, StringComparer.Ordinal).Select(s => s.Remark));
        foreach (var text in new[] { "a\r\nb", "a\nb", "a\rb", " ", "\n", " x" })
        {
            await FindsAsReadAsync(s => s.Remark != null && s.Remark.Contains(text));
            await FindsAsReadAsync(s => s.Remark != null && s.Remark.StartsWith(text));
        }

        foreach (var text in new[] { "a\r\nb", "a\nb", "a\rb", " ", "\t" })
        {
            await FindsAsReadAsync(s => s.Remark == text);
            await FindsAsReadAsync(s => s.Remark != text);
            await FindsAsReadAsync(s => new[] { text, "xy" }.Contains(s.Remark));
        }

        async Task FindsAsReadAsync(Expression<Func<ItStatement, bool>> condition) =>
            Assert.Equal(all.Where(condition.Compile()).Select(s => s.Title).Order(), (await some.Where(condition).ToListAsync()).Select(s => s.Title).Order());
    }

    [TenantFact]
    public async Task Text_loses_what_follows_a_sharp_bracket_where_formatting_is_allowed_unless_it_is_encoded()
    {
        const string text = "less <than nothing";
        await using var context = Context();
        var (plain, encoded) = (new ItStatement { Title = "plain", Notes = text }, new ItStatement { Title = "encoded", Notes = WebUtility.HtmlEncode(text) });
        await AddAsync(context, [plain, encoded]);

        Assert.DoesNotContain("nothing", (await context.Statements.FindAsync(plain.Id))!.Notes);
        Assert.Contains(text, WebUtility.HtmlDecode((await context.Statements.FindAsync(encoded.Id))!.Notes));
    }

    [TenantFact]
    public async Task A_number_keeps_about_15_digits()
    {
        await using var context = Context();
        var (whole, fraction) = (new ItStatement { Title = "long number", Amount = 370734000012345675 }, new ItStatement { Title = "long fraction", Amount = 123456789012345.678 });
        await AddAsync(context, [whole, fraction]);

        await using var reader = Context();
        Assert.Equal(370734000012346000, (await reader.Statements.FindAsync(whole.Id))!.Amount);
        Assert.Equal(123456789012346, (await reader.Statements.FindAsync(fraction.Id))!.Amount);
    }

    [TenantFact]
    public async Task A_long_whole_number_is_found_by_what_was_read_of_it_and_can_be_saved_again()
    {
        await using var context = Context();
        var added = new ItStatement { Title = "long number in a long", Amount = 370734000012345675 };
        await AddAsync(context, [added]);

        await using var reader = Context();
        var read = (await reader.Counted.FindAsync(added.Id))!;
        Assert.Equal(370734000012346000, read.Amount);
        Assert.Contains(await reader.Counted.Where(s => s.Amount == read.Amount).ToListAsync(), s => s.Id == added.Id);
        reader.Counted.Update(read);
        Assert.Equal(1, await reader.SaveChangesAsync());
    }

    [TenantFact]
    public async Task Nobody_checks_that_an_item_or_a_person_with_the_id_exists()
    {
        await using var context = Context();
        var item = new ItStatement { Title = "nobody", Owner = NoItem, EngagementId = NoItem, EngagementsIds = [1, NoItem] };
        await AddAsync(context, [item]);

        var read = await context.Statements.Include(s => s.Engagement).Include(s => s.Engagements).SingleAsync(s => s.Id == item.Id);
        Assert.Equal((NoItem, NoItem, null), (read.Owner, read.EngagementId, read.Engagement));
        Assert.Equal([1], read.EngagementsIds);
    }

    [TenantTheory]
    [InlineData("STRASSE 1", "Straße 1", "strasse 1")]
    [InlineData("straße 1", "Straße 1", "strasse 1")]
    [InlineData("æBLE", "Æble", "aeble")]
    [InlineData("chairs", "Chairs", "chairs")]
    [InlineData("Chairs   ", "Chairs", "chairs")]
    [InlineData("ål", "Ål")]
    public async Task Text_is_compared_without_regard_to_case_spaces_at_the_end_and_some_letters(string title, params string[] found)
    {
        await using var context = Context();
        if (!await context.Statements.AnyAsync(s => s.Notes!.Contains("compared")))
        {
            await AddAsync(context, new[] { "Straße 1", "strasse 1", "Æble", "aeble", "Chairs", "chairs  ", "Ål", "Aal" }.Select(t => new ItStatement { Title = t, Notes = "compared" }));
        }

        Assert.Equal(
            found.Order(StringComparer.Ordinal),
            (await context.Statements.Where(s => s.Title == title && s.Notes!.Contains("compared")).ToListAsync()).Select(s => s.Title!.TrimEnd()).Order(StringComparer.Ordinal));
    }

    [TenantFact]
    public async Task People_and_lookups_held_as_values_are_ordered_by_what_they_show()
    {
        // The engagements are called Contoso audit, Fabrikam setup, Orphan and No client, in the order of their ids.
        await using var context = Context();
        await AddAsync(context, new[] { 3, 4, 1, 2 }.Select((engagement, i) => new ItStatement { Title = "shown", EngagementId = engagement, Owner = sites.Customer1People[i % 2] }));

        var byLookup = await context.Shown.Where(s => s.Title == "shown").OrderBy(s => s.Engagement).ToListAsync();
        Assert.Equal(["Contoso audit", "Fabrikam setup", "No client", "Orphan"], byLookup.Select(s => s.Engagement!.LookupValue));

        var people = (await context.Shown.Where(s => s.Title == "shown").OrderBy(s => s.Owner).ToListAsync()).Select(s => s.Owner!.LookupValue).ToList();
        Assert.Equal(2, people.Distinct().Count());
        Assert.Equal(people.Order(StringComparer.InvariantCultureIgnoreCase), people);
    }

    [TenantFact]
    public async Task A_query_takes_150_texts_that_a_title_is_not_and_the_library_says_what_to_write_instead_of_more()
    {
        await using var context = Context();
        await AddAsync(context, [new ItStatement { Title = "with conditions" }]);

        // Each is two conditions, since an item without a title is found too.
        Assert.NotEmpty(await WithoutAsync(250));
        Assert.Contains("has 502 conditions", (await Assert.ThrowsAsync<NotSupportedException>(() => WithoutAsync(251))).Message);

        Task<List<ItStatement>> WithoutAsync(int count) =>
            Enumerable.Range(1, count).Select(number => $"No {number}").Aggregate((IListQueryable<ItStatement>)context.Statements, (query, title) => query.Where(s => s.Title != title)).ToListAsync();
    }

    /// <summary>
    /// 500 conditions of every kind that the library joins itself, which it nests in halves (<c>CamlWhere.NotTooDeep</c>): however they are asked for, the item is found
    /// that meets them.
    /// </summary>
    [TenantFact]
    public async Task SharePoint_takes_500_conditions_in_every_way_that_a_filter_asks_for_them()
    {
        await using var context = Context();
        var item = new ItStatement { Title = "of 500 conditions", Remark = "last", Amount = 500 };
        await AddAsync(context, [item]);
        var numbers = Enumerable.Range(1, 499).ToList();
        var (ids, texts, few) = (numbers.Select(number => NoItem + number).ToList(), numbers.Select(number => $"No {number}").ToList(), numbers.Take(249).Select(number => $"No {number}").ToList());
        var one = context.Statements.Where(s => s.Id == item.Id);

        await FindsAsync("a chain of Wheres", ids.Aggregate(one, (query, id) => query.Where(s => s.Id != id)));
        await FindsAsync("none of some ids", one.Where(s => !ids.Contains(s.Id)));
        await FindsAsync("none of some texts", one.Where(s => !few.Contains(s.Remark!)));
        await FindsAsync("All", one.Where(s => ids.All(id => s.EngagementId != id)));

        // Of these SharePoint takes some 308, however they are joined.
        var fewIds = ids.Take(300).ToList();
        await FindsAsync("none of some ids of a lookup with several values", one.Where(s => !s.EngagementsIds!.Any(id => fewIds.Contains(id))));
        var refused = await Assert.ThrowsAsync<NotSupportedException>(() => one.Where(s => !s.EngagementsIds!.Any(id => ids.Contains(id))).ToListAsync());
        Assert.Contains("SharePoint takes some 300 conditions on ids of such a column in one query", refused.Message);
        await FindsAsync("Any", one.Where(s => texts.Skip(1).Append("last").Any(text => s.Remark!.Contains(text))));
        await FindsAsync("beside 1,500 values", one.Where(s => !ids.Skip(3).Contains(s.Id)).Where(s => Enumerable.Range(501, 1499).Select(number => $"No {number}").Append("last").Contains(s.Remark)));

        async Task FindsAsync(string how, IListQueryable<ItStatement> query)
        {
            var error = await Record.ExceptionAsync(async () => Assert.Equal([item.Id], (await query.ToListAsync()).Select(s => s.Id)));
            Assert.True(error is null, $"{how}: {error}");
        }
    }

    /// <summary>Without an order they go in several requests, of 1,500 each. In an order SharePoint refuses them.</summary>
    [TenantFact]
    public async Task More_values_than_SharePoint_takes_in_one_query_are_found_without_an_order_and_refused_with_one()
    {
        await using var context = Context();
        var item = new ItStatement { Title = "of 2,200 values", Remark = "among many", Amount = 2200, EngagementId = 1 };
        await AddAsync(context, [item]);
        var one = context.Statements.Where(s => s.Title == item.Title);
        List<int> numbers = [.. Enumerable.Range(1, 2200)], ids = [1, .. numbers.Select(number => NoItem + number)];
        List<string> texts = [item.Remark, .. numbers.Select(number => $"No {number}"), item.Remark.ToUpperInvariant()];

        foreach (var many in new[]
        {
            one.Where(s => texts.Contains(s.Remark!)),
            one.Where(s => ids.Contains(s.EngagementId!.Value)),
            one.Where(s => numbers.Select(number => (double)number).Contains(s.Amount!.Value)),
        })
        {
            Assert.Equal(2, (await many.ToQueryPlanAsync()).ExpectedRequests);
            Assert.Equal([item.Id], (await many.ToListAsync()).Select(s => s.Id));

            var refused = await Record.ExceptionAsync(() => many.OrderBy(s => s.Id).ToListAsync());
            output.WriteLine($"In an order: {refused?.Message}");
            Assert.Contains("SharePoint takes some 1,500 texts or 2,000 ids in one query", Assert.IsType<NotSupportedException>(refused).Message);
        }
    }

    /// <summary>
    /// How many conditions SharePoint takes, each nested one deeper than the last, and in halves, as the library nests them from 100 deep. The numbers are in the output.
    /// </summary>
    [TenantFact]
    public async Task SharePoint_takes_at_least_100_conditions_however_they_are_nested()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var list = await site.Web.Lists.GetByTitleAsync("ItStatements");
        var conditions = new (string Name, int Each, string Join, Func<int, string> Of)[]
        {
            ("!= on a text", 2, "And", n => $"""<Or><Neq><FieldRef Name="Title" /><Value Type="Text">No {n}</Value></Neq><IsNull><FieldRef Name="Title" /></IsNull></Or>"""),
            ("== on a text", 1, "Or", n => $"""<Eq><FieldRef Name="Title" /><Value Type="Text">No {n}</Value></Eq>"""),
            ("!= on the id", 1, "And", n => $"""<Neq><FieldRef Name="ID" /><Value Type="Counter">{NoItem + n}</Value></Neq>"""),
            ("== on the id", 1, "Or", n => $"""<Eq><FieldRef Name="ID" /><Value Type="Counter">{NoItem + n}</Value></Eq>"""),
        };

        var most = new Dictionary<(string Name, bool InHalves), int>();
        foreach (var (name, each, join, of) in conditions)
        {
            foreach (var inHalves in new[] { false, true })
            {
                var parts = await MostAsync(count => Nested([.. Enumerable.Range(1, count).Select(of)], join, inHalves));
                most[(name, inHalves)] = parts * each;
                output.WriteLine($"{name}, {(inHalves ? "in halves" : "each one deeper")}: {parts * each} conditions");
            }
        }

        Assert.All(most, taken => Assert.InRange(taken.Value, taken.Key.InHalves ? 500 : 100, int.MaxValue)); // 500 are the most that the library sends.

        // The most parts that are answered, of up to 1,000.
        async Task<int> MostAsync(Func<int, string> where)
        {
            var (taken, refused) = (0, 1001);
            while (refused - taken > 1)
            {
                var count = (taken + refused) / 2;
                (taken, refused) = await IsAnsweredAsync(where(count)) ? (count, refused) : (taken, count);
            }

            return taken;
        }

        async Task<bool> IsAnsweredAsync(string where)
        {
            try
            {
                list.Items.Clear();
                await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
                {
                    ViewXml = $"""<View><Query><Where>{where}</Where></Query><ViewFields><FieldRef Name="ID" /></ViewFields><RowLimit>1</RowLimit></View>""",
                });
                return true;
            }
            catch (CsomServiceException refusal)
            {
                output.WriteLine(refusal.ToString().ReplaceLineEndings(" "));
                return false;
            }
        }

        static string Nested(string[] parts, string join, bool inHalves) =>
            !inHalves ? parts.Aggregate((all, part) => $"<{join}>{all}{part}</{join}>")
            : parts.Length == 1 ? parts[0]
            : $"<{join}>{Nested(parts[..(parts.Length / 2)], join, true)}{Nested(parts[(parts.Length / 2)..], join, true)}</{join}>";
    }

    [TenantFact]
    public async Task For_an_item_that_is_gone_an_Update_is_answered_with_404_and_a_Remove_with_400()
    {
        await using var context = Context();
        var gone = new ItStatement { Title = "gone" };
        await AddAsync(context, [gone]);
        await using (var other = Context())
        {
            other.Statements.Remove(new ItStatement { Id = gone.Id });
            await other.SaveChangesAsync();
        }

        context.Statements.Update(gone, s => s.Title);
        Assert.Equal(404, await RefusedWithAsync());
        context.Statements.Remove(new ItStatement { Id = gone.Id });
        Assert.Equal(400, await RefusedWithAsync());

        async Task<int> RefusedWithAsync()
        {
            var change = Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes);
            context.DiscardPendingChange(change.Entity);
            return change.Error!.StatusCode;
        }
    }

    [TenantFact]
    public async Task Of_changes_made_at_the_very_same_time_one_is_saved_and_the_others_are_conflicts()
    {
        var contexts = Enumerable.Range(0, 8).Select(_ => Context()).ToList();
        var item = new ItStatement { Title = "race" };
        await AddAsync(contexts[0], [item]);
        var read = await Task.WhenAll(contexts.Select(context => context.Statements.SingleAsync(s => s.Id == item.Id)));

        var failures = await Task.WhenAll(contexts.Select((context, i) =>
        {
            read[i].Amount = i;
            context.Statements.Update(read[i], s => s.Amount);
            return Record.ExceptionAsync(() => context.SaveChangesAsync());
        }));

        Assert.Single(failures, failure => failure is null);
        Assert.All(failures.OfType<Exception>(), failure => Assert.True(Assert.Single(Assert.IsType<SaveChangesException>(failure).Changes).IsVersionConflict, failure.Message));
        contexts.ForEach(context => context.Dispose());
    }

    [TenantTheory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task PnP_Core_overwrites_what_somebody_else_has_saved_since_the_read_where_an_Update_is_refused(bool inBatch)
    {
        await using var context = Context();
        var item = new ItStatement { Title = "read", Amount = 1 };
        await AddAsync(context, [item]);
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var list = await site.Web.Lists.GetByTitleAsync("ItStatements", l => l.Id);
        var byId = $"""<View><Query><Where><Eq><FieldRef Name="ID" /><Value Type="Counter">{item.Id}</Value></Eq></Where></Query></View>""";
        var read = Assert.Single((await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions { ViewXml = byId })).Items);
        await using (var other = Context())
        {
            var theirs = (await other.Statements.FindAsync(item.Id))!;
            (theirs.Title, theirs.Amount) = ("somebody else's", 2);
            other.Statements.Update(theirs, s => new { s.Title, s.Amount });
            await other.SaveChangesAsync();
        }

        read["Title"] = "written over";
        await (inBatch ? read.UpdateBatchAsync() : read.UpdateAsync());
        await site.ExecuteAsync();
        context.Statements.Update(item, s => s.Title);
        var refused = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        Assert.True(Assert.Single(refused.Changes).IsVersionConflict);
        var now = (await context.Statements.FindAsync(item.Id))!;
        Assert.Equal(("written over", 2d), (now.Title, now.Amount)); // Only the column that it names is lost.
    }

    [TenantFact]
    public async Task An_address_that_is_no_Sites_gives_PnP_Cores_exception_with_404_which_the_log_has_with_the_id_of_the_request()
    {
        await using var context = Context(new Uri($"{sites.Customer1}-nosuchsite"));

        var error = await Assert.ThrowsAsync<SharePointRestServiceException>(() => context.Statements.ToListAsync());

        Assert.Equal(404, ((SharePointRestError)error.Error).HttpResponseCode);
        Assert.Matches(
            @"failed after \d+ ms: SharePointRestServiceException\. Requests sent: 0\. SharePoint answered with status 404, request id [0-9a-f-]{36}\.",
            ((Xunit.Sdk.TestOutputHelper)output).Output);
    }

    [TenantFact]
    public async Task Where_a_List_is_not_there_a_query_or_a_save_on_it_fails_and_the_other_Lists_can_be_used()
    {
        await using var context = Context(sites.Customer2);

        var query = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Statements.ToListAsync());
        await context.Set<ItTypedEngagement>().ToListAsync();
        context.Statements.Add(new ItStatement { Title = "nowhere" });
        var save = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.All([query, save], error => Assert.Contains($"does not exist on Site {sites.Customer2}, or whoever is signed in may have no access to it", error.Message));
    }

    private ItStatementsContext Context(Uri? site = null) => _tenant.Context<ItStatementsContext>(bind => bind.BindSiteRole("CustomerSite", site ?? sites.Customer1));

    private static async Task AddAsync(ItStatementsContext context, IEnumerable<ItStatement> statements)
    {
        context.Statements.AddRange(statements);
        await context.SaveChangesAsync();
    }
}
