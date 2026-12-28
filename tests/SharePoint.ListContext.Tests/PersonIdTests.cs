using System.Xml.Linq;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using static SharePoint.Lists.Tests.People;

namespace SharePoint.Lists.Tests;

/// <summary>Person columns mapped to user ids: read and written like a lookup id.</summary>
public sealed class PersonIdTests
{
    [Fact]
    public async Task A_Person_column_reads_into_an_int_as_the_users_id_and_a_multi_person_column_into_a_list_of_ids()
    {
        var (gateway, list) = Fake();
        list
            .Row(1, ("Title", "Both"), ("Owner", Person(12)), ("Reviewers", Persons(3, 4)))
            .Row(2, ("Title", "One reviewer"), ("Owner", Nobody()), ("Reviewers", Persons(4)))
            .Row(3, ("Title", "Nobody"), ("Owner", Nobody()), ("Reviewers", Nobody()));
        await using var context = Context(gateway);

        var assignments = await context.Assignments.ToListAsync();

        Assert.Equal([12, null, null], assignments.Select(a => a.OwnerId));
        Assert.Equal([[3, 4], [4], []], assignments.Select(a => a.Reviewers!.ToArray()));
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Owner" /><FieldRef Name="Reviewers" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task Several_people_in_a_column_read_into_one_id_fail_rather_than_leave_any_out()
    {
        var (gateway, list) = Fake();
        list.Row(1, ("Title", "Two owners"), ("Owner", Persons(3, 4)), ("Reviewers", Nobody()));
        await using var context = Context(gateway);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Assignments.ToListAsync());

        Assert.Contains("Column 'Owner' of item 1", error.Message);
        Assert.Contains("holds 2 people", error.Message);
        Assert.Contains("'Assignment.OwnerId'", error.Message);
    }

    [Fact]
    public async Task A_filter_on_a_user_id_compares_the_Person_columns_id_not_its_display_name()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        await context.Assignments.Where(a => a.OwnerId == 12 || a.OwnerId == null).ToListAsync();

        const string fields = """<ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Owner" /><FieldRef Name="Reviewers" /></ViewFields>""";
        Assert.Equal(
            $"""<View Scope="Recursive"><Query><Where><Or><Eq><FieldRef Name="Owner" LookupId="TRUE" /><Value Type="Lookup">12</Value></Eq><IsNull><FieldRef Name="Owner" LookupId="TRUE" /></IsNull></Or></Where></Query>{fields}<RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    /// <summary>Only the List's schema tells that the number is a user id. Nobody has the id 0.</summary>
    [Fact]
    public async Task A_user_id_that_is_compared_with_another_kind_of_number_is_asked_for_as_an_id()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var decimals = new List<decimal> { 12.0m, 12.5m };

        await context.Assignments.Where(a => a.OwnerId == 12.0m).ToListAsync();
        await context.Assignments.Where(a => decimals.Contains(a.OwnerId!.Value)).ToListAsync();
        await context.Assignments.Where(a => a.OwnerId == 12.5m).ToListAsync();
        await context.Assignments.Where(a => a.OwnerId < 12.5m).ToListAsync();

        Assert.Equal(["Eq 12", "In 12", "Eq 0", "Leq 12"], gateway.CamlRequests.Select(request =>
        {
            var condition = Assert.Single(XElement.Parse(request.ViewXml).Descendants("Where").Elements());
            return $"{condition.Name} {Assert.Single(condition.Descendants("Value")).Value}";
        }));
    }

    public sealed class Sale
    {
        public int Id { get; set; }
        public int? Seller { get; set; }
        public LookupItemValue? SellerShown { get; set; }
        public IFieldUserValue? SellerNamed { get; set; }
    }

    private sealed class SalesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Sale> Sales { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Sale>().ToList("Lists/Sales").InSiteRole("CustomerSite").HasColumnName(s => s.SellerShown, "Seller").HasColumnName(s => s.SellerNamed, "Seller");
    }

    /// <summary>What counts is the property that the query names, not another on the same column.</summary>
    [Fact]
    public async Task People_are_ordered_by_what_they_show_also_where_the_class_has_the_user_id_beside_it()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Sales").Column("Title", FieldType.Text).Column("Seller", FieldType.User);
        await using var context = new SalesContext(Options(gateway));

        await context.Sales.OrderBy(s => s.SellerShown).ToListAsync();
        await context.Sales.OrderByDescending(s => s.SellerNamed).ToListAsync();
        await context.Sales.OrderBy(s => s.SellerShown).Select(s => s.SellerShown!.LookupValue).ToListAsync();
        await context.Sales.OrderBy(s => s.SellerNamed).AnyAsync();

        Assert.Equal(["Seller", "Seller", "Seller"], gateway.CamlRequests.SelectMany(r => XElement.Parse(r.ViewXml).Descendants("OrderBy").Elements()).Select(field => field.Attribute("Name")!.Value));
        Assert.Contains("(SellerShown) holds a lookup, a person or a term", (await context.Sales.OrderBy(s => s.SellerShown).ToQueryPlanAsync()).ToString());

        var byId = await Assert.ThrowsAsync<NotSupportedException>(() => context.Sales.OrderBy(s => s.SellerShown).ThenBy(s => s.Seller).ToListAsync());
        Assert.Contains("Ordering by 'Sale.Seller' cannot be translated", byId.Message);
    }

    [Fact]
    public async Task Ordering_by_user_ids_fails_since_SharePoint_sorts_people_by_display_name()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        var byOwner = await Assert.ThrowsAsync<NotSupportedException>(() => context.Assignments.OrderBy(a => a.OwnerId).ToListAsync());
        var byReviewers = await Assert.ThrowsAsync<NotSupportedException>(() => context.Assignments.OrderBy(a => a.Reviewers).ToListAsync());

        // It cannot be asked whether there is an item either, though that needs no order: ToListAsync would fail.
        await Assert.ThrowsAsync<NotSupportedException>(() => context.Assignments.OrderBy(a => a.OwnerId).AnyAsync());

        Assert.Contains("Ordering by 'Assignment.OwnerId'", byOwner.Message);
        Assert.Contains("Person column 'Owner'", byOwner.Message);
        Assert.Contains("display name", byOwner.Message);
        Assert.Contains("Ordering by 'Assignment.Reviewers'", byReviewers.Message);
        Assert.Empty(gateway.CamlRequests);

        // An int on any other column is a number, and sorts as one.
        await using var numbers = new AssignmentsContext(Options(NumberOwners()));
        await numbers.Assignments.OrderBy(a => a.OwnerId).ToListAsync();

        static FakeSharePointGateway NumberOwners()
        {
            var (other, list) = Fake();
            list.Columns[list.Columns.FindIndex(c => c.InternalName == "Owner")] = new ColumnSchema("Owner", FieldType.Number, false);
            return other;
        }
    }

    [Fact]
    public async Task Model_validation_accepts_an_int_only_on_a_Person_column_or_a_number_and_a_list_of_ids_only_on_a_multi_person_column()
    {
        var (gateway, list) = Fake();
        await using var context = Context(gateway);
        await context.ValidateModelAsync();

        void Retype(string column, FieldType type, bool multi) =>
            list.Columns[list.Columns.FindIndex(c => c.InternalName == column)] = new ColumnSchema(column, type, multi);
        async Task<string> Deviations()
        {
            await using var validating = Context(gateway.ForAnotherListContext());
            return (await Assert.ThrowsAsync<InvalidOperationException>(() => validating.ValidateModelAsync())).Message;
        }

        Retype("Owner", FieldType.User, multi: true);
        Retype("Reviewers", FieldType.User, multi: false);
        var swapped = await Deviations();
        Assert.Contains("Column 'Owner' of List Lists/Assignments", swapped);
        Assert.Contains("is of type User (multi-value), which is not compatible with property 'Assignment.OwnerId' of type Int32?", swapped);
        Assert.Contains("Column 'Reviewers' of List Lists/Assignments", swapped);
        Assert.Contains("is of type User, which is not compatible with property 'Assignment.Reviewers' of type IReadOnlyList<Int32>", swapped);

        Retype("Owner", FieldType.Lookup, multi: false);
        Retype("Reviewers", FieldType.Lookup, multi: true);
        var lookups = await Deviations();
        Assert.Contains("is of type Lookup, which is not compatible with property 'Assignment.OwnerId' of type Int32?", lookups);
        Assert.Contains("is of type Lookup (multi-value), which is not compatible with property 'Assignment.Reviewers' of type IReadOnlyList<Int32>", lookups);

        // An int on a Number column is a number; a list of ids is never one.
        Retype("Owner", FieldType.Number, multi: false);
        Retype("Reviewers", FieldType.Number, multi: false);
        var numbers = await Deviations();
        Assert.DoesNotContain("Assignment.OwnerId", numbers);
        Assert.Contains("is of type Number, which is not compatible with property 'Assignment.Reviewers' of type IReadOnlyList<Int32>", numbers);

        Retype("Reviewers", FieldType.Text, multi: false);
        Assert.Contains("is of type Text, which is not compatible with property 'Assignment.Reviewers' of type IReadOnlyList<Int32>", await Deviations());
    }

    [Fact]
    public async Task An_added_Entity_sends_its_people_by_id_as_ColumnId_a_multi_person_column_as_an_array_and_reads_back_the_same()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var both = new Assignment { Title = "Both", OwnerId = 12, Reviewers = [3, 4] };
        var nobody = new Assignment { Title = "Nobody" };

        context.Assignments.Add(both);
        context.Assignments.Add(nobody);
        await context.SaveChangesAsync();

        // Verified on a tenant: an empty multi-person column is written as [], never null, which SharePoint refuses.
        Assert.Equal(
            [
                """{"Title":"Both","OwnerId":12,"ReviewersId":[3,4]}""",
                """{"Title":"Nobody","OwnerId":null,"ReviewersId":[]}""",
            ],
            Assert.Single(gateway.WriteBatches).Requests.Select(r => r.Body));
        await using var reader = Context(gateway.ForAnotherListContext());
        var read = await reader.Assignments.ToListAsync();
        Assert.Equal([both.Id, nobody.Id], read.Select(a => a.Id));
        Assert.Equal([12, null], read.Select(a => a.OwnerId));
        Assert.Equal([[3, 4], []], read.Select(a => a.Reviewers!.ToArray()));
    }

    [Fact]
    public async Task An_Update_sends_people_by_id_like_an_Add_including_clearing_them()
    {
        var (gateway, list) = Fake();
        list.Row(5, ("Title", "Both"), ("Owner", Person(12)), ("Reviewers", Persons(3, 4)), ("owshiddenversion", 2));
        await using var context = Context(gateway);
        var assignment = Assert.Single(await context.Assignments.ToListAsync());

        assignment.OwnerId = null;
        assignment.Reviewers = [];
        context.Assignments.Update(assignment);
        await context.SaveChangesAsync();
        var cleared = Assert.Single(gateway.WriteBatches.Last().Requests);

        assignment.OwnerId = 3;
        assignment.Reviewers = [4];
        context.Assignments.Update(assignment, a => new { a.OwnerId, a.Reviewers });
        await context.SaveChangesAsync();
        var set = Assert.Single(gateway.WriteBatches.Last().Requests);

        Assert.Equal(new WriteRequest.Update(list.Id, 5, new ItemVersion(2), """{"Title":"Both","OwnerId":null,"ReviewersId":[]}"""), cleared);
        Assert.Equal(new WriteRequest.Update(list.Id, 5, new ItemVersion(3), """{"OwnerId":3,"ReviewersId":[4]}"""), set);
        await using var reader = Context(gateway.ForAnotherListContext());
        var read = Assert.Single(await reader.Assignments.ToListAsync());
        Assert.Equal(3, read.OwnerId);
        Assert.Equal([4], read.Reviewers!);
    }

    [Fact]
    public async Task A_person_value_is_written_by_its_user_id_as_it_was_read_or_as_one_made_from_an_id()
    {
        var (gateway, list) = Fake();
        list.Row(5, ("Title", "Draft"), ("Owner", Person(12)), ("Reviewers", Nobody()), ("owshiddenversion", 1));
        await using var context = new PersonValueAssignmentsContext(Options(gateway));
        var assignment = Assert.Single(await context.Assignments.ToListAsync());

        assignment.Title = "Final";
        context.Assignments.Update(assignment);
        context.Assignments.Add(new PersonValueAssignment { Title = "Made", Owner = new FieldUserValue(7) });
        context.Assignments.Add(new PersonValueAssignment { Title = "Null" });
        context.Assignments.Add(new PersonValueAssignment { Title = "Read empty", Owner = Nobody() });
        await context.SaveChangesAsync();

        Assert.Equal(
            [
                """{"Title":"Final","OwnerId":12}""", """{"Title":"Made","OwnerId":7}""", """{"Title":"Null","OwnerId":null}""",
                """{"Title":"Read empty","OwnerId":null}""",
            ],
            gateway.WriteBatches.Single().Requests.Select(r => r.Body));
    }

    [Fact]
    public async Task Several_person_values_are_written_by_their_user_ids()
    {
        var (gateway, _) = Fake();
        await using var context = new PersonValuesAssignmentsContext(Options(gateway));

        context.Assignments.Add(new PersonValuesAssignment { Reviewers = Persons(3, 4) });
        context.Assignments.Add(new PersonValuesAssignment());
        await context.SaveChangesAsync();

        Assert.Equal(["""{"ReviewersId":[3,4]}""", """{"ReviewersId":[]}"""], gateway.WriteBatches.Single().Requests.Select(r => r.Body));
    }

    [Fact]
    public async Task A_person_value_without_a_user_id_and_an_empty_one_in_a_required_column_are_refused()
    {
        var (gateway, list) = Fake();
        list.Columns[1] = list.Columns[1] with { Required = true };
        await using var context = new PersonValueAssignmentsContext(Options(gateway));
        var assignment = new PersonValueAssignment { Title = "a", Owner = new FieldUserValue(0) };
        context.Assignments.Add(assignment);
        Assert.Contains("a person without a user id", (await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync())).Message);

        assignment.Owner = Nobody();
        Assert.Contains("leaves required column 'Owner' empty", (await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync())).Message);
        Assert.Empty(gateway.WriteBatches);

        assignment.Owner = Person(1);
        Assert.Equal(1, await context.SaveChangesAsync());
    }

    public sealed class PersonValuesAssignment
    {
        public int Id { get; set; }
        public IFieldValueCollection? Reviewers { get; set; }
    }

    public sealed class PersonValuesAssignmentsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<PersonValuesAssignment> Assignments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<PersonValuesAssignment>().ToList("Lists/Assignments").InSiteRole("CustomerSite");
    }

    [Fact]
    public async Task Users_are_found_by_email_or_login_name_whatever_the_case_and_one_not_found_is_left_out()
    {
        var (gateway, _) = Fake();
        gateway.Users["ann@contoso.com"] = 3;
        gateway.Users["i:0#.f|membership|bo@contoso.com"] = 4;
        await using var context = Context(gateway);

        var ids = await context.EnsureUsersAsync("CustomerSite", ["Ann@contoso.com", "ann@contoso.com", "i:0#.f|membership|bo@contoso.com", "left@contoso.com"]);

        Assert.Equal((2, 3, 4), (ids.Count, ids["ANN@contoso.com"], ids["i:0#.f|membership|bo@contoso.com"]));
        Assert.False(ids.ContainsKey("left@contoso.com"));
        Assert.Equal(3, Assert.Single(gateway.EnsureUsersRequests).Names.Count);
        Assert.Empty(await context.EnsureUsersAsync("CustomerSite", []));
        Assert.Single(gateway.EnsureUsersRequests);
    }

    [Theory]
    [InlineData("Ann Hansen")]
    [InlineData("")]
    public async Task A_display_name_is_refused_since_two_people_can_have_the_same(string name)
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);

        await Assert.ThrowsAsync<ArgumentException>(() => context.EnsureUsersAsync("CustomerSite", ["ann@contoso.com", name]));
        await Assert.ThrowsAsync<InvalidOperationException>(() => context.EnsureUsersAsync("Hub", ["ann@contoso.com"]));

        Assert.Empty(gateway.EnsureUsersRequests);
    }
}
