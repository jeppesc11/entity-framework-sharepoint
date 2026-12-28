using System.Linq.Expressions;
using System.Xml.Linq;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class ChoiceColumnTests
{
    [Fact]
    public async Task A_Choice_column_maps_to_the_enum_member_named_like_the_choice()
    {
        var (gateway, _) = Fake(
            (1, "High"),
            (2, "Low"));
        await using var context = new TicketsContext(Options(gateway));

        var tickets = await context.Tickets.ToListAsync();

        Assert.Equal([Priority.High, Priority.Low], tickets.Select(t => t.Priority));
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Priority" /><FieldRef Name="Escalation" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Theory]
    [InlineData(FieldType.Number, 1d)]
    [InlineData(FieldType.Currency, 1d)]
    [InlineData(FieldType.Integer, 1)]
    public async Task An_enum_on_a_column_that_holds_numbers_is_refused_by_validation_a_read_a_filter_and_a_save(FieldType type, object number)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList("https://contoso.sharepoint.com/sites/customer-1", "Lists/Tasks").Column("Priority", type).Row(1, ("Priority", number));
        await using var context = new NumberedContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri("https://contoso.sharepoint.com/sites/customer-1")).UseGateway(gateway));
        Priority[] some = [Priority.High];
        context.Tasks.Add(new NumberedTask { Priority = Priority.High });

        foreach (var use in new Func<Task>[]
                 {
                     () => context.ValidateModelAsync(),
                     () => context.Tasks.ToListAsync(),
                     () => context.Tasks.Where(t => t.Priority == Priority.High).ToListAsync(),
                     () => context.Tasks.Where(t => some.Contains(t.Priority!.Value)).ToListAsync(),
                     () => context.SaveChangesAsync(),
                 })
        {
            var error = await Assert.ThrowsAsync<InvalidOperationException>(use);
            Assert.Contains("NumberedTask.Priority'", error.Message);
        }

        Assert.Single(gateway.CamlRequests);
        Assert.Empty(gateway.WriteBatches);
    }

    public sealed class NumberedTask
    {
        public int Id { get; set; }
        public Priority? Priority { get; set; }
    }

    private sealed class NumberedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<NumberedTask> Tasks { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<NumberedTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite");
    }

    [Fact]
    public async Task An_empty_Choice_column_leaves_a_nullable_enum_property_null()
    {
        var (gateway, _) = Fake((1, "Normal"));
        await using var context = new TicketsContext(Options(gateway));

        var ticket = Assert.Single(await context.Tickets.ToListAsync());

        Assert.Null(ticket.Escalation);
    }

    [Fact]
    public async Task An_empty_Choice_column_into_a_non_nullable_enum_property_throws()
    {
        var (gateway, _) = Fake((3, null));
        await using var context = new TicketsContext(Options(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Tickets.ToListAsync());

        Assert.Contains("Ticket.Priority", error.Message);
        Assert.Contains("Lists/Tickets", error.Message);
        Assert.Contains("nullable", error.Message);
    }

    [Fact]
    public async Task A_nullable_enum_property_is_filled_from_its_Choice_column()
    {
        var (gateway, list) = Fake();
        list.Row(5, ("Title", "Ticket 5"), ("Priority", "High"), ("Escalation", "Management"));
        await using var context = new TicketsContext(Options(gateway));

        var ticket = Assert.Single(await context.Tickets.ToListAsync());

        Assert.Equal(Escalation.Management, ticket.Escalation);
    }

    [Theory]
    [InlineData("Urgent")]
    [InlineData("high")]
    [InlineData(" High")]
    [InlineData("2")]
    [InlineData("Low, High")]
    public async Task A_choice_value_matching_no_enum_member_exactly_throws_naming_the_Entity_property_List_and_value(string choice)
    {
        var (gateway, _) = Fake((7, choice));
        await using var context = new TicketsContext(Options(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Tickets.ToListAsync());

        Assert.Contains("Ticket.Priority", error.Message);
        Assert.Contains("Lists/Tickets", error.Message);
        Assert.Contains($"'{choice}'", error.Message);
        Assert.Contains("item 7", error.Message);
    }

    [Fact]
    public async Task Filtering_an_enum_property_by_a_member_compares_its_Choice_column_with_the_member_name()
    {
        var (gateway, _) = Fake();
        await using var context = new TicketsContext(Options(gateway));

        var plan = await context.Tickets.Where(t => t.Priority == Priority.High).ToQueryPlanAsync();

        Assert.Equal(
            """<Query><Where><Eq><FieldRef Name="Priority" /><Value Type="Choice">High</Value></Eq></Where></Query>""",
            QueryOf(Assert.Single(plan.Steps).Caml));
        Assert.Empty(gateway.CamlRequests);
    }

    public static TheoryData<string, Expression<Func<Ticket, bool>>, string> EnumFilters => new()
    {
        {
            "!=", t => t.Priority != Priority.Low,
            """<Or><Neq><FieldRef Name="Priority" /><Value Type="Choice">Low</Value></Neq><IsNull><FieldRef Name="Priority" /></IsNull></Or>"""
        },
        {
            "member on the left", t => Priority.Normal == t.Priority,
            """<Eq><FieldRef Name="Priority" /><Value Type="Choice">Normal</Value></Eq>"""
        },
        {
            "negated ==", t => !(t.Priority == Priority.High),
            """<Or><Neq><FieldRef Name="Priority" /><Value Type="Choice">High</Value></Neq><IsNull><FieldRef Name="Priority" /></IsNull></Or>"""
        },
        {
            "nullable ==", t => t.Escalation == Escalation.Management,
            """<Eq><FieldRef Name="Escalation" /><Value Type="Choice">Management</Value></Eq>"""
        },
        {
            "nullable !=", t => t.Escalation != Escalation.Team,
            """<Or><Neq><FieldRef Name="Escalation" /><Value Type="Choice">Team</Value></Neq><IsNull><FieldRef Name="Escalation" /></IsNull></Or>"""
        },
        {
            "nullable == null", t => t.Escalation == null,
            """<IsNull><FieldRef Name="Escalation" /></IsNull>"""
        },
        {
            "nullable HasValue", t => t.Escalation.HasValue,
            """<IsNotNull><FieldRef Name="Escalation" /></IsNotNull>"""
        },
        {
            "array Contains", t => new[] { Priority.Low, Priority.High }.Contains(t.Priority),
            """<In><FieldRef Name="Priority" /><Values><Value Type="Choice">Low</Value><Value Type="Choice">High</Value></Values></In>"""
        },
        {
            "List Contains", t => new List<Priority> { Priority.Normal }.Contains(t.Priority),
            """<In><FieldRef Name="Priority" /><Values><Value Type="Choice">Normal</Value></Values></In>"""
        },
        {
            "nullable Contains with null", t => new Escalation?[] { null, Escalation.Team }.Contains(t.Escalation),
            """<Or><IsNull><FieldRef Name="Escalation" /></IsNull><In><FieldRef Name="Escalation" /><Values><Value Type="Choice">Team</Value></Values></In></Or>"""
        },
        {
            "cast to the underlying number", t => (int)t.Priority == 2,
            """<Eq><FieldRef Name="Priority" /><Value Type="Choice">High</Value></Eq>"""
        },
    };

    [Theory]
    [MemberData(nameof(EnumFilters))]
    public async Task Filtering_an_enum_property_compares_member_names_with_its_Choice_column(
        string shape,
        Expression<Func<Ticket, bool>> predicate,
        string where)
    {
        _ = shape;
        var (gateway, _) = Fake();
        await using var context = new TicketsContext(Options(gateway));

        var plan = await context.Tickets.Where(predicate).ToQueryPlanAsync();

        Assert.Equal($"<Query><Where>{where}</Where></Query>", QueryOf(Assert.Single(plan.Steps).Caml));
    }

    public static TheoryData<string, Expression<Func<Ticket, bool>>> EnumOrderComparisons => new()
    {
        { "<", t => t.Priority < Priority.High },
        { ">=", t => t.Priority >= Priority.Normal },
        { "nullable >", t => t.Escalation > Escalation.Team },
        { "negated <", t => !(t.Priority < Priority.High) },
    };

    [Theory]
    [MemberData(nameof(EnumOrderComparisons))]
    public async Task Ordering_an_enum_property_against_a_member_throws_because_SharePoint_compares_choices_as_text(
        string shape,
        Expression<Func<Ticket, bool>> predicate)
    {
        _ = shape;
        var (gateway, _) = Fake();
        await using var context = new TicketsContext(Options(gateway));

        var error = await Assert.ThrowsAsync<NotSupportedException>(() => context.Tickets.Where(predicate).ToListAsync());

        Assert.Contains("as text", error.Message);
        Assert.Contains("==", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Filtering_an_enum_property_by_a_number_that_is_no_member_throws()
    {
        var (gateway, _) = Fake();
        await using var context = new TicketsContext(Options(gateway));

        var error = await Assert.ThrowsAsync<NotSupportedException>(
            () => context.Tickets.Where(t => t.Priority == (Priority)42).ToListAsync());

        Assert.Contains("'42' is not a member of enum Priority", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Filtering_an_enum_property_mapped_to_a_Text_column_compares_the_member_name_as_Text()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tickets")
            .Column("Title", FieldType.Text)
            .Column("Priority", FieldType.Text)
            .Column("Escalation", FieldType.Note)
            .Row(1, ("Title", "Ticket 1"), ("Priority", "High"), ("Escalation", "Team"));
        await using var context = new TicketsContext(Options(gateway));

        var tickets = await context.Tickets
            .Where(t => t.Priority == Priority.High && t.Escalation != Escalation.Management)
            .ToListAsync();

        Assert.Equal(Priority.High, Assert.Single(tickets).Priority);
        Assert.Equal(
            """<Query><Where><And><Eq><FieldRef Name="Priority" /><Value Type="Text">High</Value></Eq>""" +
            """<Or><Neq><FieldRef Name="Escalation" /><Value Type="Text">Management</Value></Neq><IsNull><FieldRef Name="Escalation" /></IsNull></Or></And></Where></Query>""",
            QueryOf(Assert.Single(gateway.CamlRequests).ViewXml));
    }

    [Fact]
    public async Task Filtering_a_related_enum_property_walks_the_Referenced_List_comparing_the_member_name_with_its_Choice_column()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Phases").Column("Title", FieldType.Text).Column("Stage", FieldType.Choice);
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tasks").Column("Title", FieldType.Text).Column("TaskPhase", FieldType.Lookup);
        await using var context = new TasksContext(Options(gateway));

        var plan = await context.Tasks.Where(t => t.Phase!.Stage == Stage.Done).ToQueryPlanAsync();

        Assert.Equal(QueryPlanStepKind.ReverseWalk, plan.Steps[0].Kind);
        Assert.Equal(
            """<Query><Where><Eq><FieldRef Name="Stage" /><Value Type="Choice">Done</Value></Eq></Where></Query>""",
            QueryOf(plan.Steps[0].Caml));
    }

    [Theory]
    [InlineData("OrderBy")]
    [InlineData("OrderByDescending")]
    [InlineData("ThenBy")]
    [InlineData("ThenByDescending")]
    [InlineData("OrderBy nullable")]
    public async Task Ordering_by_an_enum_property_throws_because_SharePoint_sorts_choices_as_text(string @operator)
    {
        var (gateway, _) = Fake();
        await using var context = new TicketsContext(Options(gateway));
        IListQueryable<Ticket> tickets = context.Tickets;
        Func<Task> run = @operator switch
        {
            "OrderBy" => () => tickets.OrderBy(t => t.Priority).ToListAsync(),
            "OrderByDescending" => () => tickets.OrderByDescending(t => t.Priority).ToListAsync(),
            "ThenBy" => () => tickets.OrderBy(t => t.Title).ThenBy(t => t.Priority).ToListAsync(),
            "ThenByDescending" => () => tickets.OrderBy(t => t.Title).ThenByDescending(t => t.Priority).ToListAsync(),
            _ => () => tickets.OrderBy(t => t.Escalation).ToListAsync(),
        };

        var error = await Assert.ThrowsAsync<NotSupportedException>(run);

        Assert.Contains("Ticket.", error.Message);
        Assert.Contains("choice text", error.Message);
        Assert.Contains("in memory", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    [Fact]
    public async Task Filtering_a_related_enum_property_on_a_Text_column_compares_the_member_name_with_the_projected_field()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Phases").Column("Title", FieldType.Text).Column("Stage", FieldType.Text);
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tasks").Column("Title", FieldType.Text).Column("TaskPhase", FieldType.Lookup);
        await using var context = new TasksContext(Options(gateway));

        var plan = await context.Tasks.Where(t => t.Phase!.Stage == Stage.Done).ToQueryPlanAsync();

        var step = Assert.Single(plan.Steps);
        Assert.Equal(["Phase"], step.ServerJoins);
        Assert.Equal(
            """<Query><Where><Eq><FieldRef Name="Phase_Stage" /><Value Type="Lookup">Done</Value></Eq></Where></Query>""",
            QueryOf(step.Caml));
    }

    private static string QueryOf(string caml) => XElement.Parse(caml).Element("Query")!.ToString(SaveOptions.DisableFormatting);

    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake(params (int Id, string? Priority)[] rows)
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(Projects.CustomerSiteUrl, "Lists/Tickets")
            .Column("Title", FieldType.Text)
            .Column("Priority", FieldType.Choice)
            .Column("Escalation", FieldType.Choice);
        foreach (var (id, priority) in rows)
        {
            list.Row(id, ("Title", $"Ticket {id}"), ("Priority", priority), ("Escalation", null));
        }

        return (gateway, list);
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway);

    public enum Priority
    {
        Low,
        Normal,
        High,
    }

    public enum Escalation
    {
        Team,
        Management,
    }

    public sealed class Ticket
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Priority Priority { get; set; }
        public Escalation? Escalation { get; set; }
    }

    private sealed class TicketsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Ticket> Tickets { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Ticket>()
                .ToList("Lists/Tickets")
                .InSiteRole("CustomerSite");
    }

    public enum Stage
    {
        Planned,
        Done,
    }

    public sealed class Phase
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Stage Stage { get; set; }
    }

    public sealed class WorkTask
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Phase? Phase { get; set; }
    }

    private sealed class TasksContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<WorkTask> Tasks { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Phase>().ToList("Lists/Phases").InSiteRole("CustomerSite");
            model.Entity<WorkTask>().ToList("Lists/Tasks").InSiteRole("CustomerSite").HasOne(t => t.Phase).ViaLookup("TaskPhase");
        }
    }
}
