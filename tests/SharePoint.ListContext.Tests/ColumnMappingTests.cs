using System.ComponentModel.DataAnnotations.Schema;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class ColumnMappingTests
{
    private const string ViewFieldsOfEmployeeTask =
        """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="EmployeeTask_Done" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""";

    [Fact]
    public async Task A_property_mapped_to_a_differently_named_column_is_filled_from_that_column()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/EmployeeTasks")
            .Column("Title", FieldType.Text)
            .Column("EmployeeTask_Done", FieldType.Boolean)
            .Row(4, ("Title", "Onboard"), ("EmployeeTask_Done", true), ("Done", false));
        await using var context = new RenamedColumnContext(Options(gateway));

        var task = Assert.Single(await context.Tasks.ToListAsync());

        Assert.True(task.Done);
        Assert.Equal(ViewFieldsOfEmployeeTask, Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public async Task The_Query_Plan_CAML_names_the_internal_column_name_of_a_mapped_property()
    {
        await using var context = new RenamedColumnContext(Options(new FakeSharePointGateway()));

        var step = Assert.Single((await context.Tasks.ToQueryPlanAsync()).Steps);

        Assert.Equal(ViewFieldsOfEmployeeTask, step.Caml);
    }

    [Fact]
    public async Task An_ignored_property_is_neither_requested_nor_filled()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Notes")
            .Column("Title", FieldType.Text)
            .Row(2, ("Title", "Kickoff"), ("Scratch", "decoy"));
        await using var context = new IgnoredPropertyContext(Options(gateway));

        var note = Assert.Single(await context.Notes.ToListAsync());

        Assert.Equal("Kickoff", note.Title);
        Assert.Null(note.Scratch);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    [Fact]
    public void A_property_neither_mapped_by_convention_nor_explicitly_nor_ignored_fails_at_model_build()
    {
        var gateway = new FakeSharePointGateway();

        var error = Assert.Throws<InvalidOperationException>(() => new UnmappedPropertyContext(Options(gateway)));

        Assert.Contains("Assignment.Owner", error.Message);
        Assert.Contains("Lists/Assignments", error.Message);
        Assert.Contains("CustomerSite", error.Message);
        Assert.Contains("Ignore", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_property_that_cannot_be_mapped_by_convention_builds_once_ignored()
    {
        await using var context = new IgnoredOwnerContext(Options(new FakeSharePointGateway()));

        var step = Assert.Single((await context.Assignments.ToQueryPlanAsync()).Steps);

        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            step.Caml);
    }

    [Fact]
    public void Mapping_a_property_without_a_setter_fails_at_model_build()
    {
        var gateway = new FakeSharePointGateway();

        var error = Assert.Throws<InvalidOperationException>(() => new ReadOnlyMappedContext(Options(gateway)));

        Assert.Contains("Summary.Label", error.Message);
        Assert.Contains("Lists/Summaries", error.Message);
        Assert.Contains("CustomerSite", error.Message);
        Assert.Empty(gateway.Requests);
    }

    [Fact]
    public async Task A_mapped_column_name_missing_from_the_List_schema_fails_before_any_CAML_query_suggesting_the_fix()
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/EmployeeTasks")
            .Column("Title", FieldType.Text)
            .Column("EmployeeTask_Done", FieldType.Boolean);
        await using var context = new MistypedColumnContext(Options(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Tasks.ToListAsync());

        Assert.Contains("EmployeeTask.Done", error.Message);
        Assert.Contains("'EmployeeTask_Dne'", error.Message);
        Assert.Contains("Lists/EmployeeTasks", error.Message);
        Assert.Contains("CustomerSite", error.Message);
        Assert.Contains("HasColumnName", error.Message);
        Assert.Contains("Ignore", error.Message);
        Assert.Empty(gateway.CamlRequests);
    }

    /// <summary>As it is without them: the property is looked for as a column of its own name, and the error names what to use.</summary>
    [Theory]
    [InlineData("Room_Title", "Name")]
    [InlineData("Name", "Scratch")]
    public async Task The_attributes_that_Entity_Framework_maps_by_are_not_read(string column, string missing)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Rooms").Column(column, FieldType.Text);
        await using var context = new RoomsContext(Options(gateway));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Rooms.ToListAsync());

        Assert.Contains($"'{missing}'", error.Message);
        Assert.Contains("HasColumnName", error.Message);
        Assert.Contains("Ignore", error.Message);
    }

    public sealed class Room
    {
        public int Id { get; set; }

        [Column("Room_Title")]
        public string? Name { get; set; }

        [NotMapped]
        public string? Scratch { get; set; }
    }

    private sealed class RoomsContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Room> Rooms { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Room>().ToList("Lists/Rooms").InSiteRole("CustomerSite");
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
    }

    public sealed class Note
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string? Scratch { get; set; }
    }

    private sealed class IgnoredPropertyContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Note> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Note>()
                .ToList("Lists/Notes")
                .InSiteRole("CustomerSite")
                .Ignore(n => n.Scratch);
    }

    public sealed class Person
    {
        public string? Name { get; set; }
    }

    public sealed class Assignment
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Person? Owner { get; set; }
    }

    private sealed class UnmappedPropertyContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Assignment> Assignments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Assignment>()
                .ToList("Lists/Assignments")
                .InSiteRole("CustomerSite");
    }

    private sealed class IgnoredOwnerContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Assignment> Assignments { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Assignment>()
                .ToList("Lists/Assignments")
                .InSiteRole("CustomerSite")
                .Ignore(a => a.Owner);
    }

    public sealed class Summary
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public string Label => $"#{Id} {Title}";
    }

    private sealed class ReadOnlyMappedContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Summary> Summaries { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Summary>()
                .ToList("Lists/Summaries")
                .InSiteRole("CustomerSite")
                .HasColumnName(s => s.Label, "Summary_Label");
    }

    private sealed class MistypedColumnContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<EmployeeTask> Tasks { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<EmployeeTask>()
                .ToList("Lists/EmployeeTasks")
                .InSiteRole("CustomerSite")
                .HasColumnName(t => t.Done, "EmployeeTask_Dne");
    }

    private sealed class RenamedColumnContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<EmployeeTask> Tasks { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<EmployeeTask>()
                .ToList("Lists/EmployeeTasks")
                .InSiteRole("CustomerSite")
                .HasColumnName(t => t.Done, "EmployeeTask_Done");
    }
}
