using PnP.Core.Model.Security;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

public sealed class FieldValueTypeTests
{
    [Fact]
    public async Task Person_Managed_Metadata_Hyperlink_and_multi_value_columns_arrive_as_the_PnP_Core_field_value_types()
    {
        var owner = new StubUser(12, "Ada Lovelace", "ada@contoso.com");
        var department = new FieldTaxonomyValue(Guid.NewGuid(), "Engineering");
        var website = new FieldUrlValue("https://contoso.com/projects/apollo", "Apollo");
        var reviewers = new FieldValueCollection([new StubUser(3, "Grace Hopper", "grace@contoso.com"), new StubUser(4, "Alan Turing", "alan@contoso.com")]);
        var topics = new FieldValueCollection([new FieldTaxonomyValue(Guid.NewGuid(), "Cloud"), new FieldTaxonomyValue(Guid.NewGuid(), "AI")]);

        var gateway = new FakeSharePointGateway();
        gateway.AddList(Projects.CustomerSiteUrl, "Lists/Projects")
            .Column("Title", FieldType.Text)
            .Column("Owner", FieldType.User)
            .Column("Department", FieldType.Invalid)
            .Column("Website", FieldType.URL)
            .Column("Reviewers", FieldType.User)
            .Column("Topics", FieldType.Invalid)
            .Row(
                1,
                ("Title", "Apollo"),
                ("Owner", owner),
                ("Department", department),
                ("Website", website),
                ("Reviewers", reviewers),
                ("Topics", topics));
        await using var context = new ProjectsWithFieldValuesContext(Options(gateway));

        var project = Assert.Single(await context.Projects.ToListAsync());

        Assert.Same(owner, project.Owner);
        Assert.Same(department, project.Department);
        Assert.Same(website, project.Website);
        Assert.Same(reviewers, project.Reviewers);
        Assert.Same(topics, project.Topics);
        Assert.Equal(
            """<View Scope="Recursive"><ViewFields><FieldRef Name="ID" /><FieldRef Name="owshiddenversion" /><FieldRef Name="Title" /><FieldRef Name="Owner" /><FieldRef Name="Department" /><FieldRef Name="Website" /><FieldRef Name="Reviewers" /><FieldRef Name="Topics" /></ViewFields><RowLimit Paged="TRUE">5000</RowLimit></View>""",
            Assert.Single(gateway.CamlRequests).ViewXml);
    }

    private static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Projects.CustomerSiteUrl))
            .UseGateway(gateway);

    public sealed class Project
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public IFieldUserValue? Owner { get; set; }
        public IFieldTaxonomyValue? Department { get; set; }
        public IFieldUrlValue? Website { get; set; }
        public IFieldValueCollection? Reviewers { get; set; }
        public IFieldValueCollection? Topics { get; set; }
    }

    private sealed class ProjectsWithFieldValuesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Project> Projects { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<Project>()
                .ToList("Lists/Projects")
                .InSiteRole("CustomerSite");
    }

    /// <summary>
    /// A Person value as PnP.Core returns it from a CAML query: id, display name and email. PnP.Core's own
    /// <see cref="FieldUserValue"/> sets those only internally, so tests use this stub.
    /// </summary>
    private sealed class StubUser(int lookupId, string lookupValue, string email) : IFieldUserValue
    {
        public IField Field { get; set; } = null!;
        public int LookupId { get; set; } = lookupId;
        public string LookupValue { get; } = lookupValue;
        public bool IsSecretFieldValue => false;
        public ISharePointPrincipal Principal { get; set; } = null!;
        public string Email { get; } = email;
        public string Title => throw new NotSupportedException("Not returned by a CAML query.");
        public string Sip => throw new NotSupportedException("Not returned by a CAML query.");
        public string Picture => throw new NotSupportedException("Not returned by a CAML query.");
    }
}
