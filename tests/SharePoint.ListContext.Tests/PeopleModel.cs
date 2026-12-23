using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>An assignment with a Person column and a multi-person column, mapped to user ids.</summary>
public sealed class Assignment
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>The Person column Owner, by the user's id.</summary>
    public int? OwnerId { get; set; }

    /// <summary>The multi-person column Reviewers, by the users' ids.</summary>
    public IReadOnlyList<int>? Reviewers { get; set; }
}

public sealed class AssignmentsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Assignment> Assignments { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<Assignment>()
            .ToList("Lists/Assignments")
            .InSiteRole("CustomerSite")
            .HasColumnName(a => a.OwnerId, "Owner");
}

internal static class People
{
    public const string CustomerSiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    /// <summary>A fake serving the Assignments List on the customer Site, with its schema and no rows.</summary>
    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(CustomerSiteUrl, "Lists/Assignments")
            .Column("Title", FieldType.Text)
            .Column("Owner", FieldType.User)
            .Column("Reviewers", FieldType.User, allowsMultipleValues: true);
        return (gateway, list);
    }

    /// <summary>A person as a CAML query returns it.</summary>
    public static IFieldUserValue Person(int id) => new FieldUserValue(id);

    /// <summary>
    /// An empty Person or multi-person column as a CAML query returns it, verified on a tenant: a single person value
    /// with id -1, for a multi-person column too.
    /// </summary>
    public static IFieldUserValue Nobody() => new FieldUserValue(-1);

    /// <summary>Several people as a CAML query returns them.</summary>
    public static IFieldValueCollection Persons(params int[] ids) =>
        new FieldValueCollection(ids.Select(id => (IFieldValue)new FieldUserValue(id)));

    public static ListContextOptions Options(FakeSharePointGateway gateway) =>
        new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway);

    public static AssignmentsContext Context(FakeSharePointGateway gateway) => new(Options(gateway));
}

/// <summary>An assignment as v1 maps it: people as PnP.Core's person values, which can be read but not written.</summary>
public sealed class PersonValueAssignment
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IFieldUserValue? Owner { get; set; }
}

public sealed class PersonValueAssignmentsContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<PersonValueAssignment> Assignments { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<PersonValueAssignment>().ToList("Lists/Assignments").InSiteRole("CustomerSite");
}
