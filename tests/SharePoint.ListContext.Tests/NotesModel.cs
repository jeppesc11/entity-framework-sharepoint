using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>A note with only Text and Number columns: the column types the first writes cover.</summary>
public sealed class Note
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public double? Amount { get; set; }
}

/// <summary>A comment on a note, through a lookup column with an id property.</summary>
public sealed class NoteComment
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public int? NoteId { get; set; }
    public Note? Note { get; set; }
}

public sealed class NotesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<Note> Notes { get; set; } = null!;
    public ListSet<NoteComment> Comments { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite");
        model.Entity<NoteComment>()
            .ToList("Lists/NoteComments")
            .InSiteRole("CustomerSite")
            .HasOne(c => c.Note).ViaLookup("CommentNote", c => c.NoteId);
    }
}

internal static class Notes
{
    public const string CustomerSiteUrl = "https://contoso.sharepoint.com/sites/customer-1";

    /// <summary>A fake serving the Notes List on the customer Site, with its schema and no rows.</summary>
    public static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList List) Fake()
    {
        var gateway = new FakeSharePointGateway();
        var list = gateway.AddList(CustomerSiteUrl, "Lists/Notes")
            .Column("Title", FieldType.Text)
            .Column("Amount", FieldType.Number);
        gateway.AddList(CustomerSiteUrl, "Lists/NoteComments")
            .Column("Title", FieldType.Text)
            .Column("CommentNote", FieldType.Lookup);
        return (gateway, list);
    }

    public static NotesContext Context(FakeSharePointGateway gateway, Microsoft.Extensions.Logging.ILoggerFactory? loggerFactory = null)
    {
        var options = new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl))
            .UseGateway(gateway);
        if (loggerFactory is not null)
        {
            options.UseLoggerFactory(loggerFactory);
        }

        return new NotesContext(options);
    }
}
