using System.Text.Json;

namespace SharePoint.Lists.Tests;

/// <summary>
/// What an application can make for its own tests, where SharePoint refuses or throttles nothing, and a save that it overrides. That it can do so with only what is public, the tests
/// of the guides show.
/// </summary>
public sealed class OwnTestsOfAnApplicationTests
{
    private static readonly Uri Site = new(Notes.CustomerSiteUrl);

    /// <summary>As ASP.NET Core writes JSON.</summary>
    private static readonly JsonSerializerOptions OfTheWeb = new(JsonSerializerDefaults.Web);

    [Theory]
    [InlineData(ChangeOutcome.Failed, 412, true)]
    [InlineData(ChangeOutcome.Failed, 404, false)]
    [InlineData(ChangeOutcome.NotSent, null, false)]
    [InlineData(ChangeOutcome.Unknown, null, false)]
    [InlineData(ChangeOutcome.Succeeded, null, false)]
    public void A_change_is_a_Version_Conflict_if_it_failed_with_status_412(ChangeOutcome outcome, int? status, bool isConflict)
    {
        var note = new Note { Id = 5 };
        var error = status is { } code ? new SharePointError(code, "-1, Some.Code", "Refused.") : null;

        var change = new ChangeResult(note, ChangeKind.Update, "Lists/Notes", Site, outcome, error);

        Assert.Equal(isConflict, change.IsVersionConflict);
        Assert.Same(note, change.Entity);
        Assert.Equal((ChangeKind.Update, "Lists/Notes", Site, outcome, error), (change.Kind, change.List, change.Site, change.Outcome, change.Error));
    }

    /// <summary>No item was read for it, so there is none to read again.</summary>
    [Theory]
    [InlineData(ChangeKind.Add, false)]
    [InlineData(ChangeKind.Update, true)]
    [InlineData(ChangeKind.Delete, true)]
    public void A_Save_Conflict_is_a_Version_Conflict_unless_the_change_is_an_Add(ChangeKind kind, bool isConflict)
    {
        var change = new ChangeResult(new Note(), kind, "Lists/Notes", Site, ChangeOutcome.Failed, new SharePointError(409, "-2130575305, Microsoft.SharePoint.SPException", "Save Conflict."));

        Assert.Equal(isConflict, change.IsVersionConflict);
        Assert.Equal(isConflict, change.ToString().Contains("the item changed since it was read", StringComparison.Ordinal));
        Assert.Contains("409 -2130575305", change.ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void A_change_that_failed_has_an_error_and_no_other_has_one()
    {
        var error = new SharePointError(412, null, "Changed.");
        ChangeResult Change(ChangeOutcome outcome, SharePointError? itsError) => new(new Note(), ChangeKind.Update, "Lists/Notes", Site, outcome, itsError);

        Assert.StartsWith("A change that Failed has an error", Assert.Throws<ArgumentException>(() => Change(ChangeOutcome.Failed, null)).Message);
        Assert.All(
            Enum.GetValues<ChangeOutcome>().Except([ChangeOutcome.Failed]),
            outcome => Assert.Contains($"the outcome of this one is {outcome}", Assert.Throws<ArgumentException>(() => Change(outcome, error)).Message));
    }

    /// <summary>A handler of the changes of any Entity goes by it, and its test makes one.</summary>
    [Fact]
    public void A_change_has_the_id_of_its_item_if_it_is_given_one()
    {
        var change = new ChangeResult(new Note(), ChangeKind.Update, "Lists/Notes", Site, ChangeOutcome.Unknown) { ItemId = 5 };

        Assert.Equal((5, $"Update of Note item 5 to List Lists/Notes on Site {Site}: Unknown"), (change.ItemId, change.ToString()));
        Assert.Null(new ChangeResult(new Note(), ChangeKind.Add, "Lists/Notes", Site, ChangeOutcome.NotSent).ItemId);
        Assert.True(typeof(ChangeResult).GetProperty(nameof(ChangeResult.ItemId))!.GetMethod!.IsPublic);
    }

    [Fact]
    public void The_exceptions_say_what_those_of_the_library_say()
    {
        var cause = new TimeoutException();
        var changes = new[] { new ChangeResult(new Note(), ChangeKind.Update, "Lists/Notes", Site, ChangeOutcome.Failed, new SharePointError(412, null, "Changed.")) };

        var save = new SaveChangesException(changes, cause);
        Assert.Equal(changes, save.Changes);
        Assert.Same(cause, save.InnerException);
        Assert.StartsWith("1 of 1 changes were not saved.", save.Message);
        Assert.EndsWith($"- Update of Note to List Lists/Notes on Site {Site}: Failed, Version Conflict: the item changed since it was read (412)", save.Message);

        var threshold = new ListViewThresholdException("Lists/Notes", Site, cause);
        Assert.Equal(("Lists/Notes", Site, cause), (threshold.List, threshold.Site, threshold.InnerException));
        Assert.StartsWith($"The query on List Lists/Notes on Site {Site} exceeds the list view threshold.", threshold.Message);

        var throttled = new ThrottledException(TimeSpan.FromSeconds(30), cause);
        Assert.Equal((TimeSpan.FromSeconds(30), cause), (throttled.RetryAfter, throttled.InnerException));
        Assert.Equal("SharePoint throttles the application. A request was given up. SharePoint asks to wait 30 seconds more.", throttled.Message);
        Assert.Null(new ThrottledException().RetryAfter);

        var note = new Note();
        var invalid = new InvalidChangeException(note, nameof(Note.Title), "No such title.");
        Assert.Same(note, invalid.Entity);
        Assert.Equal((nameof(Note.Title), "No such title."), (invalid.PropertyName, invalid.Message));
        Assert.Null(new InvalidChangeException(note, propertyName: null, "Two changes.").PropertyName);
    }

    [Fact]
    public void A_deviation_is_what_it_was_made_of_and_one_without_a_column_stops_more_than_Adds()
    {
        var column = new ModelDeviation("Lists/Notes", Site, "Approver", "Nobody approves.", stopsOnlyAdds: true);
        Assert.Equal((Site, "Lists/Notes", "Approver", true, "Nobody approves."), (column.Site, column.List, column.Column, column.StopsOnlyAdds, column.Message));

        Assert.Equal(column.Message, column.ToString());

        var list = new ModelDeviation("Lists/Notes", Site, column: null, "No notes.");
        Assert.Equal((null, false), (list.Column, list.StopsOnlyAdds));
        Assert.Throws<ArgumentException>(() => new ModelDeviation("Lists/Notes", Site, column: null, "No notes.", stopsOnlyAdds: true));
    }

    /// <summary>An overview of many Sites is mostly a web page, which gets it from an API.</summary>
    [Theory]
    [InlineData("Approver", true)]
    [InlineData(null, false)]
    public void A_deviation_that_is_sent_as_JSON_says_what_is_wrong_and_can_be_read_back(string? column, bool stopsOnlyAdds)
    {
        var sent = JsonSerializer.Serialize(new ModelDeviation("Lists/Notes", Site, column, "Nobody approves.", stopsOnlyAdds), OfTheWeb);

        Assert.Contains("\"message\":\"Nobody approves.\"", sent, StringComparison.Ordinal);
        var read = JsonSerializer.Deserialize<ModelDeviation>(sent, OfTheWeb)!;
        Assert.Equal(("Lists/Notes", Site, column, "Nobody approves.", stopsOnlyAdds), (read.List, read.Site, read.Column, read.Message, read.StopsOnlyAdds));
    }

    [Fact]
    public async Task An_override_of_SaveChangesAsync_that_calls_the_base_saves_as_before()
    {
        var (gateway, list) = Notes.Fake();
        await using var context = new CountingContext(
            new ListContextOptions().BindSiteRole("CustomerSite", Site).UseGateway(gateway));
        var note = new Note { Title = "New" };
        context.Notes.Add(note);

        ListContext asTheLibraryHasIt = context;
        Assert.Equal(1, await asTheLibraryHasIt.SaveChangesAsync());

        Assert.Equal(1, context.Saves);
        Assert.Equal("New", Assert.Single(list.Rows).Values["Title"]);
        Assert.Equal(list.Rows[0].Id, note.Id);

        list.RefusesChange = _ => new SharePointError(412, null, "Changed.");
        context.Notes.Update(note);
        Assert.True(Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes).IsVersionConflict);
    }

    /// <summary>An application's List Context that does something of its own at every save.</summary>
    private sealed class CountingContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Note> Notes { get; set; } = null!;

        public int Saves { get; private set; }

        public override Task<int> SaveChangesAsync(CancellationToken cancellationToken = default)
        {
            Saves++;
            return base.SaveChangesAsync(cancellationToken);
        }

        protected override void OnModelCreating(ListModelBuilder model) => model.Entity<Note>().ToList("Lists/Notes").InSiteRole("CustomerSite");
    }
}
