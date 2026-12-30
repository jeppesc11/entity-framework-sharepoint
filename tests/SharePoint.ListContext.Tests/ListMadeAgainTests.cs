using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Time.Testing;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A List that is deleted and made again at the same address has another id, and so has the one that gets the title of another. The library keeps the ids of the Lists for the process, so it
/// has to find out.
/// </summary>
public sealed class ListMadeAgainTests
{
    private const string Query = "_vti_bin/client.svc/ProcessQuery";

    private static readonly string NotesAreMissing =
        $"List Lists/Notes of Entity 'Note' (Site Role CustomerSite) does not exist on Site {Notes.CustomerSiteUrl}, or whoever is signed in may have no access to it.";

    private readonly FakeSharePointGateway _gateway;
    private readonly FakeTimeProvider _clock = new(DateTimeOffset.UtcNow);
    private FakeSharePointGateway.FakeList _notes;

    public ListMadeAgainTests()
    {
        (_gateway, _notes) = Notes.Fake();
        _notes.Row(1, ("Title", "Old"), ("Amount", 1.0), ("owshiddenversion", 1));
    }

    /// <summary>Each way to run a query, and the title that it finds of the note it asks for.</summary>
    public static TheoryData<string, bool> Runs()
    {
        var runs = new TheoryData<string, bool>();
        foreach (var how in Titles.Keys)
        {
            runs.Add(how, true);
            runs.Add(how, false);
        }

        return runs;
    }

    private static readonly Dictionary<string, Func<NotesContext, Task<string?>>> Titles = new()
    {
        ["ToListAsync"] = async context => Assert.Single(await context.Notes.ToListAsync()).Title,
        ["ToArrayAsync"] = async context => Assert.Single(await context.Notes.ToArrayAsync()).Title,
        ["ToDictionaryAsync"] = async context => Assert.Single(await context.Notes.ToDictionaryAsync(note => note.Id)).Value.Title,
        ["FirstAsync"] = async context => (await context.Notes.FirstAsync()).Title,
        ["FirstOrDefaultAsync"] = async context => (await context.Notes.FirstOrDefaultAsync())?.Title,
        ["SingleAsync"] = async context => (await context.Notes.SingleAsync()).Title,
        ["SingleOrDefaultAsync"] = async context => (await context.Notes.SingleOrDefaultAsync())?.Title,
        ["AnyAsync"] = async context => await context.Notes.AnyAsync() ? "New" : null,
        ["FindAsync"] = async context => (await context.Notes.FindAsync(1))?.Title,
        ["Select"] = async context => Assert.Single(await context.Notes.Select(note => note.Title).ToListAsync()),
        ["AsAsyncEnumerable"] = async context => Assert.Single(await StreamAsync(context.Notes)).Title,
    };

    [Theory]
    [MemberData(nameof(Runs))]
    public async Task The_next_query_returns_the_items_of_the_new_List(string how, bool inTheSameListContext)
    {
        await using var before = Context();
        await before.Notes.ToListAsync();
        MakeNotesAgain();

        await using var next = inTheSameListContext ? before : Context();

        Assert.Equal("New", await Titles[how](next));
        Assert.Equal("New", await Titles[how](next));
        Assert.Equal(2, _gateway.ResolveRequests.Count());
    }

    /// <summary>What SharePoint joined of the old List it does not join of the new one, whose titles have several lines. So the query has to be planned again.</summary>
    [Fact]
    public async Task The_query_goes_by_the_columns_of_the_new_List()
    {
        var comments = _gateway.ListAt("Lists/NoteComments");
        await using var context = Context();
        await context.Comments.Include(comment => comment.Note).ToListAsync();
        Assert.DoesNotContain(_gateway.CamlRequests, request => request.ListId == _notes.Id);

        _gateway.DeleteList(comments);
        _gateway.DeleteList(_notes);
        _gateway.AddList(Notes.CustomerSiteUrl, "Lists/NoteComments").Column("Title", FieldType.Text).Column("CommentNote", FieldType.Lookup)
            .Row(1, ("Title", "C"), ("CommentNote", new FieldLookupValue(1)));
        _gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes").Column("Title", FieldType.Note).Column("Amount", FieldType.Number)
            .Row(1, ("Title", "New"), ("Amount", 2.0));

        var comment = Assert.Single(await context.Comments.Include(c => c.Note).ToListAsync());

        Assert.Equal(("C", "New"), (comment.Title, comment.Note?.Title));
    }

    /// <summary>It starts over once, however many of its Lists were made again, and on however many Sites.</summary>
    [Fact]
    public async Task A_query_on_several_Sites_finds_all_the_Lists_that_were_made_again()
    {
        var (gateway, engagements, clients, _) = Engagements.Fake();
        engagements.Row(1, ("Title", "E"), ("ClientNumber", "1"));
        clients.Row(1, ("Title", "Old"), ("ClientNumber", "1"));
        await using var context = Engagements.Context(gateway);
        await context.Engagements.Include(e => e.Client).ToListAsync();

        gateway.DeleteList(engagements);
        gateway.DeleteList(clients);
        gateway.AddList(Engagements.CustomerSiteUrl, "Lists/Engagements")
            .Column("Title", FieldType.Text).Column("ClientNumber", FieldType.Text).Column("LedgerNumber", FieldType.Number)
            .Row(1, ("Title", "F"), ("ClientNumber", "2"));
        gateway.AddList(Engagements.HubUrl, "Lists/Clients")
            .Column("Title", FieldType.Text).Column("ClientNumber", FieldType.Text).Column("Revenue", FieldType.Number)
            .Row(7, ("Title", "New"), ("ClientNumber", "2"));

        var engagement = Assert.Single(await context.Engagements.Include(e => e.Client).ToListAsync());

        Assert.Equal(("F", 7, "New"), (engagement.Title, engagement.Client?.Id, engagement.Client?.Title));
    }

    [Fact]
    public async Task Queries_that_fail_at_the_same_time_all_find_the_new_List()
    {
        await using var before = Context();
        await before.Notes.ToListAsync();
        MakeNotesAgain();
        var contexts = Enumerable.Range(0, 20).Select(_ => Context()).ToList();

        var found = await Task.WhenAll(contexts.Select(context => context.Notes.ToListAsync()));

        Assert.All(found, notes => Assert.Equal("New", Assert.Single(notes).Title));
        await Task.WhenAll(contexts.Select(context => context.DisposeAsync().AsTask()));
    }

    /// <summary>The caller of <c>ToListAsync</c> has got nothing yet, so the query can start over, with no item twice.</summary>
    [Fact]
    public async Task A_List_that_is_made_again_while_its_items_are_read_gives_those_of_the_new_one_alone()
    {
        _notes.Row(2, ("Title", "Old"), ("Amount", 1.0)).PageSize = 1;
        using var log = new RecordingLoggerProvider();
        await using var context = Notes.Context(_gateway, LoggerFactory.Create(logging => logging.AddProvider(log)));
        _gateway.OnCamlQuery = request =>
        {
            if (request.PagingInfo is not null)
            {
                MakeNotesAgain();
            }
        };

        Assert.Equal("New", Assert.Single(await context.Notes.ToListAsync()).Title);
        Assert.Contains(log.Entries, entry => entry.Message.EndsWith("Requests sent: 3. Items: 1.", StringComparison.Ordinal));
    }

    [Fact]
    public async Task A_query_that_has_returned_items_already_fails_and_says_why()
    {
        _notes.Row(2, ("Title", "Old"), ("Amount", 1.0)).PageSize = 1;
        await using var context = Context();
        var items = context.Notes.AsAsyncEnumerable().GetAsyncEnumerator();
        Assert.True(await items.MoveNextAsync());
        MakeNotesAgain();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(async () => await items.MoveNextAsync());
        await items.DisposeAsync();

        Assert.Equal(
            $"List Lists/Notes of Entity 'Note' (Site Role CustomerSite) on Site {Notes.CustomerSiteUrl} was deleted and made again while a query read it. " +
            "The items that the query has returned are from the List before. Run the query again.",
            error.Message);
        Assert.Equal("New", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    [Fact]
    public async Task A_refusal_for_any_other_reason_is_passed_on_and_the_query_not_sent_again()
    {
        var refusal = PnPCoreQueryRefusalsTests.Csom(-2130575340, "Microsoft.SharePoint.SPException");
        await using var context = Context();
        await context.Notes.ToListAsync();
        _notes.RefusesQuery = _ => refusal;

        Assert.Same(refusal, await Assert.ThrowsAnyAsync<PnPException>(() => context.Notes.ToListAsync()));
        Assert.Same(refusal, await Assert.ThrowsAnyAsync<PnPException>(() => StreamAsync(context.Notes)));
        Assert.Equal(3, _gateway.CamlRequests.Count());
    }

    [Fact]
    public async Task When_the_Lists_cannot_be_looked_up_again_the_refusal_is_passed_on()
    {
        var refusal = PnPCoreQueryRefusalsTests.Csom(-2130575340, "Microsoft.SharePoint.SPException");
        await using var context = Notes.Context(_gateway);
        await context.Notes.ToListAsync();
        _notes.RefusesQuery = _ => refusal;
        _gateway.FailNextResolve = true;

        Assert.Same(refusal, await Assert.ThrowsAnyAsync<PnPException>(() => context.Notes.ToListAsync()));
    }

    /// <summary>It proves that the List is there.</summary>
    [Fact]
    public async Task A_refusal_for_a_threshold_looks_for_no_List()
    {
        await using var context = Context();
        await context.Notes.ToListAsync();
        _notes.FailsOverThreshold = _ => true;

        await Assert.ThrowsAsync<ListViewThresholdException>(() => context.Notes.ToListAsync());

        Assert.Single(_gateway.ResolveRequests);
    }

    [Fact]
    public async Task A_List_that_is_gone_is_named_by_its_address_and_found_once_it_is_made_again()
    {
        await using var context = Context();
        await context.Notes.ToListAsync();
        _gateway.DeleteList(_notes);

        var first = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        var second = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());
        MakeNotesAgain();

        Assert.Equal([NotesAreMissing, NotesAreMissing], [first.Message, second.Message]);
        Assert.Equal("New", Assert.Single(await context.Notes.ToListAsync()).Title);
    }

    /// <summary>The changes name items of the old List by their ids, so what becomes of them is for the application to say.</summary>
    [Fact]
    public async Task Changes_fail_and_the_next_save_goes_to_the_new_List()
    {
        await using var context = Context();
        var old = Assert.Single(await context.Notes.ToListAsync());
        MakeNotesAgain();
        var added = new Note { Title = "Added" };
        context.Notes.Add(added);
        context.Notes.Update(old);

        var error = await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        Assert.Equal([ChangeOutcome.Failed, ChangeOutcome.Failed], error.Changes.Select(change => change.Outcome));
        Assert.Single(_notes.Rows);

        context.DiscardPendingChange(old);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["New", "Added"], _notes.Rows.Select(row => row.Values["Title"]));
    }

    [Fact]
    public async Task The_next_save_goes_to_the_new_List_also_when_the_library_has_found_out_before_it_sent_anything()
    {
        _notes.Columns[0] = new("Title", FieldType.Choice) { Choices = ["Old"] };
        await using var context = Context();
        await context.Notes.ToListAsync();
        MakeNotesAgain();
        context.Notes.Add(new Note { Title = "Added" }); // The kept columns refuse it, so they are read again.

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());
        Assert.Equal(NotesAreMissing, error.Message);
        Assert.Empty(_gateway.WriteBatches);
        Assert.Equal(1, await context.SaveChangesAsync());
        Assert.Equal(["New", "Added"], _notes.Rows.Select(row => row.Values["Title"]));
    }

    /// <summary>Its status says that the item is there, and so is its List.</summary>
    [Fact]
    public async Task A_Version_Conflict_looks_for_no_List()
    {
        await using var context = Context();
        var note = Assert.Single(await context.Notes.ToListAsync());
        await using (var other = Context())
        {
            var same = Assert.Single(await other.Notes.ToListAsync());
            other.Notes.Update(same);
            await other.SaveChangesAsync();
        }

        context.Notes.Update(note);
        Assert.True(Assert.Single((await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync())).Changes).IsVersionConflict);
        await context.Notes.ToListAsync();

        Assert.Single(_gateway.ResolveRequests);
    }

    /// <summary>
    /// Such as an import that leaves it to a unique column to refuse what is there already, or an update of many items of which some are refused. SharePoint answers every kind of change with
    /// 404 and one code if the List is gone, and one of an item that is gone with others (verified on a tenant).
    /// </summary>
    [Theory]
    [InlineData(ChangeKind.Add, 404, "-2130575322, Microsoft.SharePoint.SPException", true)]
    [InlineData(ChangeKind.Update, 404, "-2130575322, Microsoft.SharePoint.SPException", true)]
    [InlineData(ChangeKind.Recycle, 404, "-2130575322, Microsoft.SharePoint.SPException", true)]
    [InlineData(ChangeKind.Delete, 404, "-2130575322, Microsoft.SharePoint.SPException", true)]
    [InlineData(ChangeKind.Add, 400, "-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", false)]
    [InlineData(ChangeKind.Add, 403, "-2147024891, System.UnauthorizedAccessException", false)]
    [InlineData(ChangeKind.Add, 404, "-2130575338, System.ArgumentException", false)]
    [InlineData(ChangeKind.Update, 400, "-2130575169, Microsoft.SharePoint.SPDuplicateValuesFoundException", false)]
    [InlineData(ChangeKind.Update, 400, "-2147467261, System.ArgumentNullException", false)]
    [InlineData(ChangeKind.Update, 404, "-2130575338, System.ArgumentException", false)]
    [InlineData(ChangeKind.Recycle, 400, "-2147024809, System.ArgumentException", false)]
    [InlineData(ChangeKind.Delete, 404, "-2130575338, System.ArgumentException", false)]
    public async Task Only_after_a_change_that_failed_since_the_List_is_gone_is_it_looked_up_again(ChangeKind kind, int status, string code, bool isLookedUp)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","FileSystemObjectType":0,"Id":1,"Title":"A","owshiddenversion":3}""";
        await using var context = sharePoint.CreateListContext();
        var note = Assert.Single(await context.Notes.ToListAsync());
        switch (kind)
        {
            case ChangeKind.Add:
                context.Notes.Add(new Note { Title = "a" });
                break;
            case ChangeKind.Update:
                context.Notes.Update(note);
                break;
            default:
                context.Notes.Remove(note, permanently: kind == ChangeKind.Delete);
                break;
        }

        sharePoint.Answer = _ => ((HttpStatusCode)status, HttpSharePoint.Error(code, "Refused."));
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        sharePoint.Sent.Clear();
        await context.Notes.ToListAsync();

        Assert.Equal(isLookedUp ? ["_api/web/getlist('/sites/a/Lists/Notes')", "_vti_bin/client.svc/ProcessQuery"] : ["_vti_bin/client.svc/ProcessQuery"], sharePoint.Sent);
    }

    [Fact]
    public async Task A_query_or_a_save_after_a_validation_finds_the_Lists_that_this_found()
    {
        await using var context = Context();
        await context.Notes.ToListAsync();
        MakeNotesAgain();

        await context.ValidateModelAsync();
        var requests = _gateway.Requests.Count;
        context.Notes.Add(new Note { Title = "Added" });
        await context.SaveChangesAsync();
        var found = await context.Notes.ToListAsync();

        Assert.Equal(["New", "Added"], found.Select(note => note.Title));
        Assert.Equal(requests + 2, _gateway.Requests.Count);
    }

    /// <summary>As when a List is renamed, and another gets its title. SharePoint finds the old one by its id all the same, without an error.</summary>
    [Fact]
    public async Task A_title_leads_to_the_List_that_has_it_once_the_ids_are_too_old()
    {
        var gateway = new FakeSharePointGateway();
        var renamed = gateway.AddList(Notes.CustomerSiteUrl, "Lists/Tasks", "Tasks").Column("Title", FieldType.Text).Row(1, ("Title", "Old"));
        await using var context = new TitledContext(new ListContextOptions()
            .BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway).UseClock(_clock).KeepListSchemasFor(TimeSpan.FromMinutes(5)));
        await context.Tasks.ToListAsync();
        renamed.Title = "Tasks of last year";
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/Tasks2", "Tasks").Column("Title", FieldType.Text).Row(1, ("Title", "New"));

        _clock.Advance(TimeSpan.FromMinutes(5) - TimeSpan.FromSeconds(1));
        Assert.Equal("Old", Assert.Single(await context.Tasks.ToListAsync()).Title);
        _clock.Advance(TimeSpan.FromSeconds(1));

        Assert.Equal("New", Assert.Single(await context.Tasks.ToListAsync()).Title);
    }

    private static readonly Dictionary<string, Action<ListSet<TitledTask>, TitledTask>> Changes = new()
    {
        ["Update"] = (tasks, task) => tasks.Update(task, t => t.Title),
        ["Update of every column"] = (tasks, task) => tasks.Update(task),
        ["Update that overwrites"] = (tasks, task) => tasks.Update(task, t => t.Title, overwrite: true),
        ["Remove"] = (tasks, task) => tasks.Remove(task),
        ["Permanent Remove"] = (tasks, task) => tasks.Remove(task, permanently: true),
    };

    /// <summary>Each way to change an item, whether its List was deleted and made again or another has its title now, and how the application came by the object.</summary>
    public static TheoryData<string, bool, string> ChangesOfAnItemOfTheListBefore()
    {
        var changes = new TheoryData<string, bool, string>();
        foreach (var (how, isMadeAgain, from) in Changes.Keys.SelectMany(how => new[] { true, false }.SelectMany(again => new[] { "a query", "an Add", "an Update" }.Select(from => (how, again, from)))))
        {
            changes.Add(how, isMadeAgain, from);
        }

        changes.Add("Update that overwrites", true, "a Select");
        changes.Add("Remove", false, "a Select");
        return changes;
    }

    /// <summary>Its id and its version are those of somebody else's item there, so SharePoint would carry the change out, and no error would tell.</summary>
    [Theory]
    [MemberData(nameof(ChangesOfAnItemOfTheListBefore))]
    public async Task An_object_of_the_List_before_never_changes_an_item_of_the_one_that_has_its_name_now(string how, bool isMadeAgain, string from)
    {
        var gateway = new FakeSharePointGateway();
        var before = AddTasks("Lists/Tasks", "Last year", version: from == "an Update" ? 1 : 2);
        await using var context = new TitledContext(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway).UseClock(_clock));
        var task = from switch
        {
            "a Select" => await context.Tasks.Select(t => new TitledTask { Id = t.Id, Title = t.Title }).SingleAsync(),
            "an Add" => new TitledTask { Title = "Added" },
            _ => await context.Tasks.SingleAsync(),
        };
        if (from == "an Add")
        {
            context.Tasks.Add(task);
        }
        else if (from == "an Update")
        {
            context.Tasks.Update(task);
        }

        await context.SaveChangesAsync();
        if (isMadeAgain)
        {
            gateway.DeleteList(before);
        }
        else
        {
            before.Title = "Tasks of last year";
        }

        var now = AddTasks("Lists/Tasks2", "This year", version: from == "an Add" ? 1 : 2, id: task.Id);
        _clock.Advance(ListContextOptions.DefaultSchemaLifetime);
        var batches = gateway.WriteBatches.Count();
        Changes[how](context.Tasks, task);

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Same(task, error.Entity);
        Assert.Null(error.PropertyName);
        Assert.Contains(
            $"TitledTask item {task.Id} in List title 'Tasks' on Site {Notes.CustomerSiteUrl}: this List Context read or saved the object as an item of another List, which the List that is " +
            "there now has replaced. The item with this id may be another there, so read the item again, and change that object. Nothing was sent. ",
            error.Message);
        Assert.EndsWith("call DiscardPendingChange(entity) first.", error.Message);
        Assert.Equal(batches, gateway.WriteBatches.Count());
        Assert.Equal("This year", Assert.Single(now.Rows).Values["Title"]);

        // What the error says to do.
        context.DiscardPendingChange(task);
        Changes[how](context.Tasks, await context.Tasks.SingleAsync());
        Assert.Equal(1, await context.SaveChangesAsync());

        FakeSharePointGateway.FakeList AddTasks(string url, string title, int version, int id = 1) =>
            gateway.AddList(Notes.CustomerSiteUrl, url, "Tasks").Column("Title", FieldType.Text).Row(id, ("Title", title), ("owshiddenversion", version));
    }

    /// <summary>A new object belongs to no List yet, and one that was an item of the List before is a new one of this List once it is added to it.</summary>
    [Fact]
    public async Task An_object_of_the_List_before_can_be_added_to_the_new_one_and_updated_there()
    {
        await using var context = Context();
        var note = Assert.Single(await context.Notes.ToListAsync());
        MakeNotesAgain();
        await context.ValidateModelAsync();

        note.Id = 0;
        context.Notes.Add(note);
        await context.SaveChangesAsync();
        note.Title = "Old, but here";
        context.Notes.Update(note);
        await context.SaveChangesAsync();

        Assert.Equal(["New", "Old, but here"], _notes.Rows.Select(row => row.Values["Title"]));
    }

    /// <summary>The first save finds out, since SharePoint has no such List any more. The next would go to the new one.</summary>
    [Fact]
    public async Task A_change_that_failed_since_its_List_is_gone_is_refused_by_the_next_save()
    {
        await using var context = Context();
        var note = Assert.Single(await context.Notes.ToListAsync());
        MakeNotesAgain();
        context.Notes.Remove(note);
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => context.SaveChangesAsync());

        Assert.Same(note, error.Entity);
        Assert.Equal("New", Assert.Single(_notes.Rows).Values["Title"]);
    }

    /// <summary>Another List gets the title while the answer about the ids is on its way. That finds the old one, and the next to ask the new one.</summary>
    [Fact]
    public async Task An_answer_about_the_ids_that_comes_late_does_not_bring_the_old_List_back()
    {
        var gateway = new FakeSharePointGateway();
        var renamed = gateway.AddList(Notes.CustomerSiteUrl, "Lists/Tasks", "Tasks").Column("Title", FieldType.Text).Row(1, ("Title", "Old"));
        var late = new AnswersLate(gateway.ForAnotherListContext());
        await using var first = Titled(late);
        await using var second = Titled(gateway.ForAnotherListContext());
        var validates = first.ValidateModelAsync();
        renamed.Title = "Tasks of last year";
        gateway.AddList(Notes.CustomerSiteUrl, "Lists/Tasks2", "Tasks").Column("Title", FieldType.Text).Row(1, ("Title", "New"));
        _clock.Advance(TimeSpan.FromSeconds(1));
        await second.ValidateModelAsync();
        Assert.Equal("New", Assert.Single(await second.Tasks.ToListAsync()).Title);

        late.Arrives.SetResult();
        await validates;

        Assert.Equal("New", Assert.Single(await second.Tasks.ToListAsync()).Title);
        Assert.Equal("New", Assert.Single(await first.Tasks.ToListAsync()).Title);

        TitledContext Titled(ISharePointGateway over) => new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(over).UseClock(_clock));
    }

    /// <summary>One Entity names it by its address and one by its title. SharePoint has refused it by its id, which both have.</summary>
    [Fact]
    public async Task After_a_change_has_failed_the_next_save_goes_to_the_new_List_whichever_way_an_Entity_names_it()
    {
        await using var context = TwoNames();
        await context.ByAddress.ToListAsync();
        await context.ByTitle.ToListAsync();
        MakeNotesAgain("Notes");
        context.ByAddress.Add(new NoteByAddress { Title = "a" });
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());

        await context.SaveChangesAsync();
        context.ByTitle.Add(new NoteByTitle { Title = "b" });
        await context.SaveChangesAsync();

        Assert.Equal(["New", "a", "b"], _notes.Rows.Select(row => row.Values["Title"]));
    }

    /// <summary>Only the one name is looked up, by a List Context with a model that has no other.</summary>
    [Fact]
    public async Task Once_a_List_is_found_to_be_another_by_one_name_a_save_by_the_other_goes_to_the_new_one_too()
    {
        await using var context = TwoNames();
        await context.ByAddress.ToListAsync();
        await context.ByTitle.ToListAsync();
        MakeNotesAgain("Notes");
        await using var byAddress = Context();
        await byAddress.ValidateModelAsync();

        context.ByTitle.Add(new NoteByTitle { Title = "b" });
        await context.SaveChangesAsync();

        Assert.Equal(["New", "b"], _notes.Rows.Select(row => row.Values["Title"]));
    }

    /// <summary>As when a Site is set up again while the first page of the application is on its way. Of two queries at once, one finds the ids for both.</summary>
    [Fact]
    public async Task A_List_that_is_made_again_before_a_first_query_has_read_its_columns_is_found()
    {
        var idsCome = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var columnsCome = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        FakeSharePointGateway[] gateways = [_gateway.ForAnotherListContext(), _gateway.ForAnotherListContext()];
        foreach (var gateway in gateways)
        {
            (gateway.ResolvesListsAfter, gateway.LoadsSchemaAfter) = (idsCome.Task, columnsCome.Task);
        }

        await using var first = Context(gateways[0]);
        await using var second = Context(gateways[1]);
        var queries = new[] { first.Notes.ToListAsync(), second.Notes.ToListAsync() };
        idsCome.SetResult();
        await UntilAsync(() => _gateway.ResolveRequests.Any());
        MakeNotesAgain();
        columnsCome.SetResult();

        Assert.All(await Task.WhenAll(queries), found => Assert.Equal("New", Assert.Single(found).Title));
    }

    /// <summary>
    /// PnP.Core reads by a List that it has loaded, so SharePoint is asked for the items of the one that is gone, and refuses. A List Context without it looks for it among the Lists of the
    /// Site first. SharePoint says "List does not exist" (verified on a tenant), but nothing goes by its words.
    /// </summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Over_PnP_Core_the_next_query_returns_the_items_of_the_new_List(bool hasItLoaded)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var before = sharePoint.CreateListContext();
        await before.Notes.ToListAsync();
        GiveAnotherList(sharePoint, isThere: true);
        await using var context = hasItLoaded ? before : sharePoint.CreateListContext();

        Assert.Equal("B", Assert.Single(await context.Notes.ToListAsync()).Title);
        sharePoint.Sent.Clear();
        Assert.Equal("B", Assert.Single(await context.Notes.ToListAsync()).Title);
        Assert.Equal(["_vti_bin/client.svc/ProcessQuery"], sharePoint.Sent);
    }

    /// <summary>
    /// PnP.Core asks for items by the ids of the Site, the Web and the List, and has the first two from when a connection was opened. With a List made again, the Site may have been set up
    /// again as a whole, as happens in development and in tests. That is seen by the first to come, and holds for those too who have had it open all the while.
    /// </summary>
    [Fact]
    public async Task Over_PnP_Core_a_Site_that_is_set_up_again_is_asked_by_the_id_that_it_has_now()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var open = sharePoint.CreateListContext();
        await using var alsoOpen = sharePoint.CreateListContext();
        await open.Notes.ToListAsync();
        await alsoOpen.Notes.ToListAsync();
        GiveAnotherList(sharePoint, isThere: true);
        var (web, alone) = (Guid.NewGuid(), sharePoint.AnswerAlone);
        sharePoint.AnswerAlone = path => path.EndsWith("/_api/Web", StringComparison.Ordinal)
            ? (HttpStatusCode.OK, WebWith(web, timeZone: 93))
            : alone(path);

        sharePoint.Sent.Clear();

        await open.Notes.ToListAsync();
        Assert.Contains($":web:{web}:list:", sharePoint.SentAs.Last().Body);
        Assert.Equal([Query, "_api/$batch", "_api/Web", "_api/Site", "_api/web/lists", Query], sharePoint.Sent);

        sharePoint.Sent.Clear();
        await alsoOpen.Notes.ToListAsync();
        Assert.Contains($":web:{web}:list:", sharePoint.SentAs.Last().Body);
        Assert.Equal(["_api/web/lists", Query], sharePoint.Sent);

        await using var another = sharePoint.CreateListContext();
        await another.Notes.ToListAsync();
        Assert.Contains($":web:{web}:list:", sharePoint.SentAs.Last().Body);
    }

    /// <summary>A date-only column holds its days in the time zone of the Site, and a query asks for that without waiting for its turn.</summary>
    [Fact]
    public async Task Over_PnP_Core_a_Site_that_is_set_up_again_has_the_time_zone_that_it_has_now()
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        var gateway = sharePoint.CreateGateway();
        using var connection = await gateway.ConnectAsync(HttpSharePoint.Site, CancellationToken.None);
        var before = await gateway.GetTimeZoneAsync(HttpSharePoint.Site, CancellationToken.None);
        sharePoint.AnswerAlone = path => path.EndsWith("/_api/Web", StringComparison.Ordinal) ? (HttpStatusCode.OK, WebWith(Guid.NewGuid(), timeZone: 3)) : null;

        gateway.Forget(HttpSharePoint.Site);

        var day = new DateOnly(2026, 1, 15);
        Assert.Equal(new DateTime(2026, 1, 15, 0, 0, 0, DateTimeKind.Utc), before.StartOf(day));
        var now = await gateway.GetTimeZoneAsync(HttpSharePoint.Site, CancellationToken.None);
        Assert.Equal(new DateTime(2026, 1, 14, 23, 0, 0, DateTimeKind.Utc), now.StartOf(day)); // As in Copenhagen.
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task Over_PnP_Core_a_List_that_is_gone_is_named_by_its_address(bool hasItLoaded)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts());
        await using var before = sharePoint.CreateListContext();
        await before.Notes.ToListAsync();
        GiveAnotherList(sharePoint, isThere: false);
        await using var context = hasItLoaded ? before : sharePoint.CreateListContext();

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.Notes.ToListAsync());

        Assert.Equal(NotesAreMissing.Replace(Notes.CustomerSiteUrl, HttpSharePoint.Site.ToString()), error.Message);
    }

    /// <summary>
    /// It has had the columns of all the Lists of the Site since it opened it, and first saves to this one long after. In the meantime another List Context has found the Lists again.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task A_List_Context_that_was_open_all_the_while_refuses_a_choice_that_was_taken_away_from_a_List_it_first_uses_now(bool wasFoundAgainByAnother)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services => services.AddSingleton(new PnPCoreMetadataScope(_clock))));
        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Choice) { Choices = ["Idea", "Draft"] }, new("Amount", FieldType.Number));
        await using var open = sharePoint.CreateListContext(options => options.UseClock(_clock));
        await open.Comments.ToListAsync();

        ReusedConnectionTests.GiveNotes(sharePoint, new("Title", FieldType.Choice) { Choices = ["Idea"] }, new("Amount", FieldType.Number));
        _clock.Advance(TimeSpan.FromMinutes(30));
        if (wasFoundAgainByAnother)
        {
            await using var site = sharePoint.CreateListContext(options => options.UseClock(_clock).BindSiteRole("CustomerSite", new Uri("https://contoso.sharepoint.com/sites/b")));
            await site.Comments.ToListAsync();
            await using var other = sharePoint.CreateListContext(options => options.UseClock(_clock));
            await other.Comments.ToListAsync();
        }

        open.Notes.Add(new Note { Title = "Draft" });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => open.SaveChangesAsync());
        Assert.Contains("not among the choices of Choice column 'Title': Idea.", error.Message);
    }

    /// <summary>
    /// Two connections are left from a minute ago, with the List as it was then. When the ids are too old, the List Context that gets the one finds the Lists again, and reads another List. The
    /// next gets the other connection, and must not take what that has for new. Nor may it if somebody has looked for the ids before that in vain.
    /// </summary>
    [Theory]
    [InlineData(null)]
    [InlineData(HttpStatusCode.InternalServerError)]
    [InlineData(HttpStatusCode.Forbidden)]
    public async Task A_connection_handed_on_from_before_the_ids_were_looked_up_again_does_not_bring_a_choice_back_that_was_taken_away(HttpStatusCode? firstAnswer)
    {
        await using var sharePoint = ReusedConnectionTests.Serving(HttpSharePoint.ForListContexts(services => services.AddSingleton(new PnPCoreMetadataScope(_clock))));
        GiveChoices("Idea", "Draft");
        await ReadNotesAsync(1);
        _clock.Advance(ListContextOptions.DefaultSchemaLifetime - TimeSpan.FromMinutes(1));
        await ReadNotesAsync(2);

        GiveChoices("Idea");
        _clock.Advance(TimeSpan.FromMinutes(1));
        await using var elsewhere = On("https://contoso.sharepoint.com/sites/b");
        await elsewhere.Comments.ToListAsync();
        if (firstAnswer is { } refusal)
        {
            var answer = sharePoint.Answer;
            sharePoint.Answer = request => (refusal, HttpSharePoint.Error("-1, System.Exception", "Refused."));
            await using var unlucky = On(HttpSharePoint.Site.ToString());
            await Assert.ThrowsAsync<InvalidOperationException>(() => unlucky.Comments.ToListAsync());
            sharePoint.Answer = answer;
        }

        await using var first = On(HttpSharePoint.Site.ToString());
        await first.Comments.ToListAsync();
        await using var next = On(HttpSharePoint.Site.ToString());
        next.Notes.Add(new Note { Title = "Draft" });

        var error = await Assert.ThrowsAsync<InvalidChangeException>(() => next.SaveChangesAsync());
        Assert.Contains("not among the choices of Choice column 'Title': Idea.", error.Message);

        NotesContext On(string site) => sharePoint.CreateListContext(options => options.UseClock(_clock).BindSiteRole("CustomerSite", new Uri(site)));

        void GiveChoices(params string[] choices)
        {
            HttpSharePoint.Field[] columns = [new("Title", FieldType.Choice) { Choices = choices }, new("Amount", FieldType.Number)];
            ReusedConnectionTests.GiveNotes(sharePoint, columns);
            sharePoint.AnswerAlone = _ => null;
            sharePoint.Lists[ReusedConnectionTests.NotesId] = HttpSharePoint.ListOf(ReusedConnectionTests.NotesId, columns);
            sharePoint.Lists[ReusedConnectionTests.CommentsId] = ReusedConnectionTests.Comments;
        }

        async Task ReadNotesAsync(int atOnce)
        {
            var contexts = Enumerable.Range(0, atOnce).Select(_ => On(HttpSharePoint.Site.ToString())).ToList();
            foreach (var context in contexts)
            {
                await context.Notes.ToListAsync();
            }

            foreach (var context in contexts)
            {
                await context.DisposeAsync();
            }
        }
    }

    /// <summary>The columns came along with the ids, so they are as old as those, whenever somebody first reads them.</summary>
    [Fact]
    public async Task Columns_that_were_first_used_late_are_read_again_when_the_ids_are()
    {
        await using var context = Context();
        await context.Comments.ToListAsync();
        _notes.Columns.RemoveAll(column => column.InternalName == "Title");
        _notes.Columns.Add(new ColumnSchema("Title", FieldType.Text) { Required = true });
        _clock.Advance(TimeSpan.FromMinutes(9));
        await context.Notes.ToListAsync();

        _clock.Advance(TimeSpan.FromMinutes(1));
        await context.Notes.ToListAsync();

        Assert.Equal([_notes.Id, _notes.Id], _gateway.SchemaRequests.Select(request => request.List.Id).Where(id => id == _notes.Id));
    }

    private void MakeNotesAgain(string? title = null)
    {
        _gateway.DeleteList(_notes);
        _notes = _gateway.AddList(Notes.CustomerSiteUrl, "Lists/Notes", title)
            .Column("Title", FieldType.Text)
            .Column("Amount", FieldType.Number)
            .Row(1, ("Title", "New"), ("Amount", 2.0));
    }

    /// <summary>The Web of the Site, as SharePoint gives it to PnP.Core.</summary>
    private static string WebWith(Guid id, int timeZone) => $$"""
        {"Id":"{{id}}","Url":"{{HttpSharePoint.Site}}","RegionalSettings":{"AM":"AM","DateFormat":0,"DateSeparator":"/","DecimalSeparator":".","TimeZone":{"Id":{{timeZone}} } } }
        """;

    /// <summary>Has SharePoint refuse the List it gave until now by its id, and give another at its address, or none.</summary>
    private static void GiveAnotherList(HttpSharePoint sharePoint, bool isThere)
    {
        var id = Guid.NewGuid();
        var another = HttpSharePoint.ListOf(id, new("Title", FieldType.Text), new("Amount", FieldType.Number));
        sharePoint.Lists[ReusedConnectionTests.CommentsId] = ReusedConnectionTests.Comments;
        if (isThere)
        {
            sharePoint.Lists[id] = another;
        }

        sharePoint.Answer = request =>
            request.Url.Contains("NoteComments", StringComparison.Ordinal) ? (HttpStatusCode.OK, ReusedConnectionTests.Comments)
            : isThere ? (HttpStatusCode.OK, another)
            : (HttpStatusCode.NotFound, HttpSharePoint.Error("-2130575322, System.IO.FileNotFoundException", "The list does not exist."));
        sharePoint.AnswerAlone = _ => null;
        sharePoint.RefusesQueriesWith = "List does not exist.";
        sharePoint.Arrives = url =>
        {
            // From when the Lists were looked up, queries are for the new one.
            if (isThere && url.EndsWith("$batch", StringComparison.Ordinal))
            {
                sharePoint.RefusesQueriesWith = null;
                sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":1,"Title":"B","Amount":2.5}""";
            }

            return Arrival.Whole;
        };
    }

    private NotesContext Context(FakeSharePointGateway? gateway = null) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(gateway ?? _gateway.ForAnotherListContext()).UseClock(_clock));

    /// <summary>With a List of notes that has a title too.</summary>
    private TwoNamesContext TwoNames()
    {
        MakeNotesAgain("Notes");
        return new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(Notes.CustomerSiteUrl)).UseGateway(_gateway.ForAnotherListContext()).UseClock(_clock));
    }

    private static async Task UntilAsync(Func<bool> isSo)
    {
        using var patience = new CancellationTokenSource(TimeSpan.FromSeconds(60));
        while (!isSo())
        {
            await Task.Delay(1, patience.Token);
        }
    }

    private static async Task<List<Note>> StreamAsync(ListSet<Note> notes)
    {
        var found = new List<Note>();
        await foreach (var note in notes.AsAsyncEnumerable())
        {
            found.Add(note);
        }

        return found;
    }

    /// <summary>A gateway over which SharePoint's answer about the ids of Lists is long on its way.</summary>
    private sealed class AnswersLate(ISharePointGateway inner) : ISharePointGateway
    {
        public TaskCompletionSource Arrives { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);

        public object MetadataScope => inner.MetadataScope;

        public TimeSpan LongestWait => inner.LongestWait;

        public ListSchema? FindSchemaAtHand(Uri site, ResolvedList list, ListSchema? kept) => inner.FindSchemaAtHand(site, list, kept);

        public void Forget(Uri site) => inner.Forget(site);

        public Task<IDisposable> ConnectAsync(Uri site, CancellationToken cancellationToken) => inner.ConnectAsync(site, cancellationToken);

        public async Task<IReadOnlyList<ResolvedList>> ResolveListsAsync(Uri site, IReadOnlyList<ListIdentity> lists, CancellationToken cancellationToken)
        {
            var answer = await inner.ResolveListsAsync(site, lists, cancellationToken);
            await Arrives.Task;
            return answer;
        }

        public Task<ListSchema?> LoadSchemaAsync(Uri site, ResolvedList list, bool again, ListSchema? kept, CancellationToken cancellationToken) =>
            inner.LoadSchemaAsync(site, list, again, kept, cancellationToken);

        public Task<IReadOnlyList<int?>> EnsureUsersAsync(Uri site, IReadOnlyList<string> names, CancellationToken cancellationToken) =>
            inner.EnsureUsersAsync(site, names, cancellationToken);

        public Task<SiteTimeZone> GetTimeZoneAsync(Uri site, CancellationToken cancellationToken) => inner.GetTimeZoneAsync(site, cancellationToken);

        public Task<CamlQueryPage> ExecuteCamlQueryAsync(CamlQueryRequest request, CancellationToken cancellationToken) => inner.ExecuteCamlQueryAsync(request, cancellationToken);

        public Task<IReadOnlyList<WriteResponse>> SendWriteBatchAsync(Uri site, IReadOnlyList<WriteRequest> requests, CancellationToken cancellationToken) =>
            inner.SendWriteBatchAsync(site, requests, cancellationToken);
    }

    public sealed class NoteByAddress
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class NoteByTitle
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class TwoNamesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<NoteByAddress> ByAddress { get; set; } = null!;
        public ListSet<NoteByTitle> ByTitle { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<NoteByAddress>().ToList("Lists/Notes").InSiteRole("CustomerSite");
            model.Entity<NoteByTitle>().ToListWithTitle("Notes").InSiteRole("CustomerSite");
        }
    }

    public sealed class TitledTask
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class TitledContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<TitledTask> Tasks { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model) =>
            model.Entity<TitledTask>().ToListWithTitle("Tasks").InSiteRole("CustomerSite");
    }
}
