using System.Net;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Two Entities on one List that each name it in their own way, with PnP.Core over a stubbed connection: it keeps one object for each List in a batch, which the fake gateway does not
/// show. SharePoint finds a List by its address or its title, whatever the case, and by the address as the browser gives it too.
/// </summary>
public sealed class ListsWithSeveralNamesTests
{
    private const string Asks = "_vti_bin/client.svc/ProcessQuery";

    private static readonly Guid OtherId = new("55555555-5555-5555-5555-555555555555");

    /// <summary>What opening the Site takes, before its Lists are asked for.</summary>
    private static readonly string[] Opening = ["_api/Web", "_api/Site"];

    public static TheoryData<Names> TwoAddresses => [new OtherCase(), new OtherCaseFirst(), new Encoded(), new EncodedFirst()];

    public static TheoryData<Names> TwoTitles => [new OtherCaseInTitle()];

    public static TheoryData<Names> AddressAndTitle => [new TitleSecond(), new TitleFirst()];

    [Theory]
    [MemberData(nameof(TwoAddresses))]
    [MemberData(nameof(TwoTitles))]
    [MemberData(nameof(AddressAndTitle))]
    public async Task Both_can_be_queried_and_saved_also_in_one_save<TNames>(TNames _)
        where TNames : Names, new()
    {
        await using var sharePoint = Serving<TNames>();
        await using var context = Create<TNames>(sharePoint);

        Assert.Equal((1, "A", 2.5), Assert.Single((await context.Cases.ToListAsync()).Select(c => (c.Id, c.Title, c.Amount))));
        Assert.Equal((1, "A"), Assert.Single((await context.ShortCases.ToListAsync()).Select(c => (c.Id, c.Title))));
        context.Cases.Add(new SupportCase { Title = "B" });
        context.ShortCases.Add(new ShortCase { Title = "C" });
        await context.SaveChangesAsync();
        Assert.All(sharePoint.Batched.TakeLast(2), added => Assert.StartsWith(ItemsOf(ReusedConnectionTests.NotesId), added.Url));
    }

    /// <summary>The library knows that they are one List, so it asks for it once. PnP.Core sends the only request of a batch by itself.</summary>
    [Theory]
    [MemberData(nameof(TwoAddresses))]
    [MemberData(nameof(TwoTitles))]
    public async Task Two_addresses_or_titles_of_one_List_take_no_more_requests_than_one<TNames>(TNames _)
        where TNames : Names, new()
    {
        await using var sharePoint = Serving<TNames>();
        await using var context = Create<TNames>(sharePoint);

        await context.Cases.ToListAsync();
        await context.ShortCases.ToListAsync();

        Assert.Equal([.. Opening, sharePoint.Sent.ElementAt(2), Asks, Asks], sharePoint.Sent);
        Assert.Matches("/get(list|bytitle)\\(", sharePoint.Sent.ElementAt(2));
    }

    /// <summary>Only SharePoint knows whether they are one List, and PnP.Core keeps both answers if they do not come in one batch.</summary>
    [Theory]
    [MemberData(nameof(AddressAndTitle))]
    public async Task An_address_and_a_title_take_one_more_request_when_the_Site_is_opened<TNames>(TNames _)
        where TNames : Names, new()
    {
        await using var sharePoint = Serving<TNames>();
        await using (var first = Create<TNames>(sharePoint))
        {
            await first.Cases.ToListAsync();
            await first.ShortCases.ToListAsync();
        }

        Assert.Equal([.. Opening, .. sharePoint.Sent.Skip(2).Take(2), Asks, Asks], sharePoint.Sent);
        Assert.Equal(["_api/web/getlist('/sites/a/Lists/Support cases')", "_api/web/lists/getbytitle('Support cases')"], sharePoint.Sent.Skip(2).Take(2).Order(StringComparer.Ordinal));
        sharePoint.Sent.Clear();
        await using var next = Create<TNames>(sharePoint);
        await next.ShortCases.ToListAsync();
        Assert.Equal([Asks], sharePoint.Sent);
    }

    [Fact]
    public async Task A_title_that_no_List_has_leaves_the_List_with_an_address_usable()
    {
        await using var sharePoint = Serving<NoSuchTitle>();
        await using var context = Create<NoSuchTitle>(sharePoint);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ShortCases.ToListAsync());

        Assert.StartsWith("List title 'Closed cases' of Entity 'ShortCase' (Site Role Support) does not exist", error.Message);
        Assert.Single(await context.Cases.ToListAsync());
    }

    [Fact]
    public async Task Two_Lists_whose_addresses_begin_alike_stay_two()
    {
        await using var sharePoint = Serving<OtherList>();
        await using var context = Create<OtherList>(sharePoint);

        context.Cases.Add(new SupportCase { Title = "B" });
        context.ShortCases.Add(new ShortCase { Title = "C" });
        await context.SaveChangesAsync();

        Assert.Collection(
            sharePoint.Batched.TakeLast(2),
            added => Assert.StartsWith(ItemsOf(ReusedConnectionTests.NotesId), added.Url),
            added => Assert.StartsWith(ItemsOf(OtherId), added.Url));
    }

    [Theory]
    [MemberData(nameof(TwoAddresses))]
    [MemberData(nameof(TwoTitles))]
    [MemberData(nameof(AddressAndTitle))]
    public async Task Validating_the_model_checks_both_and_names_the_List_as_each_of_them_does<TNames>(TNames names)
        where TNames : Names, new()
    {
        await using var sharePoint = Serving<TNames>();
        sharePoint.Lists[ReusedConnectionTests.NotesId] = HttpSharePoint.ListOf(ReusedConnectionTests.NotesId, new HttpSharePoint.Field("Subject", FieldType.Text));
        await using var context = Create<TNames>(sharePoint);

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.ValidateModelAsync());

        Assert.Equal(
            [
                $"- List {Named(names.First)} on Site {HttpSharePoint.Site} has no column 'Title' for property 'SupportCase.Title'.",
                $"- List {Named(names.First)} on Site {HttpSharePoint.Site} has no column 'Amount' for property 'SupportCase.Amount'.",
                $"- List {Named(names.Second)} on Site {HttpSharePoint.Site} has no column 'Title' for property 'ShortCase.Title'.",
            ],
            error.Message.Split(Environment.NewLine)[1..]);
    }

    [Theory]
    [MemberData(nameof(TwoAddresses))]
    [MemberData(nameof(TwoTitles))]
    [MemberData(nameof(AddressAndTitle))]
    public async Task Two_changes_for_one_item_are_refused_whatever_each_calls_the_List<TNames>(TNames names)
        where TNames : Names, new()
    {
        await using var sharePoint = Serving<TNames>();
        await using var context = Create<TNames>(sharePoint);
        context.Cases.Update(Assert.Single(await context.Cases.ToListAsync()));
        context.ShortCases.Remove(Assert.Single(await context.ShortCases.ToListAsync()));

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.StartsWith($"Cannot save two changes for ShortCase item 1 in List {Named(names.Second)} on Site {HttpSharePoint.Site} in one SaveChangesAsync: Update of SupportCase and ", error.Message);
        Assert.DoesNotContain(sharePoint.Batched, request => request.Method != "GET");
    }

    [Theory]
    [MemberData(nameof(TwoAddresses))]
    [MemberData(nameof(TwoTitles))]
    [MemberData(nameof(AddressAndTitle))]
    public async Task A_folder_that_was_read_by_one_name_is_not_deleted_for_good_by_the_other<TNames>(TNames _)
        where TNames : Names, new()
    {
        await using var sharePoint = Serving<TNames>();
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":1,"Title":"A","FileSystemObjectType":1,"owshiddenversion":1}""";
        await using var context = Create<TNames>(sharePoint);
        await context.Cases.ToListAsync();
        sharePoint.Items = "";
        var named = new ShortCase { Id = 1, Version = 1 };

        context.ShortCases.Remove(named, permanently: true);
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => context.SaveChangesAsync());

        Assert.Contains("it is a folder or a document set", error.Message);
        Assert.DoesNotContain(sharePoint.Batched, request => request.Method != "GET");
    }

    /// <summary>What a message calls the List: a title is said to be one.</summary>
    private static string Named(string name) => name.StartsWith("Lists/", StringComparison.OrdinalIgnoreCase) ? name : $"title '{name}'";

    private static string ItemsOf(Guid list) => $"_api/web/lists(guid'{list}')/items";

    private static HttpSharePoint Serving<TNames>()
        where TNames : Names, new()
    {
        var sharePoint = HttpSharePoint.ForListContexts(services => services.AddListContext<CasesContext<TNames>>());
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":1,"Title":"A","Amount":2.5,"owshiddenversion":1}""";
        sharePoint.Answer = request => request.Method == "POST"
            ? (HttpStatusCode.Created, """{"odata.etag":"\"1\"","Id":2}""")
            : ListAt(request.Url);
        sharePoint.AnswerAlone = path => path.Contains("/getlist(", StringComparison.Ordinal) || path.Contains("/getbytitle(", StringComparison.Ordinal) ? ListAt(path) : null;
        return sharePoint;
    }

    private static (HttpStatusCode Status, string Json) ListAt(string url)
    {
        var name = Uri.UnescapeDataString(url);
        return IsNamed("getlist('/sites/a/Lists/Support cases')") || IsNamed("getbytitle('Support cases')") ? (HttpStatusCode.OK, Cases)
            : IsNamed("getlist('/sites/a/Lists/Support cases2')") ? (HttpStatusCode.OK, OtherCases)
            : (HttpStatusCode.NotFound, HttpSharePoint.Error("-2147024894, System.IO.FileNotFoundException", "File Not Found."));

        bool IsNamed(string call) => name.Contains(call, StringComparison.OrdinalIgnoreCase);
    }

    private static readonly string Cases = HttpSharePoint.ListOf(ReusedConnectionTests.NotesId, new("Title", FieldType.Text), new("Amount", FieldType.Number));

    private static readonly string OtherCases = HttpSharePoint.ListOf(OtherId, new HttpSharePoint.Field("Title", FieldType.Text));

    private static CasesContext<TNames> Create<TNames>(HttpSharePoint sharePoint)
        where TNames : Names, new() =>
        sharePoint.Services.GetRequiredService<IListContextFactory<CasesContext<TNames>>>().Create(options => options.BindSiteRole("Support", HttpSharePoint.Site));

    public sealed class SupportCase
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public double? Amount { get; set; }
    }

    public sealed class ShortCase
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public int? Version { get; set; }
    }

    /// <summary>What the two Entities call their List, in the order they come in the model: a title, unless it begins as an address. One List Context class has one model, so each has a class.</summary>
    public abstract record Names(string First, string Second);

    public sealed record OtherCase() : Names("Lists/Support cases", "lists/SUPPORT cases");

    public sealed record OtherCaseFirst() : Names("lists/SUPPORT cases", "Lists/Support cases");

    public sealed record Encoded() : Names("Lists/Support cases", "Lists/Support%20cases");

    public sealed record EncodedFirst() : Names("Lists/Support%20cases", "Lists/Support cases");

    public sealed record OtherCaseInTitle() : Names("Support cases", "SUPPORT cases");

    public sealed record TitleSecond() : Names("Lists/Support cases", "Support cases");

    public sealed record TitleFirst() : Names("Support cases", "Lists/Support cases");

    public sealed record OtherList() : Names("Lists/Support cases", "Lists/Support cases2");

    public sealed record NoSuchTitle() : Names("Lists/Support cases", "Closed cases");

    public sealed class CasesContext<TNames>(ListContextOptions options) : ListContext(options)
        where TNames : Names, new()
    {
        public ListSet<SupportCase> Cases { get; set; } = null!;
        public ListSet<ShortCase> ShortCases { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            var names = new TNames();
            Name(model.Entity<SupportCase>().InSiteRole("Support"), names.First);
            Name(model.Entity<ShortCase>().InSiteRole("Support").HasVersion(c => c.Version), names.Second);
        }

        private static void Name<TEntity>(EntityTypeBuilder<TEntity> entity, string name)
            where TEntity : class =>
            _ = name.StartsWith("Lists/", StringComparison.OrdinalIgnoreCase) ? entity.ToList(name) : entity.ToListWithTitle(name);
    }
}
