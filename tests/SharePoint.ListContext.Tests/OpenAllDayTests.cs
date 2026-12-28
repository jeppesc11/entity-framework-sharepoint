using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Time.Testing;
using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// A List Context that stays open for hours, as that of a page in Blazor Server may. PnP.Core reads items by the columns of the List as it was loaded over a connection, and the library plans
/// queries by the columns that it keeps for everybody, which another List Context may have read again since.
/// </summary>
public sealed class OpenAllDayTests
{
    private const string LoadsTheList = "_api/web/lists";

    private const string Asks = "_vti_bin/client.svc/ProcessQuery";

    private readonly FakeTimeProvider _clock = new(DateTimeOffset.UtcNow);

    [Theory]
    [InlineData("Tags", "TaxonomyFieldTypeMulti", """
        {"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValueCollection","_Child_Items_":[
        {"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValue","Label":"Red","TermGuid":"0a0a0a0a-0000-0000-0000-000000000001","WssId":1}]}
        """, "Red")]
    [InlineData("People", "UserMulti", "null", "0 people")]
    [InlineData("Text", "Text", "\"\\/Date(0)\\/\"", "/Date(0)/")]
    public async Task It_reads_a_column_that_was_added_since_as_a_new_one_does(string column, string type, string value, string read)
    {
        await using var sharePoint = Serving();
        GiveColumns(sharePoint);
        await using var open = Create(sharePoint);
        await open.Notes.ToListAsync();

        GiveColumns(sharePoint, new HttpSharePoint.Field(column, type switch { "Text" => FieldType.Text, "UserMulti" => FieldType.User, _ => FieldType.Invalid }, type));
        sharePoint.Items = $$"""{"_ObjectType_":"SP.ListItem","Id":1,"{{column}}":{{value}}}""";
        _clock.Advance(ListContextOptions.DefaultSchemaLifetime);
        await using var other = Create(sharePoint);

        Assert.Equal(read, await ReadAsync(other));
        Assert.Equal(read, await ReadAsync(open));

        async Task<string?> ReadAsync(AddedToContext context)
        {
            var note = Assert.Single(await context.Notes.ToListAsync());
            return column switch
            {
                "Tags" => Assert.Single(note.Tags!.Values.Cast<IFieldTaxonomyValue>()).Label,
                "People" => $"{note.People!.Values.Count} people",
                _ => note.Text,
            };
        }
    }

    /// <summary>It loads the List once more when the columns are others, and not each time that they are read again.</summary>
    [Fact]
    public async Task It_loads_the_List_once_more_only_when_its_columns_have_changed()
    {
        await using var sharePoint = Serving();
        GiveColumns(sharePoint);
        await using var open = Create(sharePoint);
        await open.Notes.ToListAsync();

        await SentAfterAnotherHasReadTheColumnsAsync(Asks, Asks);
        GiveColumns(sharePoint, new HttpSharePoint.Field("Text", FieldType.Text));
        await SentAfterAnotherHasReadTheColumnsAsync(LoadsTheList, Asks, Asks);
        await SentAfterAnotherHasReadTheColumnsAsync(Asks, Asks);

        async Task SentAfterAnotherHasReadTheColumnsAsync(params string[] sent)
        {
            _clock.Advance(ListContextOptions.DefaultSchemaLifetime);
            await using (var other = Create(sharePoint))
            {
                await other.Notes.ToListAsync();
            }

            sharePoint.Sent.Clear();
            await open.Notes.ToListAsync();
            await open.Notes.ToListAsync();
            Assert.Equal(sent, sharePoint.Sent);
        }
    }

    private HttpSharePoint Serving()
    {
        var sharePoint = HttpSharePoint.ForListContexts(services => services.AddSingleton(new PnPCoreMetadataScope(_clock)).AddListContext<AddedToContext>());
        sharePoint.Items = """{"_ObjectType_":"SP.ListItem","Id":1}""";
        return sharePoint;
    }

    private AddedToContext Create(HttpSharePoint sharePoint) =>
        sharePoint.Services.GetRequiredService<IListContextFactory<AddedToContext>>().Create(options => options.UseClock(_clock).BindSiteRole("CustomerSite", HttpSharePoint.Site));

    /// <summary>The columns that the List has from now on, beside its title.</summary>
    private static void GiveColumns(HttpSharePoint sharePoint, params HttpSharePoint.Field[] added)
    {
        var list = HttpSharePoint.ListOf(ReusedConnectionTests.NotesId, [new("Title", FieldType.Text), .. added]);
        sharePoint.AnswerAlone = path => path.Contains("/getlist(", StringComparison.Ordinal) ? (HttpStatusCode.OK, list) : null;
        sharePoint.Lists[ReusedConnectionTests.NotesId] = list;
    }

    public sealed class AddedTo
    {
        public int Id { get; set; }
        public IFieldValueCollection? Tags { get; set; }
        public IFieldValueCollection? People { get; set; }
        public string? Text { get; set; }
    }

    public sealed class AddedToContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<AddedTo> Notes { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            var notes = model.Entity<AddedTo>().ToList("Lists/Notes").InSiteRole("CustomerSite");
            notes.HasOptionalColumn(note => note.Tags);
            notes.HasOptionalColumn(note => note.People);
            notes.HasOptionalColumn(note => note.Text);
        }
    }
}
