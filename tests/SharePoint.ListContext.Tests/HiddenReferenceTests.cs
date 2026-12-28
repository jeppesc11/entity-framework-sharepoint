using PnP.Core.Model.SharePoint;
using SharePoint.Lists.Gateway;
using static SharePoint.Lists.Tests.Catalog;

namespace SharePoint.Lists.Tests;

/// <summary>
/// SharePoint leaves Hidden References out of a multi-value lookup without saying so. An Update naming no columns must not write the ids
/// back as they were read, since that would remove what they lack from the item for good.
/// </summary>
public sealed class HiddenReferenceTests
{
    /// <summary>Article 8 with everything it was read with.</summary>
    private const string Whole = """{"Title":"Read","ArticleTopicsId":[1,2],"ArticleSeeAlsoId":[9]}""";

    [Fact]
    public async Task An_Update_naming_no_columns_leaves_out_a_lookup_whose_ids_are_as_they_were_read()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.Include(a => a.Topics).ToListAsync());

        article.Title = "Edited";
        context.Articles.Update(article);
        await context.SaveChangesAsync();

        Assert.Equal(["""{"Title":"Edited"}"""], Bodies(gateway));
    }

    [Fact]
    public async Task So_does_one_of_an_item_read_through_a_Server_Join()
    {
        var (gateway, _) = Fake();
        gateway.AddList(CustomerSiteUrl, "Lists/Reviews").Column("Title", FieldType.Text).Column("ReviewArticle", FieldType.Lookup)
            .Row(1,
                ("Title", "Review"), ("ReviewArticle", Relations.Lookup(8)), ("Article_Title", new Projected(8, "Read")),
                ("Article_owshiddenversion", new Projected(8, "3")), ("owshiddenversion", 1));
        await using var context = Context(gateway);
        var review = Assert.Single(await context.Reviews.Include(r => r.Article).ToListAsync());
        Assert.Equal([1, 2], review.Article!.TopicIds);

        review.Article.Title = "Edited";
        context.Articles.Update(review.Article);
        await context.SaveChangesAsync();

        Assert.Equal(["""{"Title":"Edited"}"""], Bodies(gateway));
    }

    [Theory]
    [InlineData("one is added", "[1,2,3]")]
    [InlineData("one is removed", "[1]")]
    [InlineData("they are reordered", "[2,1]")]
    [InlineData("the list is emptied", "[]")]
    [InlineData("another list is set", "[4,5]")]
    [InlineData("no list is set", "[]")]
    public async Task Ids_changed_since_they_were_read_are_written_but_not_those_of_another_lookup(string change, string written)
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());
        switch (change)
        {
            case "one is added":
                article.TopicIds!.Add(3);
                break;
            case "one is removed":
                article.TopicIds!.Remove(2);
                break;
            case "they are reordered":
                article.TopicIds!.Reverse();
                break;
            case "the list is emptied":
                article.TopicIds!.Clear();
                break;
            default:
                article.TopicIds = change == "another list is set" ? [4, 5] : null;
                break;
        }

        context.Articles.Update(article);
        await context.SaveChangesAsync();

        Assert.Equal([$$"""{"Title":"Read","ArticleTopicsId":{{written}}}"""], Bodies(gateway));
    }

    [Fact]
    public async Task Naming_the_ids_writes_them_though_they_are_as_they_were_read()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());

        context.Articles.Update(article, a => a.TopicIds);
        await context.SaveChangesAsync();

        Assert.Equal(["""{"ArticleTopicsId":[1,2]}"""], Bodies(gateway));
    }

    /// <summary>The two are one change, which writes the columns of both: what one of them names is not left out because the other names nothing.</summary>
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task So_does_naming_them_in_one_of_two_Updates_of_which_the_other_names_no_columns(bool namesThemFirst)
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());

        if (namesThemFirst)
        {
            context.Articles.Update(article, a => a.TopicIds);
            context.Articles.Update(article);
        }
        else
        {
            context.Articles.Update(article);
            context.Articles.Update(article, a => a.TopicIds);
        }

        await context.SaveChangesAsync();

        Assert.Equal(["""{"Title":"Read","ArticleTopicsId":[1,2]}"""], Bodies(gateway));
    }

    [Theory]
    [InlineData("read by another List Context")]
    [InlineData("made by the caller")]
    public async Task The_ids_of_an_Entity_this_List_Context_did_not_read_are_written(string article)
    {
        var (gateway, _) = Fake();
        await using var other = Context(gateway);
        await using var context = Context(gateway);
        var read = Assert.Single(await other.Articles.ToListAsync());

        context.Articles.Update(
            article == "made by the caller" ? new Article { Id = 8, Version = 3, Title = "Read", TopicIds = [1, 2], SeeAlsoIds = [9] } : read);
        await context.SaveChangesAsync();

        Assert.Equal([Whole], Bodies(gateway));
    }

    [Theory]
    [InlineData("another item")]
    [InlineData("another Item Version")]
    public async Task They_are_written_to_anything_but_the_item_and_Item_Version_they_were_read_of(string target)
    {
        var (gateway, articles) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());
        articles.Row(9, ("Title", "Another"), ("ArticleTopics", Lookups(5)), ("owshiddenversion", 3));
        articles.ChangeElsewhere(8, ("ArticleTopics", Lookups(6)));
        if (target == "another item")
        {
            article = new Article { Id = 9, Title = article.Title, TopicIds = article.TopicIds, SeeAlsoIds = article.SeeAlsoIds };
        }

        article.Version = target == "another item" ? 3 : 4;

        context.Articles.Update(article);
        await context.SaveChangesAsync();

        Assert.Equal([Whole], Bodies(gateway));
    }

    [Fact]
    public async Task They_do_not_become_those_of_an_Item_Version_that_another_one_was_updated_to()
    {
        var (gateway, articles) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());
        articles.ChangeElsewhere(8, ("ArticleTopics", Lookups(6)));

        article.Version = 4;
        context.Articles.Update(article, a => a.Title);
        await context.SaveChangesAsync();
        context.Articles.Update(article);
        await context.SaveChangesAsync();

        Assert.Equal(Whole, Bodies(gateway).Last());
    }

    [Fact]
    public async Task A_copy_added_of_an_Entity_that_was_read_gets_its_ids()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());

        article.Id = 0;
        context.Articles.Add(article);
        await context.SaveChangesAsync();

        Assert.Equal([Whole], Bodies(gateway));
    }

    [Fact]
    public async Task Updates_that_do_not_write_the_ids_leave_the_next_to_leave_them_out_too()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());

        article.Title = "First";
        context.Articles.Update(article);
        await context.SaveChangesAsync();
        article.Title = "Second";
        context.Articles.Update(article, a => a.Title);
        await context.SaveChangesAsync();
        article.Title = "Third";
        context.Articles.Update(article);
        await context.SaveChangesAsync();

        Assert.Equal(["""{"Title":"First"}""", """{"Title":"Second"}""", """{"Title":"Third"}"""], Bodies(gateway));
    }

    [Theory]
    [InlineData("naming no columns")]
    [InlineData("naming them")]
    [InlineData("overwriting them")]
    public async Task Ids_an_Update_wrote_are_written_when_they_are_changed_back_to_those_read(string update)
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());

        article.TopicIds = [1, 2, 3];
        switch (update)
        {
            case "naming no columns":
                context.Articles.Update(article);
                break;
            case "naming them":
                context.Articles.Update(article, a => a.TopicIds);
                break;
            default:
                context.Articles.Update(article, a => a.TopicIds, overwrite: true);
                break;
        }

        await context.SaveChangesAsync();
        (article.TopicIds, article.Version) = ([1, 2], 4);
        context.Articles.Update(article);
        await context.SaveChangesAsync();

        Assert.Contains("\"ArticleTopicsId\":[1,2]", Bodies(gateway).Last());
    }

    [Fact]
    public async Task Ids_changed_back_after_an_Update_that_was_not_carried_out_are_left_out()
    {
        var (gateway, _) = Fake();
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());

        article.TopicIds = [1, 2, 3];
        context.Articles.Update(article);
        gateway.OnWriteBatch = _ => throw new WriteBatchNotSentException(new HttpRequestException("There is no connection."));
        await Assert.ThrowsAsync<SaveChangesException>(() => context.SaveChangesAsync());
        gateway.OnWriteBatch = null;
        article.TopicIds = [1, 2];
        await context.SaveChangesAsync();

        Assert.Equal("""{"Title":"Read"}""", Bodies(gateway).Last());
    }

    [Fact]
    public async Task A_required_lookup_read_empty_is_left_as_it_is_rather_than_refused()
    {
        var (gateway, articles) = Fake(required: true);
        articles.Rows.Clear();
        articles.Row(8, ("Title", "Read"), ("ArticleTopics", Lookups()), ("owshiddenversion", 3));
        await using var context = Context(gateway);
        var article = Assert.Single(await context.Articles.ToListAsync());

        article.TopicIds = null;
        context.Articles.Update(article);
        await context.SaveChangesAsync();

        Assert.Equal(["""{"Title":"Read"}"""], Bodies(gateway));
    }

    /// <summary>Article 8, at version 3, which SharePoint says references topics 1 and 2, and article 9.</summary>
    private static (FakeSharePointGateway Gateway, FakeSharePointGateway.FakeList Articles) Fake(bool required = false)
    {
        var gateway = new FakeSharePointGateway();
        gateway.AddList(CustomerSiteUrl, "Lists/Topics").Column("Title", FieldType.Text).Row(1, ("Title", "One")).Row(2, ("Title", "Two"));
        var articles = gateway.AddList(CustomerSiteUrl, "Lists/Articles")
            .Column("Title", FieldType.Text)
            .Column("ArticleTopics", FieldType.Lookup, allowsMultipleValues: true, required: required)
            .Column("ArticleSeeAlso", FieldType.Lookup, allowsMultipleValues: true)
            .Row(8, ("Title", "Read"), ("ArticleTopics", Lookups(1, 2)), ("ArticleSeeAlso", Lookups(9)), ("owshiddenversion", 3));
        return (gateway, articles);
    }

    private static ArticlesContext Context(FakeSharePointGateway gateway) =>
        new(new ListContextOptions().BindSiteRole("CustomerSite", new Uri(CustomerSiteUrl)).UseGateway(gateway));

    private static IEnumerable<string?> Bodies(FakeSharePointGateway gateway) => gateway.WriteBatches.SelectMany(b => b.Requests).Select(r => r.Body);

    public sealed class Topic
    {
        public int Id { get; set; }
        public string? Title { get; set; }
    }

    public sealed class Article
    {
        public int Id { get; set; }
        public int? Version { get; set; }
        public string? Title { get; set; }
        public List<int>? TopicIds { get; set; }
        public List<Topic>? Topics { get; set; }
        public IReadOnlyList<int>? SeeAlsoIds { get; set; }
        public List<Article>? SeeAlso { get; set; }
    }

    public sealed class Review
    {
        public int Id { get; set; }
        public string? Title { get; set; }
        public Article? Article { get; set; }
    }

    private sealed class ArticlesContext(ListContextOptions options) : ListContext(options)
    {
        public ListSet<Article> Articles { get; set; } = null!;
        public ListSet<Review> Reviews { get; set; } = null!;

        protected override void OnModelCreating(ListModelBuilder model)
        {
            model.Entity<Topic>().ToList("Lists/Topics").InSiteRole("CustomerSite");
            model.Entity<Article>().ToList("Lists/Articles").InSiteRole("CustomerSite")
                .HasVersion(a => a.Version)
                .HasMany(a => a.Topics).ViaLookup("ArticleTopics")
                .HasMany(a => a.SeeAlso).ViaLookup("ArticleSeeAlso");
            model.Entity<Review>().ToList("Lists/Reviews").InSiteRole("CustomerSite")
                .HasOne(r => r.Article).ViaLookup("ReviewArticle");
        }
    }
}
