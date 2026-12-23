using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

public sealed class ItTopic
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>The column the articles' lookup shows.</summary>
    public string? Label { get; set; }
}

public sealed class ItArticle
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public IReadOnlyList<int>? TopicIds { get; set; }
    public List<ItTopic>? Topics { get; set; }
}

public sealed class ItArticlesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItArticle> Articles { get; set; } = null!;
    public ListSet<ItTopic> Topics { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItTopic>().ToList("Lists/ItTopics").InSiteRole("CustomerSite");
        model.Entity<ItArticle>().ToList("Lists/ItArticles").InSiteRole("CustomerSite").HasMany(a => a.Topics).ViaLookup("ArticleTopics");
    }
}

/// <summary>
/// Hidden References: SharePoint leaves an item out of a multi-value lookup while the item is in the recycle bin, and while the column the
/// lookup shows is empty on it. A save that is not about them must not cost the item its references.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class HiddenReferenceTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItArticlesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task Updates_naming_no_columns_keep_the_references_SharePoint_hides_until_the_ids_are_changed()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var topics = await site.Web.Lists.AddAsync("ItTopics", ListTemplateType.GenericList);
        await topics.Fields.AddTextAsync("Label", new FieldTextOptions());
        var articles = await site.Web.Lists.AddAsync("ItArticles", ListTemplateType.GenericList);
        await articles.Fields.AddLookupMultiAsync("ArticleTopics", new FieldLookupOptions { LookupListId = topics.Id, LookupFieldName = "Label" });

        var (recycled, shown, unlabelled) = (new ItTopic { Title = "a", Label = "A" }, new ItTopic { Title = "b", Label = "B" }, new ItTopic { Title = "c", Label = "C" });
        await using (var context = _tenant.Context<ItArticlesContext>())
        {
            await context.ValidateModelAsync();
            context.Topics.AddRange([recycled, shown, unlabelled]);
            await context.SaveChangesAsync();
            context.Articles.Add(new ItArticle { Title = "Read", TopicIds = [unlabelled.Id, shown.Id, recycled.Id] });
            unlabelled.Label = null;
            context.Topics.Update(unlabelled);
            await context.SaveChangesAsync();
        }

        var inBin = await (await topics.Items.GetByIdAsync(recycled.Id)).RecycleAsync();
        await using (var context = _tenant.Context<ItArticlesContext>())
        {
            var article = await context.Articles.Include(a => a.Topics).SingleAsync();
            Assert.Equal([shown.Id], article.TopicIds);
            Assert.Equal(["b"], article.Topics!.Select(t => t.Title));
            Assert.True(await context.Articles.Where(a => a.TopicIds!.Contains(recycled.Id) && a.TopicIds!.Contains(unlabelled.Id)).AnyAsync());

            foreach (var title in new[] { "Edited", "Edited again" })
            {
                article.Title = title;
                context.Articles.Update(article);
                await context.SaveChangesAsync();
            }
        }

        await (await site.Web.RecycleBin.GetByIdAsync(inBin)).RestoreAsync();
        await using (var context = _tenant.Context<ItArticlesContext>())
        {
            context.Topics.Update(new ItTopic { Id = unlabelled.Id, Label = "C" }, t => t.Label, overwrite: true);
            await context.SaveChangesAsync();
            var article = await context.Articles.SingleAsync();
            Assert.Equal("Edited again", article.Title);
            Assert.Equal([unlabelled.Id, shown.Id, recycled.Id], article.TopicIds);

            article.TopicIds = [recycled.Id];
            context.Articles.Update(article);
            await context.SaveChangesAsync();
            Assert.Equal([recycled.Id], (await context.Articles.SingleAsync()).TopicIds);
        }
    }
}
