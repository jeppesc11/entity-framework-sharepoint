using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Model.SharePoint;

namespace SharePoint.Lists.IntegrationTests;

public sealed class ItNode
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>A Choice, which no Server Join projects, so an included node is filled by a follow-up fetch too.</summary>
    public string? Kind { get; set; }
    public int? ParentId { get; set; }
    public ItNode? Parent { get; set; }
    public int? RelatedId { get; set; }
    public ItNode? Related { get; set; }
}

public sealed class ItNodesContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItNode> Nodes { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ItNode>().ToList("Lists/ItNodes").InSiteRole("CustomerSite")
            .HasOne(n => n.Parent).ViaLookup("Parent")
            .HasOne(n => n.Related).ViaLookup("Related");
}

/// <summary>
/// A List whose lookups point at itself, so that a query reaches the same item as its own and as a related one: the leaf's parent is
/// the child, the child's is the root, and the root is its own.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class SelfReferenceTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services
        .AddListContext<ItNodesContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task An_item_is_one_instance_whole_and_as_changed_however_a_query_reaches_it()
    {
        var (leaf, child, root) = await CreateNodesAsync();
        await using var context = _tenant.Context<ItNodesContext>();

        var nodes = await context.Nodes.Include(n => n.Parent).ThenInclude(p => p!.Parent).Include(n => n.Related).OrderBy(n => n.Id).ToListAsync();
        Assert.Equal([leaf, child, root], nodes.Select(n => n.Id));
        Assert.Same(nodes[1], nodes[0].Parent);
        Assert.Same(nodes[2], nodes[1].Parent);
        Assert.Same(nodes[2], nodes[2].Parent);
        Assert.Same(nodes[0], nodes[1].Related);
        Assert.Equal(["Leaf", "Branch", "Root"], nodes.Select(n => n.Kind));

        // What the child is related to is read for its id on the child's own row, and for its title as that of the leaf's parent.
        var titles = await context.Nodes.OrderBy(n => n.Id).Select(n => new { Related = (int?)n.Related!.Id, Parents = n.Parent!.Related!.Title }).ToListAsync();
        Assert.Equal([root, leaf, null], titles.Select(t => t.Related));
        Assert.Equal(["leaf", null, null], titles.Select(t => t.Parents));
        var parents = await context.Nodes.OrderBy(n => n.Id).Select(n => new { Related = (int?)n.Related!.Id, n.Parent }).ToListAsync();
        Assert.Equal([root, leaf, null], parents.Select(p => p.Related));
        Assert.Equal(["child: Branch", "root: Root", "root: Root"], parents.Select(p => $"{p.Parent!.Title}: {p.Parent.Kind}"));

        // Over 500 ids are asked for in two requests, in order, which come as two pages: the leaf's row, whose parent the child is,
        // with 499 ids no item has, and then the child's own.
        int[] ids = [.. Enumerable.Range(-499, 499), leaf, child, root];
        var seen = new List<string?>();
        await foreach (var node in context.Nodes.Where(n => ids.Contains(n.Id)).Include(n => n.Parent).AsAsyncEnumerable())
        {
            seen.Add(node.Title);
            if (node.Id == leaf)
            {
                node.Parent!.Title = "child, renamed";
                context.Nodes.Update(node.Parent, n => n.Title);
            }
        }

        Assert.Equal(["leaf", "child, renamed", "root"], seen);
        Assert.Equal(1, await context.SaveChangesAsync());
        await using var after = _tenant.Context<ItNodesContext>();
        Assert.Equal("child, renamed", (await after.Nodes.SingleAsync(n => n.Id == child)).Title);
    }

    /// <summary>Makes the three nodes, the leaf first, and returns their ids.</summary>
    private async Task<(int Leaf, int Child, int Root)> CreateNodesAsync()
    {
        using (var site = await _tenant.PnPContextAsync(sites.Customer1))
        {
            var list = await site.Web.Lists.AddAsync("ItNodes", ListTemplateType.GenericList);
            await list.Fields.AddChoiceAsync("Kind", new FieldChoiceOptions { Choices = ["Root", "Branch", "Leaf"] });
            await list.Fields.AddLookupAsync("Parent", new FieldLookupOptions { LookupListId = list.Id, LookupFieldName = "Title" });
            await list.Fields.AddLookupAsync("Related", new FieldLookupOptions { LookupListId = list.Id, LookupFieldName = "Title" });
        }

        await using var context = _tenant.Context<ItNodesContext>();
        await context.ValidateModelAsync();
        var (leaf, child, root) = (new ItNode { Title = "leaf", Kind = "Leaf" }, new ItNode { Title = "child", Kind = "Branch" }, new ItNode { Title = "root", Kind = "Root" });
        context.Nodes.AddRange([leaf, child, root]);
        await context.SaveChangesAsync();
        (leaf.ParentId, leaf.RelatedId, child.ParentId, child.RelatedId, root.ParentId) = (child.Id, root.Id, root.Id, leaf.Id, root.Id);
        context.Nodes.UpdateRange([leaf, child, root]);
        await context.SaveChangesAsync();
        return (leaf.Id, child.Id, root.Id);
    }
}
