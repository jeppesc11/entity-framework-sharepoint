using PnP.Core.Services;

namespace SharePoint.Lists.Benchmarks;

/// <summary>The three ways to do the same on the Lists of one Site: by hand with a new <see cref="PnPContext"/> for each run, by hand with one that is kept, and the library.</summary>
/// <param name="pnp">Opens a new one for each run.</param>
/// <param name="kept">The one that is kept.</param>
/// <param name="lists">The Lists, each by its URL from the Site's.</param>
/// <param name="create">Creates a List Context, a new one for each run.</param>
/// <param name="readEachList">Reads an item of each of the Lists with a List Context.</param>
internal sealed class Sides<TContext>(IPnPContextFactory pnp, ByHand kept, IReadOnlyList<string> lists, Func<TContext> create, Func<TContext, Task> readEachList)
    where TContext : ListContext
{
    /// <summary>A query, whose rows are what it gives.</summary>
    public Comparison Query(string name, Func<ByHand, Task<List<string>>> byHand, Func<TContext, Task<List<string>>> library) =>
        new(name, Three((site, _, _) => byHand(site), (context, _, _) => library(context)));

    /// <summary>A save, whose rows are what it leaves behind.</summary>
    /// <param name="name">What it is called in the table.</param>
    /// <param name="byHand">Saves by hand, for the side of that name, in the round of that number.</param>
    /// <param name="library">Saves with the library, as <paramref name="byHand"/>.</param>
    /// <param name="leftBehind">Reads what the side of that name has just left behind, when the clock no longer runs.</param>
    public Comparison Save(
        string name, Func<ByHand, string, int, Task> byHand, Func<TContext, string, int, Task> library, Func<string, Task<List<string>>> leftBehind)
    {
        var sides = Three(
            async (site, side, round) =>
            {
                await byHand(site, side, round);
                return [];
            },
            async (context, side, round) =>
            {
                await library(context, side, round);
                return [];
            });
        return new Comparison(
            name,
            [.. sides.Select(side => side with { RunAsync = async round => (await side.RunAsync(round)) with { Rows = await leftBehind(side.Name) } })]);
    }

    /// <summary>One more side by hand, on the context that is kept.</summary>
    public Side Kept(string name, Func<ByHand, Task<List<string>>> byHand) => KeptSide(name, _ => byHand(kept));

    private IReadOnlyList<Side> Three(Func<ByHand, string, int, Task<List<string>>> byHand, Func<TContext, string, int, Task<List<string>>> library) =>
    [
        new Side(Sides.New, round => Sides.NewAsync(pnp, kept.Site, site => byHand(site, Sides.New, round))),
        KeptSide(Sides.Kept, round => byHand(kept, Sides.Kept, round)),
        new Side(Sides.Library, async round =>
        {
            // The library opens a Site anew when two minutes have passed, which may be while the others run. Then this run would tell of that, and not of the query.
            await using (var before = create())
            {
                await readEachList(before);
            }

            return await Sides.LibraryAsync(create, context => library(context, Sides.Library, round));
        }),
    ];

    /// <summary>Before its clock runs, it reads from each List as the library's side does, so that neither has it better.</summary>
    private Side KeptSide(string name, Func<int, Task<List<string>>> work) =>
        new(name, async round =>
        {
            foreach (var list in lists)
            {
                await kept.QueryAsync(list, Caml.View(Caml.Fields("ID"), rowLimit: 1));
            }

            return await Run.OfAsync(() => work(round));
        });
}

/// <summary>What the sides are called, and the two that open something for each run.</summary>
internal static class Sides
{
    public const string New = "By hand, new PnPContext";
    public const string Kept = "By hand, kept PnPContext";
    public const string Library = "The library";

    public static Task<Run> NewAsync(IPnPContextFactory pnp, Uri site, Func<ByHand, Task<List<string>>> work) =>
        Run.OfAsync(async () =>
        {
            using var opened = await ByHand.OpenAsync(pnp, site);
            return await work(opened);
        });

    public static Task<Run> LibraryAsync<TContext>(Func<TContext> create, Func<TContext, Task<List<string>>> work) where TContext : ListContext =>
        Run.OfAsync(async () =>
        {
            await using var context = create();
            return await work(context);
        });
}
