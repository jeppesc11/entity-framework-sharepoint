using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>
/// Finds the navigation paths of a query that lead to the same instances, and has each of them read what any does: an instance has to hold all
/// that, whichever path comes to it first. They get one <see cref="Selection"/>, the same object, by which the run tells whose instances are shared.
/// </summary>
/// <remarks>
/// An item is one instance in what a query returns, so the paths to an Entity that is read whole share its instances. So do the paths that go on
/// from there by one navigation, since that leads from an instance to one item, or one collection, and so on from those. Every other path has instances of its own, that
/// hold what a <c>Select</c> reads by it. If those were shared too, a path would have to read what the selector only names by another, and that may
/// take a request of its own.
/// </remarks>
internal sealed class SharedItems
{
    /// <summary>The navigations by which some path reads an Entity whole, and with it every path to the same instances.</summary>
    private readonly HashSet<Instances> _ledToWhole = [];

    private readonly Dictionary<Instances, Selection> _read = [];

    private SharedItems()
    {
    }

    /// <summary>A query of which the paths that share instances read the same.</summary>
    public static LogicalQuery ReadAlike(LogicalQuery query)
    {
        var shared = new SharedItems();
        Instances own = query.Selection.IsWhole ? new Instances.Whole(query.Root) : new Instances.OfQuery();

        // One path that reads an Entity whole has others do so too, and what goes on from theirs is shared by more paths then.
        int found;
        do
        {
            found = shared._ledToWhole.Count;
            shared._read.Clear();
            shared.Read(own, query.Selection, query.Includes);
        }
        while (shared._ledToWhole.Count > found);

        return query with { Selection = shared._read[own], Includes = shared.Alike(own, query.Includes) };
    }

    private void Read(Instances instances, Selection selection, IReadOnlyList<IncludeNode> includes)
    {
        var read = selection with { Followed = includes.Select(include => include.Relationship).OfType<MultiLookupRelationship>().ToList() };
        _read[instances] = _read.TryGetValue(instances, out var others) ? others.With(read) : read;
        foreach (var include in includes)
        {
            Read(LedTo(instances, include), include.Selection, include.Children);
        }
    }

    private List<IncludeNode> Alike(Instances instances, IReadOnlyList<IncludeNode> includes) =>
        includes.Select(include => Alike(include, LedTo(instances, include))).ToList();

    private IncludeNode Alike(IncludeNode include, Instances instances) =>
        include with { Selection = _read[instances], Children = Alike(instances, include.Children) };

    /// <summary>The instances that an include leads to from others.</summary>
    private Instances LedTo(Instances from, IncludeNode include)
    {
        var through = new Instances.Through(from, include.Relationship);
        if (include.Selection.IsWhole)
        {
            _ledToWhole.Add(through);
        }

        return _ledToWhole.Contains(through) ? new Instances.Whole(include.Relationship.Referenced) : through;
    }

    /// <summary>Instances that every path to them shares.</summary>
    private abstract record Instances
    {
        private Instances()
        {
        }

        /// <summary>Those of an Entity that is read whole.</summary>
        public sealed record Whole(EntityModel Entity) : Instances;

        /// <summary>The query's own, if they are read partly.</summary>
        public sealed record OfQuery : Instances;

        /// <summary>Those that a navigation of other instances leads to, if they are read partly.</summary>
        public sealed record Through(Instances From, Relationship Navigation) : Instances;
    }
}
