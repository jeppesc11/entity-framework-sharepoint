using SharePoint.Lists.Modeling;
using SharePoint.Lists.Querying;

namespace SharePoint.Lists.Planning;

/// <summary>A step fetched by keys that Entities an earlier step reached hold, to fill navigations of theirs.</summary>
/// <param name="fills">What it fills.</param>
/// <param name="site">The Site its List is on.</param>
/// <param name="fetch">How it fetches by key.</param>
/// <param name="allowIncrementalResults">Whether SharePoint may return its results incrementally.</param>
internal sealed class KeyedStep(Fill fills, Uri site, KeyedFetch fetch, bool allowIncrementalResults)
    : QueryPlanStep(fills.Referenced, site, fetch.CamlTemplate, allowIncrementalResults)
{
    public override QueryPlanStepKind Kind => Fills.Kind;

    public override string Navigation => Fills.Navigation;

    /// <summary>What it fills.</summary>
    public Fill Fills { get; } = fills;

    /// <summary>What the items it fetches are filled with.</summary>
    public required Selection Selection { get; init; }

    internal override KeyedFetch KeyedFetch { get; } = fetch;

    private protected override string Description =>
        $"{(Kind == QueryPlanStepKind.FollowUpFetch ? "Follow-up fetch" : "In-Memory Join")} of {Entity.Name} for {Navigation} " +
        $"from List {List} on Site {Site} ({SiteRole}){WithServerJoins}" +
        (Fills.KeysFrom is { } keys ? $", matching {keys} to {KeyField}, " : $" by {KeyField}, ") +
        (Fills.Condition is { } condition ? $"{condition}, " : "") + InChunks;
}

/// <summary>What a step fetched by key fills on the Entities an earlier one reached.</summary>
/// <param name="From">The segment whose Entities it starts from: a reference to it, not to its step, which planning may replace by a copy.</param>
internal abstract record Fill(Segment From)
{
    public abstract QueryPlanStepKind Kind { get; }

    /// <summary>The Entity whose items the step fetches.</summary>
    public abstract EntityModel Referenced { get; }

    /// <summary>The navigation path, from the Entity the query starts from, whose Entities it fills.</summary>
    public abstract string Navigation { get; }

    /// <summary>When the step runs: in the round after the last step it needs, the query being round 0.</summary>
    public virtual int Round => From.Round + 1;

    /// <summary>What holds the keys, as the Query Plan names it; <c>null</c> for the ids a Server Join found.</summary>
    public virtual string? KeysFrom => null;

    /// <summary>Which of the items it fetches, as the Query Plan names them; <c>null</c> for all.</summary>
    public virtual string? Condition => null;

    /// <summary>The properties it fills, as the log names them: by their path from the query's Entity.</summary>
    public virtual IEnumerable<string> Filled => [Navigation];

    /// <summary>Why SharePoint cannot give that with the query itself, as the log says it.</summary>
    public abstract string Why { get; }
}

/// <summary>
/// What a follow-up fetch fills on the Entities a Server Join found: the columns that are not Projectable Columns, and
/// the id properties of the included Entity's own Lookup Relationships.
/// </summary>
/// <param name="From">The segment the join is in.</param>
/// <param name="Join">The Server Join whose navigation instances are filled.</param>
/// <param name="Fills">
/// What it fills of the included Entity: the columns that did not travel through the join, the id and ids
/// properties of its own lookups, and the ids that a later step follows.
/// </param>
internal sealed record FollowUp(Segment From, ServerJoin Join, Selection Fills) : Fill(From)
{
    /// <summary>
    /// What it fills of an item that was changed after the join found it: all that the query reads of it, as what the join brought is of another version than what is fetched now.
    /// </summary>
    public required Selection Anew { get; init; }

    /// <summary>How that is fetched, with the lookups that the join goes on by.</summary>
    public required KeyedFetch FetchAnew { get; init; }

    public override QueryPlanStepKind Kind => QueryPlanStepKind.FollowUpFetch;

    public override EntityModel Referenced => Join.Relationship.Referenced;

    public override string Navigation => Join.Navigation;

    public override string? Condition
    {
        get
        {
            var followed = From.Joins.Where(join => join.Parent?.Path == Join.Path).Select(join => join.Relationship).ToHashSet();
            return !Fills.IsMoreThanLookupIds && Fills.LookupIds.All(followed.Contains)
                ? $"only of those whose {string.Join(" or ", Fills.LookupIds.Select(lookup => lookup.Navigation.Name))} the Server Join does not find"
                : null;
        }
    }

    public override IEnumerable<string> Filled => Fills.Properties.Select(property => $"{Navigation}.{property.Name}");

    public override string Why => QueryPlanner.ProjectsOnly;

    /// <summary>
    /// Whether an item that the join found has anything left to fill. The id of a lookup that <c>ThenInclude</c> goes on by has come with
    /// the item that lookup leads to. Where there is none, only the lookup column itself tells whether it is empty, or keeps the id of
    /// an item that is gone: SharePoint projects no lookup through a join (verified on a tenant).
    /// </summary>
    public bool IsNeededBy(object instance) => Fills.IsMoreThanLookupIds || Fills.LookupIds.Any(lookup => lookup.IdOf(instance) is null);
}

/// <summary>What an In-Memory Join fills: a navigation of each Entity that holds keys, with the items of another List that they name.</summary>
/// <param name="From">The segment it starts from.</param>
/// <param name="Include">The included navigation it follows.</param>
/// <param name="Referencing">
/// The navigation path to the Entities that hold the keys: those of the segment, or, for a join continued with <c>ThenInclude</c>,
/// those a Server Join in it finds.
/// </param>
/// <param name="Into">The segment the step reads, for the steps that start from it.</param>
internal abstract record InMemoryJoin(Segment From, IncludeNode Include, string Referencing, Segment Into) : Fill(From)
{
    public override QueryPlanStepKind Kind => QueryPlanStepKind.InMemoryJoin;

    public override EntityModel Referenced => Into.Entity;

    public override string Navigation => Into.Navigation;

    public override int Round => Into.Round;
}

/// <summary>An In-Memory Join over a Logical Relationship: it fills the navigation with the item that has the referencing key.</summary>
/// <param name="From">The segment it starts from.</param>
/// <param name="Include">The included navigation it follows.</param>
/// <param name="Relationship">The Logical Relationship of that navigation.</param>
/// <param name="Referencing">The navigation path to the Entities that hold the keys.</param>
/// <param name="Into">The segment the step reads.</param>
internal sealed record LogicalJoin(Segment From, IncludeNode Include, LogicalRelationship Relationship, string Referencing, Segment Into)
    : InMemoryJoin(From, Include, Referencing, Into)
{
    public override string KeysFrom => $"{Relationship.Referencing.Name}.{Relationship.ReferencingKey.Property.Name}";

    public override string Why => Relationship.NotJoined;
}

/// <summary>
/// An In-Memory Join over a multi-value lookup: it fills the collection navigation with the referenced items, fetched by id, in the order of
/// the lookup's values.
/// </summary>
/// <param name="From">The segment it starts from.</param>
/// <param name="Include">The included navigation it follows.</param>
/// <param name="Relationship">The multi-value lookup whose collection navigation that is.</param>
/// <param name="Referencing">The navigation path to the Entities whose lookup it follows.</param>
/// <param name="Into">The segment the step reads.</param>
internal sealed record MultiLookupJoin(Segment From, IncludeNode Include, MultiLookupRelationship Relationship, string Referencing, Segment Into)
    : InMemoryJoin(From, Include, Referencing, Into)
{
    /// <summary>Whether the query goes on from the items it fetches, with a Server Join of the same fetch or with a later step.</summary>
    public bool LeadsOn => Include.Children.Count > 0;

    public override string KeysFrom => $"the ids in lookup column {Relationship.Referencing.Name}.{Relationship.LookupColumn}";

    public override string Why => Relationship.NotJoined;
}
