using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Planning;

/// <summary>
/// A Server Join segment: the Entity whose List a step reads, on the Site of its Site Role, with the Lookup
/// Relationships joined to it. Later steps start from the Entities it reaches.
/// </summary>
/// <param name="entity">The Entity the step reads.</param>
/// <param name="site">The Site the step reads it from.</param>
/// <param name="navigation">The navigation path to the segment's Entity from the query's; empty for the query's own segment.</param>
/// <param name="round">The round the step runs in, the query being round 0.</param>
internal sealed class Segment(EntityModel entity, Uri site, string navigation, int round)
{
    public EntityModel Entity { get; } = entity;

    public Uri Site { get; } = site;

    public string Navigation { get; } = navigation;

    public int Round { get; } = round;

    public List<ServerJoin> Joins { get; } = [];

    /// <summary>The names of the joins and their fields; <c>null</c> until the first join.</summary>
    public JoinNames? Names { get; set; }

    /// <summary>What the follow-up fetch of each join that has one fills, by join path.</summary>
    public Dictionary<string, FollowUp> FollowUps { get; } = new(StringComparer.Ordinal);

    /// <summary>The navigation path from the query's Entity, given the path from the segment's Entity.</summary>
    public string PathTo(string path) => Navigation.Length == 0 ? path : $"{Navigation}.{path}";
}
