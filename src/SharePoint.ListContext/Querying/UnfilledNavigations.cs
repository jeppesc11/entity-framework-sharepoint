using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using SharePoint.Lists.Modeling;

namespace SharePoint.Lists.Querying;

/// <summary>
/// Where the navigations lead that one run of a query follows for the <c>Select</c> alone (<see cref="IncludeNode.IsFilled"/>). The caller may get the Entities they
/// go on from, but asked for no related item, so the selector finds here what it reads of one.
/// </summary>
/// <remarks>
/// It outlives the run: a sequence in the result, such as <c>s.Orders!.Select(o => o.Customer!.City)</c>, runs when the caller reads it. That may be on another
/// thread while a later page is filled. The Entities are held weakly, so that a streamed page is not kept alive.
/// </remarks>
internal sealed class UnfilledNavigations
{
    private readonly ConcurrentDictionary<Relationship, ConditionalWeakTable<object, object?>> _referenced = new();

    /// <summary>Notes what a navigation of an Entity leads to, unless an earlier row has told.</summary>
    /// <param name="entity">The Entity.</param>
    /// <param name="navigation">The navigation.</param>
    /// <param name="referenced">The Entity it leads to, or a collection of several; <c>null</c> for none.</param>
    public void Note(object entity, Relationship navigation, object? referenced) => _referenced.GetOrAdd(navigation, _ => []).TryAdd(entity, referenced);

    /// <summary>Whether a row has told where a navigation of an Entity leads.</summary>
    public bool Knows(object entity, Relationship navigation) => _referenced.TryGetValue(navigation, out var known) && known.TryGetValue(entity, out _);

    /// <summary>
    /// What a navigation of an Entity leads to; <c>null</c> for nothing. What the Entity itself holds in it counts only if the run does not follow it, as where the List lacks the
    /// lookup column. It is not asked otherwise: its getter may throw while it is empty, or make something to hold.
    /// </summary>
    /// <param name="entity">The Entity.</param>
    /// <param name="navigation">The navigation.</param>
    public object? Follow(object entity, Relationship navigation) =>
        _referenced.TryGetValue(navigation, out var known) && known.TryGetValue(entity, out var referenced) ? referenced : navigation.HeldBy(entity);
}
