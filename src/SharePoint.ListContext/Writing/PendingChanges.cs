namespace SharePoint.Lists.Writing;

/// <summary>
/// A List Context's queue of Pending Changes, in registration order. A save sends the changes queued when it begins; a
/// second save while one runs is refused, so no change is sent twice, and a change registered or discarded meanwhile
/// counts from the next save. The Sites a save writes to are saved in parallel, so changes leave the queue concurrently.
/// <para>
/// Two changes of one object are one where that leaves nothing in doubt, as Entity Framework has it: an Update joins an
/// Update, and a Remove takes back an Add that is not saved yet. Two others are refused when a save begins
/// (<see cref="InvalidChanges"/>). What a running save began with may have been sent, so nothing joins that or takes it back,
/// but what the save leaves is as good as registered again. A change with an Unknown Outcome is left alone until it is discarded.
/// </para>
/// </summary>
internal sealed class PendingChanges
{
    private readonly object _sync = new();

    /// <summary>What is registered for the next save, with <c>null</c> in the place of what was dropped, so that no other change moves.</summary>
    private readonly List<PendingChange?> _changes = [];

    /// <summary>
    /// The place in <see cref="_changes"/> of the first change for each object. To look through the changes for it would take time that grows with the square of their number: a second Update
    /// for each of 50,000 objects took 16 seconds.
    /// </summary>
    private readonly Dictionary<object, int> _firsts = new(ReferenceEqualityComparer.Instance);

    /// <summary>What the running save began with and SharePoint has not carried out; empty while none runs.</summary>
    private readonly List<PendingChange> _begun = [];

    private bool _saving;

    /// <summary>Queues a change for the next save.</summary>
    public void Add(PendingChange change)
    {
        lock (_sync)
        {
            Queue(change);
        }
    }

    /// <summary>Drops every change registered for an Entity instance; returns whether there was one.</summary>
    public bool Discard(object entity)
    {
        lock (_sync)
        {
            var wasBegun = _begun.RemoveAll(c => c.IsFor(entity)) > 0;
            return Drop(entity) || wasBegun;
        }
    }

    /// <summary>Drops a change SharePoint carried out.</summary>
    public void Remove(PendingChange change)
    {
        lock (_sync)
        {
            _begun.Remove(change);
        }
    }

    /// <summary>Begins a save, returning the changes it sends. Call <see cref="EndSave"/> once it is done, however it ends.</summary>
    /// <exception cref="InvalidOperationException">A save is already running.</exception>
    public IReadOnlyList<PendingChange> BeginSave(string contextName)
    {
        lock (_sync)
        {
            if (_saving)
            {
                throw new InvalidOperationException(
                    $"A SaveChangesAsync of List Context '{contextName}' is already running. A List Context is not thread-safe: await each " +
                    "save before starting the next, so no change is sent twice. Nothing was sent.");
            }

            _saving = true;
            _begun.AddRange(_changes.OfType<PendingChange>());
            _begun.ForEach(change => change.Try());
            Clear();
            return [.. _begun];
        }
    }

    /// <summary>Ends the running save. What it leaves is queued again, before what was registered while it ran.</summary>
    public void EndSave()
    {
        lock (_sync)
        {
            List<PendingChange> queued = [.. _begun, .. _changes.OfType<PendingChange>()];
            _saving = false;
            _begun.Clear();
            Clear();
            queued.ForEach(Queue);
        }
    }

    private void Clear()
    {
        _changes.Clear();
        _firsts.Clear();
    }

    /// <summary>Drops what is registered for an object; returns whether there was anything.</summary>
    private bool Drop(object entity)
    {
        if (!_firsts.Remove(entity, out var first))
        {
            return false;
        }

        if (_firsts.Count == 0)
        {
            _changes.Clear(); // Or a List Context that never saves would keep a place for each change that it ever dropped.
            return true;
        }

        for (var i = first; i < _changes.Count; i++)
        {
            if (_changes[i]?.IsFor(entity) == true)
            {
                _changes[i] = null;
            }
        }

        return true;
    }

    /// <summary>Puts a change behind the others, unless it is one with what was registered first for its object.</summary>
    private void Queue(PendingChange change)
    {
        var first = _firsts.TryGetValue(change.Entity, out var place) ? _changes[place] : null;
        if (first?.And(change) is { } both)
        {
            _changes[place] = both;
            return;
        }

        if (first is not null && change.TakesBack(first))
        {
            // With what was registered since the Add, as nothing is left that it could change.
            Drop(change.Entity);

            // If the running save began with a change of the object, that may be an item once the save is done: then the Remove is for the next one.
            if (!_begun.Exists(c => c.IsFor(change.Entity)))
            {
                return;
            }
        }

        _firsts.TryAdd(change.Entity, _changes.Count);
        _changes.Add(change);
    }
}
