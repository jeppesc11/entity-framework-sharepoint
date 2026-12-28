namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// What the names stand for in the files that were generated earlier. A developer's code uses them, so a List or a column that is still there keeps its names
/// (ADR 0013).
/// </summary>
internal sealed class EarlierNames
{
    /// <summary>Those of an empty folder.</summary>
    public static readonly EarlierNames None = new([], []);

    private EarlierNames(IReadOnlyList<EarlierEntity> replaced, IReadOnlyList<EarlierEntity> elsewhere)
    {
        Entities = replaced.Concat(elsewhere).DistinctBy(e => e.Name, StringComparer.OrdinalIgnoreCase).ToList();
        ListSets = replaced.Count > 0 ? replaced : elsewhere;
        Elsewhere = elsewhere;
    }

    /// <summary>
    /// What every class in the folder stands for, by the List Context that is replaced if that has it: the file of a class is there once, whichever List Contexts
    /// use it.
    /// </summary>
    public IReadOnlyList<EarlierEntity> Entities { get; }

    /// <summary>
    /// The Entities whose <c>ListSet</c>s are replaced: those of the List Context that has the name of the new one. If none has, the new one takes the place of
    /// whichever there are, as when a second Site gives it another name.
    /// </summary>
    public IReadOnlyList<EarlierEntity> ListSets { get; }

    /// <summary>The Entities of the other List Contexts, whose files stay as they are and go on using the classes.</summary>
    public IReadOnlyList<EarlierEntity> Elsewhere { get; }

    /// <summary>Reads them from the files that were generated earlier.</summary>
    /// <param name="files">The files. Those that a developer wrote are passed over.</param>
    /// <param name="contextName">The name of the List Context that is generated now.</param>
    public static EarlierNames In(IReadOnlyList<ScaffoldedFile> files, string contextName)
    {
        var generated = files.Select(f => f.Content).Where(content => ScaffoldedFile.IsGenerated(new StringReader(content))).ToList();
        var classes = generated.ToLookup(EntityFile.ClassIn);
        var entities = generated.SelectMany(ListContextFile.Read)
            .Select(e => WithPropertiesCalledLikeTheirColumn(e, classes[e.Name]))
            .ToLookup(e => e.ContextName == contextName);
        return new EarlierNames([.. entities[true]], [.. entities[false]]);
    }

    /// <summary>What the properties of a List's Entity stand for; none if the List is new.</summary>
    public IReadOnlyList<EarlierProperty> PropertiesOf(SelectedList list) => Entities.FirstOrDefault(e => e.IsOf(list))?.Properties ?? [];

    /// <summary>
    /// Adds the properties that the List Context does not map, since each is called what its column is called. The one with the item's id is among them, whose name
    /// no column gets.
    /// </summary>
    private static EarlierEntity WithPropertiesCalledLikeTheirColumn(EarlierEntity entity, IEnumerable<string> files)
    {
        var others = files.SelectMany(EntityFile.PropertiesIn).Except(entity.Properties.Select(p => p.Name));
        return entity with { Properties = [.. entity.Properties, .. others.Select(name => new EarlierProperty(name, Column: name, HoldsIds: false))] };
    }
}
