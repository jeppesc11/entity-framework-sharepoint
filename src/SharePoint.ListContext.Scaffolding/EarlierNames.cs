namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// What the names stand for in the files that were generated earlier. A developer's code uses them, so a List or a column that is still there keeps its names
/// (ADR 0013).
/// </summary>
internal sealed class EarlierNames
{
    private readonly IReadOnlyList<SelectedList> _lists;

    /// <summary>The Entities of every List Context in the folder, those of the one that is replaced first.</summary>
    private readonly IReadOnlyList<EarlierEntity> _all;

    /// <summary>The properties of every class in the folder, by its name.</summary>
    private readonly ILookup<string, string> _properties;

    private EarlierNames(
        IReadOnlyList<SelectedList> lists,
        string contextName,
        IReadOnlyList<EarlierEntity> entities,
        ILookup<string, string> properties,
        ILookup<string, TakenName> developers,
        ILookup<string, TakenName> developersTypes)
    {
        var replaced = entities.Where(e => e.ContextName == contextName).ToList();
        Elsewhere = [.. entities.Except(replaced)];
        ListSets = replaced.Count > 0 ? replaced : Elsewhere;
        _all = [.. replaced, .. Elsewhere];
        Entities = [.. _all.DistinctBy(e => e.Name, StringComparer.OrdinalIgnoreCase)];
        _lists = lists;
        _properties = properties;
        Developers = developers;
        DevelopersTypes = developersTypes;
    }

    /// <summary>
    /// What every class in the folder stands for, by the List Context that is replaced if that has it: the file of a class is there once, whichever List Contexts
    /// use it.
    /// </summary>
    public IReadOnlyList<EarlierEntity> Entities { get; }

    /// <summary>
    /// The Entities whose <c>ListSet</c>s are replaced: those of the List Context that has the name of the new one. If none has, the new one takes the place of
    /// whichever there are, as when the command gives it another name.
    /// </summary>
    public IReadOnlyList<EarlierEntity> ListSets { get; }

    /// <summary>The Entities of the other List Contexts, whose files stay as they are and go on using the classes.</summary>
    public IReadOnlyList<EarlierEntity> Elsewhere { get; }

    /// <summary>The members that the developer's own part of each class has, by the class's name. Nothing new can be called the same beside them.</summary>
    public ILookup<string, TakenName> Developers { get; }

    /// <summary>The types that the developer has in the folder, by their namespace. No new class can be called the same in it.</summary>
    public ILookup<string, TakenName> DevelopersTypes { get; }

    /// <summary>Reads them from the files that were generated earlier, and what is the developer's own from the others.</summary>
    /// <param name="files">The files.</param>
    /// <param name="contextName">The name of the List Context that is generated now.</param>
    /// <param name="lists">The Lists that it is generated from.</param>
    /// <exception cref="ScaffoldingException">Git left a conflict in a generated file.</exception>
    public static EarlierNames In(IReadOnlyList<ScaffoldedFile> files, string contextName, IReadOnlyList<SelectedList> lists)
    {
        ScaffoldedFile.RefuseConflicts(files);
        var byOrigin = files.ToLookup(f => f.WasGenerated);
        var generated = byOrigin[true].Select(f => f.Content).ToList();
        var siteRoles = lists.Select(l => l.SiteRole).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return new EarlierNames(
            lists,
            contextName,
            [.. generated.SelectMany(ListContextFile.Read).Select(e => e with { IsSiteRoleGone = !siteRoles.Contains(e.SiteRole) })],
            generated.SelectMany(EntityFile.PropertiesIn, (file, property) => (Class: EntityFile.ClassIn(file), property)).ToLookup(p => p.Class, p => p.property),
            byOrigin[false].SelectMany(file => DeveloperPart.MembersIn(file.Content), (file, own) => (own.Class, new TakenName(own.Member, $"a member of yours, in {file.Name}")))
                .ToLookup(own => own.Class, own => own.Item2),
            byOrigin[false].SelectMany(file => DeveloperPart.TypesIn(file.Content), (file, own) => (own.Namespace, new TakenName(own.Type, $"a type of yours, in {file.Name}")))
                .ToLookup(own => own.Namespace, own => own.Item2));
    }

    /// <summary>
    /// What the properties of a List's Entity stand for; none if the List is new. A property that no List Context maps is called what its column is called. The one with the
    /// item's id is among those, whose name no column gets.
    /// </summary>
    /// <param name="list">The List.</param>
    /// <param name="entityName">What its Entity is called now.</param>
    public IReadOnlyList<EarlierProperty> PropertiesOf(SelectedList list, string entityName)
    {
        var entities = EntitiesOf(list, entityName);
        var mapped = entities.SelectMany(e => e.Properties).DistinctBy(p => p.Name).ToList();
        var others = entities.Take(1).SelectMany(e => _properties[e.Name]).Except(mapped.Select(p => p.Name));
        return [.. mapped, .. others.Select(name => new EarlierProperty(name, Column: name, HoldsIds: false))];
    }

    /// <summary>
    /// One class as each List Context maps it that has it, the one that is replaced first: that need not know a column yet which another one maps. It is the class that the List
    /// has already, of several the one that has the name still. If it has none, it is the class of that name, unless its own List is still scaffolded. The List may be that one at
    /// another address, and code that saves through a property of the class must not save in another column.
    /// </summary>
    private IReadOnlyList<EarlierEntity> EntitiesOf(SelectedList list, string entityName)
    {
        var called = _all.Where(e => e.Name.Equals(entityName, StringComparison.OrdinalIgnoreCase)).ToList();
        var ofList = _all.Where(e => e.IsOf(list)).ToList();
        if ((ofList.Find(called.Contains) ?? ofList.FirstOrDefault()) is { } own)
        {
            return [.. ofList.Where(e => e.Name == own.Name)];
        }

        return called.Find(e => !_lists.Any(e.IsOf)) is { } before ? [.. called.Where(e => e.IsOfTheListOf(before))] : [];
    }
}
