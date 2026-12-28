using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.Tool;

/// <summary>A file in the folder that the tool generated before, and not this time. It is left as it is.</summary>
/// <param name="Path">Its full path.</param>
/// <param name="Content">Its text.</param>
internal sealed record LeftOverFile(string Path, string Content)
{
    /// <summary>
    /// What to say of each file, by what it is. A class can hide what the generated code uses, a List Context goes on using classes that this run may have changed, and the classes that
    /// only such a List Context uses are not to be deleted before it.
    /// </summary>
    /// <param name="files">Every file that is left over.</param>
    /// <param name="written">Those that were written.</param>
    public static IEnumerable<string> WarningsOf(IReadOnlyList<LeftOverFile> files, IReadOnlyList<ScaffoldedFile> written)
    {
        var used = files.SelectMany(f => ListContextFile.Read(f.Content)).ToList();
        var classes = written.Select(f => EntityFile.ClassIn(f.Content)).ToHashSet(StringComparer.Ordinal);
        return files.Select(f => $"{f.Path} was generated before, but not this time. {AdviceOn(f)}");

        string AdviceOn(LeftOverFile file)
        {
            var name = EntityFile.ClassIn(file.Content);
            if (Names.IsTypeInUse(name))
            {
                return $"Delete it: its class {name} hides the type of that name that the generated code uses, and a List Context with a property of that type throws when it is first used.";
            }

            if (ListContextFile.Read(file.Content) is { Count: > 0 } entities)
            {
                return $"It is a List Context of its own, and uses {ChangedOf(entities)} Delete it, if you do not need it.";
            }

            var users = used.Where(e => e.Name == name).Select(e => e.ContextName).Distinct().ToList();
            return users.Count > 0
                ? $"{CodeGenerator.Joined(users)} {(users.Count == 1 ? "uses" : "use")} it. Delete it with that, if you do not need them."
                : "Its List is no longer scaffolded, or its class has another name. It was not deleted; delete it yourself if you do not need it.";
        }

        string ChangedOf(IReadOnlyList<EarlierEntity> entities) =>
            entities.Select(e => e.Name).Where(classes.Contains).ToList() is { Count: > 0 } changed
                ? $"{CodeGenerator.Joined(changed)}, which {(changed.Count == 1 ? "was" : "were")}. " +
                    $"If {(changed.Count == 1 ? "it" : "they")} got a new property, its queries can fail: scaffold it again with the command that made it."
                : "none of the classes that were.";
    }
}
