using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace SharePoint.Lists.Scaffolding;

/// <summary>Writes the file of one Entity, and reads the names in one that was written earlier.</summary>
internal static partial class EntityFile
{
    /// <param name="entity">The Entity.</param>
    /// <param name="entities">Every Entity, among them those its navigations lead to.</param>
    /// <param name="options">What the generated code is called.</param>
    public static string Write(ScaffoldedEntity entity, IReadOnlyList<ScaffoldedEntity> entities, ScaffoldOptions options)
    {
        var code = new StringBuilder();
        code.Append(
            CultureInfo.InvariantCulture,
            $$"""
            {{CSharpText.Header}}

            {{Usings(entity)}}namespace {{options.Namespace}};

            /// <summary>An item of the List <c>{{CSharpText.Comment(entity.List.Schema.Url)}}</c>.</summary>
            public partial class {{entity.Name}}
            {
                /// <summary>The item's id.</summary>
                public int Id { get; set; }

            """);
        var isLookedUp = entities.Any(e => e.Properties.Any(p => p.Ids is not null && !ColumnTypes.IsMultiValueLookup(p.Column) && e.List.PointsAt(entity.List, p.Column)));
        foreach (var property in entity.Properties)
        {
            var filtered = isLookedUp ? FilteredThroughLookup(property.Column) : null;
            var column = CSharpText.Comment(property.Column.DisplayName);
            if (property.Ids is not { } ids)
            {
                Append(filtered is null ? column : $"{column}: {filtered}.", property.Type, property.Name);
                continue;
            }

            var saved = ColumnTypes.IsMultiValueLookup(property.Column) ? "the items' ids, which are what is saved" : "the item's id, which is what is saved";
            Append($"{column}: {saved}{(filtered is null ? "" : $"; {filtered}")}.", ids.Type, ids.Name);
            Append($"{column}: {Included(property.Column, entities.First(e => entity.List.PointsAt(e.List, property.Column)))}", property.Type, property.Name);

            void Append(string summary, PropertyType type, string name) =>
                code.Append(
                    CultureInfo.InvariantCulture,
                    $$"""

                        /// <summary>{{summary}}</summary>
                    {{Remarks(property.Column)}}    public {{type.Name}} {{name}} { get; set; }

                    """);
        }

        return code.Append("}\n").ToString().ReplaceLineEndings("\n");
    }

    /// <summary>The class in a file that <see cref="Write"/> wrote; empty for any other file.</summary>
    public static string ClassIn(string file) => Class().Match(file).Groups["name"].Value;

    /// <summary>The properties of that class, the one with the item's id among them.</summary>
    public static IEnumerable<string> PropertiesIn(string file) => Property().Matches(file).Select(property => property.Groups["name"].Value);

    [GeneratedRegex($@"^public partial class (?<name>{CSharpText.NamePattern})\s*\{{", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex Class();

    [GeneratedRegex($@"^\s*public \S+ (?<name>{CSharpText.NamePattern}) \{{ get; set; \}}", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex Property();

    /// <summary>
    /// What a navigation holds, and what <c>Include</c> comes to there, and a filter if it holds several items. Whether SharePoint joins the item or the library fetches it separately makes no
    /// difference to the code that includes it, so this is where a developer sees it while writing that (ADR 0008).
    /// </summary>
    /// <param name="lookup">The lookup column it follows.</param>
    /// <param name="referenced">The Entity it leads to.</param>
    private static string Included(ColumnSchema lookup, ScaffoldedEntity referenced)
    {
        if (ColumnTypes.IsMultiValueLookup(lookup))
        {
            return "the items themselves, which <c>Include</c> fills. They are fetched separately, since SharePoint cannot join through a lookup with several values." +
                " Filtering on any column of theirs but the id takes one more request.";
        }

        return "the item itself, which <c>Include</c> fills. SharePoint joins it" +
            (referenced.Properties.All(p => ColumnTypes.ComesWithJoin(p.Column)) ? "." : ", but columns such as choices, people and lookups are fetched separately.");
    }

    /// <summary>
    /// What a filter on a column takes where it goes through a lookup, for a developer to see while writing one: the library finds the items first, in a request of its own, unless
    /// the condition is part of the join. <c>null</c> where it always is.
    /// </summary>
    private static string? FilteredThroughLookup(ColumnSchema column) =>
        column switch
        {
            { Type: "Text" } => null,
            { Type: "Calculated", ResultType: "Text" } =>
                "through a lookup, filtering on a part of this, with <c>Contains</c> or <c>StartsWith</c>, takes one more request",
            _ => "through a lookup, filtering on this takes one more request",
        };

    /// <summary>What a column takes: whether a value is required, its choices, that it takes none, or what its numbers mean. Empty if there is nothing to say.</summary>
    private static string Remarks(ColumnSchema column)
    {
        var remarks = new List<string>();
        if (column.ResultType is not null)
        {
            remarks.Add("Calculated by SharePoint, and never saved.");
        }

        if (column.IsApprovalStatus)
        {
            remarks.Add("0 is approved, 1 rejected, 2 pending, 3 a draft, and 4 scheduled. It is only read, and never saved.");
        }

        if (column.Required)
        {
            remarks.Add("Required.");
        }

        if (column.Choices.Count > 0)
        {
            remarks.Add($"Choices: {string.Join(", ", column.Choices.Select(c => $"<c>{CSharpText.Comment(c)}</c>"))}.");
        }

        return remarks.Count == 0 ? "" : $"    /// <remarks>{string.Join(' ', remarks)}</remarks>\n";
    }

    /// <summary>The using directives the properties' types need, and an empty line after them, if any.</summary>
    private static string Usings(ScaffoldedEntity entity)
    {
        var usings = entity.Properties
            .SelectMany(p => p.Type.Namespaces)
            .Distinct()
            .OrderBy(n => n.StartsWith("System", StringComparison.Ordinal) ? 0 : 1)
            .ThenBy(n => n, StringComparer.Ordinal)
            .Select(n => $"using {n};\n")
            .ToList();
        return usings.Count == 0 ? "" : string.Concat(usings) + "\n";
    }
}
