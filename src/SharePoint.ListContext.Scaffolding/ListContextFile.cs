using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// Writes the file of the List Context: a <c>ListSet</c> and the mapping of every Entity, and the Sites their Lists are on. Reads what the names stand for in one that
/// was written earlier.
/// </summary>
internal static partial class ListContextFile
{
    public static string Write(IReadOnlyList<ScaffoldedEntity> entities, ScaffoldOptions options)
    {
        var code = new StringBuilder();
        code.Append(
            CultureInfo.InvariantCulture,
            $$"""
            {{CSharpText.Header}}

            {{(options.SuppressOnConfiguring ? "" : "using System;\n")}}using SharePoint.Lists;

            namespace {{options.Namespace}};

            /// <summary>The List Context of the scaffolded Lists.</summary>
            /// <param name="options">What the application sets, such as which Site each Site Role is bound to.</param>
            public partial class {{options.ContextName}}(ListContextOptions options) : ListContext(options)
            {

            """);
        foreach (var entity in entities)
        {
            code.Append(
                CultureInfo.InvariantCulture,
                $$"""
                    /// <summary>The items of the List <c>{{CSharpText.Comment(entity.List.Schema.Url)}}</c>.</summary>
                    public ListSet<{{entity.Name}}> {{entity.SetName}} { get; set; } = null!;


                """);
        }

        if (!options.SuppressOnConfiguring)
        {
            AppendSites(code, entities.Select(e => e.List).DistinctBy(l => l.SiteRole));
        }

        code.Append(
            """
                /// <inheritdoc />
                protected override void OnModelCreating(ListModelBuilder model)
                {

            """);
        foreach (var entity in entities)
        {
            AppendMapping(code, entity);
        }

        code.Append(
            """

                    OnModelCreatingPartial(model);
                }

                /// <summary>Your own configuration, written in another part of this class. It runs last, so it wins.</summary>
                partial void OnModelCreatingPartial(ListModelBuilder model);
            }

            """);
        return code.ToString().ReplaceLineEndings("\n");
    }

    /// <summary>
    /// The Entities in a file that <see cref="Write"/> wrote, in this version or an earlier one; none in any other file. If the form of the file is ever changed, this
    /// must go on reading the old one, or names change without a word when Lists are scaffolded again.
    /// </summary>
    public static IReadOnlyList<EarlierEntity> Read(string file)
    {
        var context = Class().Match(file).Groups["name"].Value;
        var sites = Binding().Matches(file).ToLookup(binding => TextIn(binding, "siteRole"), binding => TextIn(binding, "site"));
        var sets = Set().Matches(file).ToLookup(set => set.Groups["entity"].Value, set => set.Groups["name"].Value);
        return Mapping().Matches(file)
            .Where(mapping => sets.Contains(mapping.Groups["entity"].Value))
            .Select(mapping => EntityOf(mapping, context, sets[mapping.Groups["entity"].Value].First(), sites[TextIn(mapping, "siteRole")].FirstOrDefault()))
            .ToList();
    }

    /// <summary>
    /// The address that a List Context finds the List with this URL by. The library decodes it, since the browser gives it encoded, so a <c>%20</c> that is part of the URL itself is
    /// encoded once more. Any other URL stands as it is.
    /// </summary>
    public static string AddressOf(string url) => Uri.UnescapeDataString(url) == url ? url : url.Replace("%", "%25", StringComparison.Ordinal);

    private static EarlierEntity EntityOf(Match mapping, string context, string set, string? site)
    {
        return new EarlierEntity(context, mapping.Groups["entity"].Value, set, TextIn(mapping, "siteRole"), site, TextIn(mapping, "list"),
        [
            .. NamesOf("property").Zip(TextsOf("column"), (name, column) => new EarlierProperty(name, column, HoldsIds: false)),
            .. NamesOf("navigation").Zip(TextsOf("lookup"), (name, column) => new EarlierProperty(name, column, HoldsIds: false)),
            .. NamesOf("ids").Zip(TextsOf("lookup"), (name, column) => new EarlierProperty(name, column, HoldsIds: true)),
        ]);

        IEnumerable<string> NamesOf(string group) => mapping.Groups[group].Captures.Select(capture => capture.Value);

        IEnumerable<string> TextsOf(string group) => NamesOf(group).Select(CSharpText.TextOf);
    }

    private static string TextIn(Match match, string group) => CSharpText.TextOf(match.Groups[group].Value);

    [GeneratedRegex($@"^public partial class (?<name>{CSharpText.NamePattern})\(ListContextOptions ", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex Class();

    [GeneratedRegex($@"^\s*public ListSet<(?<entity>{CSharpText.NamePattern})> (?<name>{CSharpText.NamePattern}) ", RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex Set();

    /// <summary>What <see cref="AppendSites"/> writes for each Site Role.</summary>
    [GeneratedRegex(
        $@"^\s*options\.BindSiteRole\((?<siteRole>{CSharpText.LiteralPattern}), new Uri\((?<site>{CSharpText.LiteralPattern})\)\);",
        RegexOptions.Multiline | RegexOptions.CultureInvariant)]
    private static partial Regex Binding();

    /// <summary>What <see cref="AppendMapping"/> writes. A line that says anything else is passed over, since another version may have written it.</summary>
    [GeneratedRegex(
        $@"^\s*model\.Entity<(?<entity>{CSharpText.NamePattern})>\(\)" +
        $@"\s*\.ToList\((?<list>{CSharpText.LiteralPattern})\)" +
        $@"\s*\.InSiteRole\((?<siteRole>{CSharpText.LiteralPattern})\)" +
        $@"(\s*\.(HasColumnName\(e => e\.(?<property>{CSharpText.NamePattern}), (?<column>{CSharpText.LiteralPattern})\)" +
        $@"|Has(One|Many)\(e => e\.(?<navigation>{CSharpText.NamePattern})\)\.ViaLookup\((?<lookup>{CSharpText.LiteralPattern}), e => e\.(?<ids>{CSharpText.NamePattern})\)" +
        @"|[^\r\n]+))*",
        RegexOptions.Multiline | RegexOptions.CultureInvariant | RegexOptions.ExplicitCapture)]
    private static partial Regex Mapping();

    /// <summary>
    /// Appends the method that binds each Site Role to the Site its Lists were read from, so that the List Context works as it is, as
    /// one that Entity Framework scaffolds does (ADR 0007).
    /// </summary>
    /// <param name="code">The file so far.</param>
    /// <param name="lists">A List of each Site Role.</param>
    private static void AppendSites(StringBuilder code, IEnumerable<SelectedList> lists)
    {
        code.Append(
            """
                /// <summary>Binds the Sites the Lists were scaffolded from. A Site the application binds itself wins over these.</summary>
                protected override void OnConfiguring(ListContextOptions options)
                {

            """);
        foreach (var list in lists)
        {
            code.Append(
                CultureInfo.InvariantCulture,
                $$"""
                        options.BindSiteRole({{CSharpText.Literal(list.SiteRole)}}, new Uri({{CSharpText.Literal(list.Site.AbsoluteUri)}}));

                """);
        }

        code.Append(
            """
                }


            """);
    }

    /// <summary>Appends the statement that maps an Entity: its List, the columns not named like their property, the one that is only read, and its navigations.</summary>
    private static void AppendMapping(StringBuilder code, ScaffoldedEntity entity)
    {
        code.Append(
            CultureInfo.InvariantCulture,
            $$"""
                    model.Entity<{{entity.Name}}>()
                        .ToList({{CSharpText.Literal(AddressOf(entity.List.Schema.Url))}})
                        .InSiteRole({{CSharpText.Literal(entity.List.SiteRole)}})
            """);
        foreach (var property in entity.Properties.Where(p => p.Ids is null && p.Name != p.Column.InternalName))
        {
            code.Append(
                CultureInfo.InvariantCulture,
                $$"""

                            .HasColumnName(e => e.{{property.Name}}, {{CSharpText.Literal(property.Column.InternalName)}})
                """);
        }

        foreach (var status in entity.Properties.Where(p => p.Column.IsApprovalStatus))
        {
            code.Append(
                CultureInfo.InvariantCulture,
                $$"""

                            .HasReadOnlyColumn(e => e.{{status.Name}})
                """);
        }

        foreach (var navigation in entity.Properties.Where(p => p.Ids is not null))
        {
            code.Append(
                CultureInfo.InvariantCulture,
                $$"""

                            .{{(ColumnTypes.IsMultiValueLookup(navigation.Column) ? "HasMany" : "HasOne")}}(e => e.{{navigation.Name}}).ViaLookup({{CSharpText.Literal(navigation.Column.InternalName)}}, e => e.{{navigation.Ids!.Name}})
                """);
        }

        code.Append(";\n");
    }
}
