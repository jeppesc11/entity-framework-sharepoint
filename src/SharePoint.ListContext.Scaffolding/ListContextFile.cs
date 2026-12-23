using System.Globalization;
using System.Text;

namespace SharePoint.Lists.Scaffolding;

/// <summary>Writes the file of the List Context: a <c>ListSet</c> and the mapping of every Entity, and the Sites their Lists are on.</summary>
internal static class ListContextFile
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

    /// <summary>Appends the statement that maps an Entity: its List, the columns not named like their property, and its navigations.</summary>
    private static void AppendMapping(StringBuilder code, ScaffoldedEntity entity)
    {
        code.Append(
            CultureInfo.InvariantCulture,
            $$"""
                    model.Entity<{{entity.Name}}>()
                        .ToList({{CSharpText.Literal(entity.List.Schema.Url)}})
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
