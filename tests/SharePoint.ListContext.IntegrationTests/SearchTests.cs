using Microsoft.Extensions.DependencyInjection;
using PnP.Core;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// A course. SharePoint brings no choice along in a join, so a List that is searched through one in CAML has a column next to each that calculates its text.
/// </summary>
public sealed class ItCourse
{
    public int Id { get; set; }
    public string? CalcCountry { get; set; }
    public string? CalcArea { get; set; }
    public string? CalcLevel { get; set; }
}

public sealed class ItDiploma
{
    public int Id { get; set; }
    public string? Title { get; set; }
    public string? ContentTypeId { get; set; }
    public int? CourseId { get; set; }
    public ItCourse? Course { get; set; }
}

public sealed class ItDiplomasContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ItDiploma> Diplomas { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model)
    {
        model.Entity<ItCourse>().ToList("Lists/ItCourses").InSiteRole("CustomerSite");
        model.Entity<ItDiploma>().ToList("Lists/ItDiplomas").InSiteRole("CustomerSite").HasOne(d => d.Course).ViaLookup("Course");
    }
}

/// <summary>
/// A search as applications have written it in CAML, with a join: by fields that may be left empty of the related List, or by ids of its items, among the items of
/// one content type. It is held against the same CAML, and against what is in the Lists.
/// </summary>
[Collection(CrossSitesCollection.Name)]
public sealed class SearchTests(CrossSites sites, ITestOutputHelper output) : IAsyncLifetime
{
    private const string Diploma = "0x0100C1D2E3F40516273849A5B6C7D8E9F102";

    /// <summary>The courses, whose ids are their places from 1.</summary>
    private static readonly (string Country, string Area, string Level)[] Courses =
        [("Denmark", "IT, HR", "Basic"), ("Sweden", "IT", "Basic"), ("All", "HR", "Expert"), ("All", "IT", "Basic and more"), ("Sweden", "HR", "Expert"), ("Denmark", "Sales", "Expert")];

    /// <summary>The course of each diploma, whose ids are their places from 1: of none, or of one that is gone, too. The last three are no diplomas.</summary>
    private static readonly int?[] CourseOf = [1, 2, 3, 4, 5, 6, null, 7, 1, 2, 3, 4, 5, 1, 4, null];

    /// <summary>Every way to fill in the fields. The last id is the one of the course that is gone.</summary>
    private static readonly IReadOnlyList<Search> Searches =
    [
        .. from country in new[] { null, "Denmark" }
           from area in new[] { null, "IT" }
           from level in new[] { null, "Basic" }
           from ids in new int[][] { [], [2, 5], [3, 7] }
           select new Search(country, area, level, ids),
    ];

    private readonly Tenant _tenant = new(output, services => services.AddListContext<ItDiplomasContext>(options => options.BindSiteRole("CustomerSite", sites.Customer1)));

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    [TenantFact]
    public async Task It_finds_what_a_join_in_CAML_does_and_what_that_cannot_search_for()
    {
        using var site = await _tenant.PnPContextAsync(sites.Customer1);
        var (list, diploma) = await AddListsAsync(site);
        await using var context = _tenant.Context<ItDiplomasContext>();
        foreach (var search in Searches)
        {
            var (country, area, level, ids) = search;
            var isSearch = country != null || area != null || level != null;
            var query = context.Diplomas
                .Where(d => d.ContentTypeId == diploma)
                .Where(d =>
                    (isSearch
                        && (country == null || d.Course!.CalcCountry == country || d.Course.CalcCountry == "All")
                        && (area == null || d.Course!.CalcArea!.Contains(area))
                        && (level == null || d.Course!.CalcLevel!.Contains(level)))
                    || ids.Contains(d.CourseId!.Value))
                .Select(d => new { d.Id, d.Course!.CalcCountry, d.Course.CalcArea, d.Course.CalcLevel });
            var found = (await query.ToListAsync()).OrderBy(d => d.Id).ToList();

            var meant = Enumerable.Range(1, CourseOf.Length - 3).Where(id => CourseOf[id - 1] is { } course && (ids.Contains(course) || (isSearch && search.Finds(course)))).ToList();
            Assert.Equal((search, string.Join(' ', meant)), (search, string.Join(' ', found.Select(d => d.Id))));
            Assert.All(found, d => Assert.Equal(CourseOf[d.Id - 1] is <= 6 and { } course ? Courses[course - 1] : default, (d.CalcCountry, d.CalcArea, d.CalcLevel)!));

            // A join has a number that a formula gives as another text, so the library asks the courses themselves: which of them are meant, and what they hold.
            var steps = (await query.ToQueryPlanAsync()).Steps.Select(step => step.Kind);
            Assert.Equal(isSearch ? [QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch] : [QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch], steps);

            // Without a part of a text to look for, CAML can ask for it in one request, and finds the same but for the courses that are gone.
            if (area is null && level is null)
            {
                Assert.Equal((search, string.Join(' ', meant.Where(id => CourseOf[id - 1] <= 6))), (search, string.Join(' ', await FindAsync(list, search.ToCaml(diploma)))));
            }
        }

        // SharePoint does not look for a part of what a calculated column gives where the join brings it along: that ends in an error of its database.
        await Assert.ThrowsAnyAsync<PnPException>(() => FindAsync(list, """<Contains><FieldRef Name="CalcArea" /><Value Type="Text">IT</Value></Contains>"""));
    }

    private static async Task<List<int>> FindAsync(IList list, string where)
    {
        var fields = string.Concat(new[] { "CalcCountry", "CalcArea", "CalcLevel" }.Select(name => $"""<Field Name="{name}" Type="Lookup" List="Courses" ShowField="{name}" />"""));
        list.Items.Clear();
        var result = await list.LoadItemsByCamlQueryViaCsomAsync(new CamlQueryOptions
        {
            ViewXml = $"""<View Scope="Recursive"><Query><Where>{where}</Where></Query><Joins><Join Type="INNER" ListAlias="Courses"><Eq><FieldRef Name="Course" RefType="Id" /><FieldRef List="Courses" Name="Id" /></Eq></Join></Joins><ProjectedFields>{fields}</ProjectedFields></View>""",
        });
        return result.Items.Select(item => item.Id).Order().ToList();
    }

    /// <summary>Makes both Lists, and gives the second as PnP.Core needs it for CAML, and the id its content type has there.</summary>
    private async Task<(IList Diplomas, string ContentType)> AddListsAsync(PnPContext site)
    {
        var courses = await site.Web.Lists.AddAsync("ItCourses", ListTemplateType.GenericList);
        foreach (var name in new[] { "Country", "Area", "Level" })
        {
            await courses.Fields.AddChoiceAsync(name, new FieldChoiceOptions { Choices = ["Any"], FillInChoice = true });
            await courses.Fields.AddCalculatedAsync($"Calc{name}", new FieldCalculatedOptions { Formula = $"=[{name}]", OutputType = FieldType.Text });
        }

        foreach (var (country, area, level) in Courses)
        {
            await courses.Items.AddAsync(new Dictionary<string, object> { ["Title"] = "A course", ["Country"] = country, ["Area"] = area, ["Level"] = level });
        }

        await site.Web.ContentTypes.AddAsync(Diploma, "ItDiploma", "", "ListContext integration");
        var diplomas = await site.Web.Lists.AddAsync("ItDiplomas", ListTemplateType.GenericList);
        diplomas.ContentTypesEnabled = true;
        await diplomas.UpdateAsync();
        await diplomas.ContentTypes.AddAvailableContentTypeAsync(Diploma);
        await diplomas.Fields.AddLookupAsync("Course", new FieldLookupOptions { LookupListId = courses.Id, LookupFieldName = "Title" });
        var types = (await site.Web.Lists.GetByTitleAsync("ItDiplomas", l => l.ContentTypes.QueryProperties(c => c.StringId, c => c.Name))).ContentTypes.AsRequested().ToList();
        var (diploma, item) = (types.Single(c => c.Name == "ItDiploma").StringId, types.Single(c => c.Name == "Item").StringId);
        await using (var context = _tenant.Context<ItDiplomasContext>())
        {
            context.Diplomas.AddRange(CourseOf.Select((course, i) => new ItDiploma { Title = "A diploma", CourseId = course, ContentTypeId = i < CourseOf.Length - 3 ? diploma : item }));
            await context.SaveChangesAsync();
        }

        return (await site.Web.Lists.GetByTitleAsync("ItDiplomas", l => l.Fields.QueryProperties(f => f.InternalName, f => f.FieldTypeKind, f => f.TypeAsString, f => f.Title)), diploma);
    }

    /// <summary>What a user fills in, <c>null</c> for a field that is left empty.</summary>
    private sealed record Search(string? Country, string? Area, string? Level, int[] Ids)
    {
        /// <summary>Whether what is filled in, but for the ids, fits a course that there is.</summary>
        public bool Finds(int course) =>
            course <= Courses.Length && Courses[course - 1] is var (country, area, level)
            && (Country is null || country == Country || country == "All") && (Area is null || area.Contains(Area)) && (Level is null || level.Contains(Level));

        /// <summary>The search by country or ids as a library for CAML writes it.</summary>
        public string ToCaml(string contentType)
        {
            var either = Ids.Select(id => $"""<Eq><FieldRef Name="Course" LookupId="True" /><Value Type="Lookup">{id}</Value></Eq>""").ToList();
            either.AddRange(new[] { Country, "All" }.Where(_ => Country is not null).Select(value => $"""<Eq><FieldRef Name="CalcCountry" /><Value Type="Text">{value}</Value></Eq>"""));
            var condition = either.DefaultIfEmpty("""<IsNull><FieldRef Name="ID" /></IsNull>""").Aggregate((left, right) => $"<Or>{left}{right}</Or>");
            return $"""<And>{condition}<Eq><FieldRef Name="ContentTypeId" /><Value Type="Text">{contentType}</Value></Eq></And>""";
        }

        public override string ToString() => $"country {Country}, area {Area}, level {Level}, ids {string.Join('+', Ids)}";
    }
}
