using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>A task of ProjectTasks, and the task on the same Site that it depends on. Its properties are called what REST calls them too.</summary>
public sealed class ProjectTask
{
    public int Id { get; set; }
    public string? Title { get; set; }

    /// <summary>A Choice, which no Server Join projects, so that of an included task is fetched by its id.</summary>
    public string? Stage { get; set; }

    /// <summary>A Number, so a filter on that of the task it depends on takes a Reverse Walk.</summary>
    public double? Estimate { get; set; }
    public int? DependsOnId { get; set; }
    public ProjectTask? DependsOn { get; set; }
}

public sealed class ProjectTasksContext(ListContextOptions options) : ListContext(options)
{
    public ListSet<ProjectTask> Tasks { get; set; } = null!;

    protected override void OnModelCreating(ListModelBuilder model) =>
        model.Entity<ProjectTask>().ToList("Lists/ProjectTasks").InSiteRole("Project").HasOne(t => t.DependsOn).ViaLookup("DependsOn");
}

/// <summary>
/// One model on two Sites that exist already, Project Alpha and Project Charlie. Both have the List ProjectTasks, with the same columns
/// but tasks of its own, and what SharePoint numbers differs: the List's id, which the lookup points at, and the ids of its items.
/// Only read, and compared with what each Site's own REST API returns, so the tasks may be changed by hand.
/// </summary>
[Trait(TenantTests.Category, TenantTests.ExistingLists)]
public sealed class SwitchSiteTests(ITestOutputHelper output) : IAsyncLifetime
{
    private readonly Tenant _tenant = new(output, services => services.AddListContext<ProjectTasksContext>());

    public Task InitializeAsync() => Task.CompletedTask;

    public async Task DisposeAsync() => await _tenant.DisposeAsync();

    /// <summary>The schema of the Site used first serves the other one too, so each Site is the first once.</summary>
    [TenantTheory]
    [InlineData("ProjectAlpha", "ProjectCharlie")]
    [InlineData("ProjectCharlie", "ProjectAlpha")]
    public async Task One_model_reads_one_Site_then_another_and_then_the_first_again(string first, string second)
    {
        var (here, there) = (Site(first), Site(second));
        var (tasksHere, tasksThere) = (await AskSharePointAsync(here), await AskSharePointAsync(there));
        Assert.NotEqual(Shown(tasksHere), Shown(tasksThere)); // Or reading the wrong Site would go unnoticed.

        foreach (var (site, tasks) in new[] { (here, tasksHere), (there, tasksThere), (here, tasksHere) })
        {
            await using var project = _tenant.Context<ProjectTasksContext>(bind => bind.BindSiteRole("Project", site));
            await project.ValidateModelAsync();

            Assert.Equal(Shown(tasks), Shown(await project.Tasks.Include(t => t.DependsOn).ToListAsync()));

            var afterLongTask = project.Tasks.Include(t => t.DependsOn).Where(t => t.DependsOn!.Estimate > 5);
            var plan = await afterLongTask.ToQueryPlanAsync();
            Assert.Equal([QueryPlanStepKind.ReverseWalk, QueryPlanStepKind.Query, QueryPlanStepKind.FollowUpFetch], plan.Steps.Select(s => s.Kind));
            Assert.All(plan.Steps, step => Assert.Equal(site, step.Site));

            var expected = tasks.Where(t => t.DependsOn?.Estimate > 5).ToList();
            Assert.NotEmpty(expected);
            Assert.Equal(Shown(expected), Shown(await afterLongTask.ToListAsync()));
        }
    }

    private Uri Site(string project) => new(_tenant.Configuration[$"{project}:SiteRoles:Project"]!);

    /// <summary>The tasks of a Site as SharePoint's REST API returns them, without the library.</summary>
    private async Task<List<ProjectTask>> AskSharePointAsync(Uri site)
    {
        using var pnp = await _tenant.PnPContextAsync(site);
        var headers = new Dictionary<string, string> { ["Accept"] = "application/json;odata=nometadata" };
        var response = await pnp.Web.ExecuteRequestAsync(new ApiRequest(HttpMethod.Get, ApiRequestType.SPORest,
            $"_api/web/getlist('{site.AbsolutePath}/Lists/ProjectTasks')/items?$top=5000&$select=Id,Title,Stage,Estimate,DependsOnId", "", headers));
        var tasks = JsonDocument.Parse(response.Response).RootElement.GetProperty("value").Deserialize<List<ProjectTask>>()!;
        tasks.ForEach(task => task.DependsOn = tasks.Find(other => other.Id == task.DependsOnId));
        return tasks;
    }

    private static IEnumerable<(int, string?, string?, double?, int?, string?, string?)> Shown(IEnumerable<ProjectTask> tasks) =>
        tasks.OrderBy(t => t.Id).Select(t => (t.Id, t.Title, t.Stage, t.Estimate, t.DependsOnId, t.DependsOn?.Title, t.DependsOn?.Stage));
}
