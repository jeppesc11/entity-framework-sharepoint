using System.Globalization;
using System.Net.Http.Headers;
using System.Security;
using System.Text;
using System.Text.Json;
using PnP.Core.Services;

namespace SharePoint.Lists.IntegrationTests;

/// <summary>
/// The term set a run's managed metadata columns use, in a Site's site collection term group, created and deleted through
/// CSOM's taxonomy API: the app may not use Microsoft Graph's term store (403), but as a Site's owner it manages that
/// Site's own term group. Nothing outside the run's Sites is created.
/// </summary>
/// <param name="TermStoreId">The tenant's term store.</param>
/// <param name="GroupId">The Site's site collection term group.</param>
/// <param name="TermSetId">The run's term set.</param>
/// <param name="Terms">Its terms, by label.</param>
public sealed record SiteTermGroup(Guid TermStoreId, Guid GroupId, Guid TermSetId, IReadOnlyDictionary<string, Guid> Terms)
{
    private const string Session = """<StaticMethod Id="0" Name="GetTaxonomySession" TypeId="{981cbc68-9edc-4f8d-872f-71146fcbb84f}"/><Method Id="1" ParentId="0" Name="GetDefaultSiteCollectionTermStore"/>""";

    /// <summary>Creates a term set holding <paramref name="labels"/> in the site collection term group of <paramref name="site"/>.</summary>
    public static async Task<SiteTermGroup> CreateAsync(PnPContext site, string termSet, IReadOnlyList<string> labels)
    {
        var setId = Guid.NewGuid();
        var terms = labels.ToDictionary(label => label, _ => Guid.NewGuid());
        var paths = new StringBuilder(Session)
            .Append("""<StaticProperty Id="2" TypeId="{3747adcd-a3c3-41b9-bfab-4a64dd2f1e0a}" Name="Current"/><Property Id="3" ParentId="2" Name="Site"/>""")
            .Append("""<Method Id="4" ParentId="1" Name="GetSiteCollectionGroup"><Parameters><Parameter ObjectPathId="3"/><Parameter Type="Boolean">true</Parameter></Parameters></Method>""")
            .Append($"""<Method Id="5" ParentId="4" Name="CreateTermSet"><Parameters><Parameter Type="String">{SecurityElement.Escape(termSet)}</Parameter><Parameter Type="Guid">{Braced(setId)}</Parameter><Parameter Type="Int32">1033</Parameter></Parameters></Method>""");
        var actions = new StringBuilder("""<ObjectPath Id="10" ObjectPathId="1"/><ObjectPath Id="11" ObjectPathId="4"/>""")
            .Append("""<Query Id="12" ObjectPathId="1"><Query SelectAllProperties="false"><Properties><Property Name="Id" ScalarProperty="true"/></Properties></Query></Query>""")
            .Append("""<Query Id="13" ObjectPathId="4"><Query SelectAllProperties="false"><Properties><Property Name="Id" ScalarProperty="true"/></Properties></Query></Query>""")
            .Append("""<ObjectPath Id="14" ObjectPathId="5"/>""");
        var path = 20;
        foreach (var (label, id) in terms)
        {
            paths.Append($"""<Method Id="{path}" ParentId="5" Name="CreateTerm"><Parameters><Parameter Type="String">{SecurityElement.Escape(label)}</Parameter><Parameter Type="Int32">1033</Parameter><Parameter Type="Guid">{Braced(id)}</Parameter></Parameters></Method>""");
            actions.Append($"""<ObjectPath Id="{path + 100}" ObjectPathId="{path}"/>""");
            path++;
        }

        actions.Append("""<Method Name="CommitAll" Id="15" ObjectPathId="1"/>""");
        using var response = await ProcessQueryAsync(site, actions.ToString(), paths.ToString());
        var store = GuidOf(response.RootElement, 12);
        var group = GuidOf(response.RootElement, 13);
        return new SiteTermGroup(store, group, setId, terms);
    }

    /// <summary>Deletes the term group with <paramref name="groupId"/> and its term sets.</summary>
    public static async Task DeleteGroupAsync(PnPContext site, Guid groupId)
    {
        var group = $"""<Method Id="2" ParentId="1" Name="GetGroup"><Parameters><Parameter Type="Guid">{Braced(groupId)}</Parameter></Parameters></Method>""";
        using var sets = await ProcessQueryAsync(site,
            """<ObjectPath Id="10" ObjectPathId="2"/><Query Id="11" ObjectPathId="3"><Query SelectAllProperties="false"><Properties/></Query><ChildItemQuery SelectAllProperties="false"><Properties><Property Name="Id" ScalarProperty="true"/></Properties></ChildItemQuery></Query>""",
            Session + group + """<Property Id="3" ParentId="2" Name="TermSets"/>""");
        var paths = new StringBuilder(Session).Append(group);
        var actions = new StringBuilder();
        var path = 20;
        foreach (var set in ChildrenOf(sets.RootElement, 11))
        {
            paths.Append($"""<Method Id="{path}" ParentId="1" Name="GetTermSet"><Parameters><Parameter Type="Guid">{Braced(ParseGuid(set.GetProperty("Id")))}</Parameter></Parameters></Method>""");
            actions.Append($"""<Method Name="DeleteObject" Id="{path + 100}" ObjectPathId="{path}"/>""");
            path++;
        }

        actions.Append("""<Method Name="DeleteObject" Id="10" ObjectPathId="2"/><Method Name="CommitAll" Id="11" ObjectPathId="1"/>""");
        using var deleted = await ProcessQueryAsync(site, actions.ToString(), paths.ToString());
    }

    /// <summary>The term groups whose names start with <paramref name="prefix"/>, by id.</summary>
    public static async Task<IReadOnlyList<(Guid Id, string Name)>> FindGroupsAsync(PnPContext site, string prefix)
    {
        using var groups = await ProcessQueryAsync(site,
            """<Query Id="10" ObjectPathId="2"><Query SelectAllProperties="false"><Properties/></Query><ChildItemQuery SelectAllProperties="false"><Properties><Property Name="Name" ScalarProperty="true"/><Property Name="Id" ScalarProperty="true"/></Properties></ChildItemQuery></Query>""",
            Session + """<Property Id="2" ParentId="1" Name="Groups"/>""");
        return ChildrenOf(groups.RootElement, 10)
            .Select(g => (Id: ParseGuid(g.GetProperty("Id")), Name: g.GetProperty("Name").GetString()!))
            .Where(g => g.Name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            .ToList();
    }

    /// <summary>One for every request: a new one each time would open a connection each time.</summary>
    private static readonly HttpClient Http = new();

    private const string RegionalSettings =
        """<StaticProperty Id="1" TypeId="{3747adcd-a3c3-41b9-bfab-4a64dd2f1e0a}" Name="Current"/><Property Id="2" ParentId="1" Name="Web"/><Property Id="3" ParentId="2" Name="RegionalSettings"/>""";

    /// <summary>Sets a Site's time zone, by SharePoint's id.</summary>
    public static async Task SetTimeZoneAsync(PnPContext site, int id) =>
        (await ProcessQueryAsync(site,
            """<SetProperty Id="10" ObjectPathId="3" Name="TimeZone"><Parameter ObjectPathId="5"/></SetProperty><Method Name="Update" Id="11" ObjectPathId="3"/>""",
            RegionalSettings + $"""<Property Id="4" ParentId="3" Name="TimeZones"/><Method Id="5" ParentId="4" Name="GetById"><Parameters><Parameter Type="Int32">{id}</Parameter></Parameters></Method>""")).Dispose();

    /// <summary>What SharePoint makes of each UTC instant in the Site's time zone.</summary>
    public static async Task<IReadOnlyList<DateTime>> ToLocalTimeAsync(PnPContext site, IReadOnlyList<DateTime> instants)
    {
        using var converted = await ProcessQueryAsync(site,
            string.Concat(instants.Select((instant, i) =>
                $"""<Method Name="UTCToLocalTime" Id="{100 + i}" ObjectPathId="4"><Parameters><Parameter Type="DateTime">{instant.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture)}</Parameter></Parameters></Method>""")),
            RegionalSettings + """<Property Id="4" ParentId="3" Name="TimeZone"/>""");

        // A CSOM date is /Date(year,month,day,hour,minute,second,millisecond)/, its month counted from 0.
        return instants
            .Select((_, i) => ResultOf(converted.RootElement, 100 + i).GetString()!.Replace("/Date(", "").Replace(")/", "").Split(',').Select(int.Parse).ToArray())
            .Select(p => new DateTime(p[0], p[1] + 1, p[2], p[3], p[4], p[5]))
            .ToList();
    }

    /// <summary>The name SharePoint gives a Site's site collection term group.</summary>
    public static string SiteCollectionGroupName(Uri site) => $"Site Collection - {site.Host}-{site.AbsolutePath.Trim('/').Replace('/', '-')}";

    /// <summary>Sends a CSOM request to <paramref name="site"/>, authenticated as its PnP.Core context is; throws for an error.</summary>
    private static async Task<JsonDocument> ProcessQueryAsync(PnPContext site, string actions, string objectPaths)
    {
        var body = $"""<Request xmlns="http://schemas.microsoft.com/sharepoint/clientquery/2009" SchemaVersion="15.0.0.0" LibraryVersion="16.0.0.0" ApplicationName="SharePoint.ListContext.IntegrationTests"><Actions>{actions}</Actions><ObjectPaths>{objectPaths}</ObjectPaths></Request>""";
        var token = await site.AuthenticationProvider.GetAccessTokenAsync(site.Uri);
        using var request = new HttpRequestMessage(HttpMethod.Post, new Uri($"{site.Uri.ToString().TrimEnd('/')}/_vti_bin/client.svc/ProcessQuery"))
        {
            Content = new StringContent(body, Encoding.UTF8, "text/xml"),
        };
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var response = await Http.SendAsync(request);
        var text = await response.Content.ReadAsStringAsync();
        response.EnsureSuccessStatusCode();
        var json = JsonDocument.Parse(text);
        if (json.RootElement[0].GetProperty("ErrorInfo") is { ValueKind: JsonValueKind.Object } error)
        {
            var message = error.GetProperty("ErrorMessage").GetString();
            json.Dispose();
            throw new InvalidOperationException($"CSOM request to {site.Uri} failed: {message}");
        }

        return json;
    }

    /// <summary>The object CSOM returned for the action with <paramref name="actionId"/>: it follows the action's id in the response.</summary>
    private static JsonElement ResultOf(JsonElement response, int actionId)
    {
        var items = response.EnumerateArray().ToList();
        var at = items.FindIndex(i => i.ValueKind == JsonValueKind.Number && i.GetInt32() == actionId);
        return at >= 0 ? items[at + 1] : throw new InvalidOperationException($"CSOM returned no result for action {actionId}.");
    }

    private static Guid GuidOf(JsonElement response, int actionId) => ParseGuid(ResultOf(response, actionId).GetProperty("Id"));

    private static IEnumerable<JsonElement> ChildrenOf(JsonElement response, int actionId) =>
        ResultOf(response, actionId).GetProperty("_Child_Items_").EnumerateArray().ToList();

    /// <summary>A Guid as a CSOM parameter takes it, in braces.</summary>
    private static string Braced(Guid id) => "{" + id + "}";

    /// <summary>A CSOM Guid, written <c>/Guid(…)/</c>.</summary>
    private static Guid ParseGuid(JsonElement value) => Guid.Parse(value.GetString()!.Replace("/Guid(", "").Replace(")/", ""));
}
