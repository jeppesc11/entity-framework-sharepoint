using System.Globalization;
using System.Text.Json;
using PnP.Core;
using PnP.Core.Model;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;

namespace SharePoint.Lists.Scaffolding;

/// <summary>Reads Lists' schemas from SharePoint through PnP.Core.</summary>
/// <remarks>
/// The unit tests have PnP.Core read over a stubbed connection. That SharePoint answers as the stub does is verified by the integration suite, against a tenant.
/// </remarks>
/// <param name="contexts">PnP.Core's factory, whose default authentication provider signs in.</param>
internal sealed class PnPCoreSchemaReader(IPnPContextFactory contexts) : ISchemaReader
{
    /// <summary>Has SharePoint answer without anything besides what was asked for.</summary>
    private static readonly Dictionary<string, string> PlainJson = new() { ["Accept"] = "application/json;odata=nometadata" };

    /// <inheritdoc />
    public async Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken)
    {
        using var context = await OpenAsync(site).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        try
        {
            await context.Web.LoadAsync(w => w.Lists.QueryProperties(
                l => l.Id, l => l.Hidden, l => l.IsSystemList, l => l.IsCatalog, l => l.BaseType,
                l => l.RootFolder.QueryProperties(f => f.ServerRelativeUrl))).ConfigureAwait(false);
        }
        catch (Exception error) when (IsFailedRequest(error))
        {
            throw NotRead($"Site {site}", error);
        }

        // The Site's path as SharePoint spells it, not percent-encoded, as in RootFolder.ServerRelativeUrl; "/" for the root Site.
        var sitePath = Uri.UnescapeDataString(context.Uri.AbsolutePath).TrimEnd('/') + "/";
        return context.Web.Lists.AsRequested()
            .Select(l => new SiteList(l.Id, l.RootFolder.ServerRelativeUrl[sitePath.Length..])
            {
                Hidden = l.Hidden,
                IsSystem = l.IsSystemList || l.IsCatalog,
                IsDocumentLibrary = l.BaseType == ListBaseType.DocumentLibrary,
            })
            .ToList();
    }

    /// <inheritdoc />
    public async Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken)
    {
        UseOneCulture();
        using var context = await OpenAsync(site).ConfigureAwait(false);
        var language = await LanguageAsync(context, site).ConfigureAwait(false);
        var read = new List<ListSchema>();
        var problems = new List<string>();
        foreach (var list in lists)
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                read.Add(await ReadListAsync(context, site, list, language).ConfigureAwait(false));
            }
            catch (ScaffoldingException error)
            {
                problems.AddRange(error.Problems);
            }
        }

        return problems.Count == 0 ? read : throw new ScaffoldingException(problems);
    }

    /// <summary>
    /// Has PnP.Core do the same whatever the caller's culture is. PnP.Core 1.18 and 1.19 find the address of the Site in that of a request by the culture of the thread, and in Thai a batch goes
    /// to a wrong one. Finding the Lists takes no batch, and gives the same in any culture. Only an async method may call this: .NET gives whoever called that their own culture back. The sign-in sees it too.
    /// </summary>
    private static void UseOneCulture() => CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;

    private static async Task<ListSchema> ReadListAsync(PnPContext context, Uri site, SiteList found, string? language)
    {
        var list = await LoadAsync(context, site, found).ConfigureAwait(false);
        var fields = list.Fields.AsRequested().ToList();
        var named = fields.Where(f => !f.Hidden || (list.EnableModeration && f.InternalName == ColumnSchema.ApprovalStatus));
        var names = await NamesAsync(context, site, found, named, language).ConfigureAwait(false);
        return new ListSchema(found.Id, found.Url, fields.Select(f => ColumnOf(f, names.GetValueOrDefault(f.Id, f.Title))).ToList())
        {
            RequiresApproval = list.EnableModeration,
        };
    }

    /// <summary>
    /// A column as SharePoint returned it. It returns choices only for Choice and MultiChoice columns, and what a lookup points
    /// at only for lookups and columns built on them; PnP.Core throws on reading either of another column (verified on a tenant).
    /// What a column gives it tells only of a Calculated one.
    /// </summary>
    private static ColumnSchema ColumnOf(IField field, string displayName)
    {
        var column = new ColumnSchema(field.InternalName, displayName, field.TypeAsString)
        {
            Hidden = field.Hidden,
            ReadOnly = field.ReadOnlyField,
            FromBaseType = field.FromBaseType,
            Required = field.Required,
            IsDateOnly = field.TypeAsString is "DateTime" && field.DisplayFormat == (int)DateTimeFieldFormatType.DateOnly,
            Choices = field.TypeAsString is "Choice" or "MultiChoice" ? field.Choices ?? [] : [],
            ResultType = field.TypeAsString is "Calculated" ? field.OutputType.ToString() : null,
        };
        return !column.IsLookup ? column : column with
        {
            // In whatever format the column was created with, with or without braces; empty or a name for some system columns.
            LookupList = Guid.TryParse(field.LookupList, out var id) ? id : null,
            IsDependentLookup = field.IsDependentLookup,
        };
    }

    /// <summary>
    /// The language the Site was made in, e.g. <c>da-DK</c>. <c>null</c> if .NET does not know it, as in a container set up without any
    /// languages. It is an application that signs in there, which SharePoint answers in the Site's language anyway.
    /// </summary>
    private static async Task<string?> LanguageAsync(PnPContext context, Uri site)
    {
        try
        {
            await context.Web.LoadAsync(w => w.Language).ConfigureAwait(false);
            return CultureInfo.GetCultureInfo(context.Web.Language).Name;
        }
        catch (CultureNotFoundException)
        {
            return null;
        }
        catch (Exception error) when (IsFailedRequest(error))
        {
            throw NotRead($"Site {site}", error);
        }
    }

    /// <summary>
    /// What the columns are called in this language, by their ids; none if it is <c>null</c>. A column's <c>Title</c> is in the language of
    /// whoever signs in (verified on a tenant). Two developers would get different comments from one List, and different properties for a
    /// column whose internal name says nothing.
    /// </summary>
    private static async Task<Dictionary<Guid, string>> NamesAsync(
        PnPContext context, Uri site, SiteList found, IEnumerable<IField> columns, string? language)
    {
        if (language is null)
        {
            return [];
        }

        var named = Named(found, site);
        var batch = context.NewBatch();
        var asked = new List<(IField Column, Guid Request, IBatchSingleResult<BatchResultValue<string>> Name)>();
        foreach (var column in columns)
        {
            var name = $"_api/web/lists(guid'{found.Id}')/fields(guid'{column.Id}')/TitleResource/GetValueForUICulture('{language}')";
            var request = new ApiRequest(HttpMethod.Get, ApiRequestType.SPORest, name, "", PlainJson);
            var answer = await context.Web.ExecuteRequestBatchAsync(batch, request).ConfigureAwait(false);
            asked.Add((column, batch.Requests.Values[^1].Id, answer));
        }

        Dictionary<Guid, BatchResult> refusals;
        try
        {
            refusals = (await context.ExecuteAsync(batch, throwOnError: false).ConfigureAwait(false)).ToDictionary(r => r.BatchRequestId);
        }
        catch (Exception error) when (IsFailedRequest(error))
        {
            throw NotRead(named, error);
        }

        // Somebody may have deleted a column since the List was read. The List is there all the same.
        var problems = asked
            .Where(a => refusals.ContainsKey(a.Request))
            .Select(a => Refused($"Column '{a.Column.InternalName}' of {named}", (int)refusals[a.Request].StatusCode))
            .ToList();
        return problems.Count == 0 ? asked.ToDictionary(a => a.Column.Id, a => ValueIn(a.Name.Result.Value)) : throw new ScaffoldingException(problems);
    }

    /// <summary>The text SharePoint answered a function with: <c>{"value":"Titel"}</c>.</summary>
    private static string ValueIn(string answer)
    {
        using var json = JsonDocument.Parse(answer);
        return json.RootElement.GetProperty("value").GetString()!;
    }

    private async Task<PnPContext> OpenAsync(Uri site)
    {
        try
        {
            return await contexts.CreateAsync(site).ConfigureAwait(false);
        }
        catch (JsonException error)
        {
            // SharePoint answered with a page: the URL is one on a Site, such as a view's (verified on a tenant).
            throw new ScaffoldingException($"{site} is not the URL of a Site.", error);
        }
        catch (Exception error) when (IsFailedRequest(error))
        {
            throw NotRead($"Site {site}", error);
        }
    }

    private static async Task<IList> LoadAsync(PnPContext context, Uri site, SiteList found)
    {
        var named = Named(found, site);
        IList? list;
        try
        {
            list = await context.Web.Lists.GetByIdAsync(
                found.Id,
                l => l.Id,
                l => l.EnableModeration,
                l => l.Fields.QueryProperties(
                    f => f.Id, f => f.InternalName, f => f.Title,
                    f => f.TypeAsString, f => f.Hidden, f => f.ReadOnlyField, f => f.FromBaseType,
                    f => f.Required, f => f.Choices, f => f.LookupList, f => f.IsDependentLookup, f => f.DisplayFormat, f => f.OutputType))
                .ConfigureAwait(false);
        }
        catch (Exception error) when (IsFailedRequest(error))
        {
            // PnP.Core (1.18 and 1.19) keeps a request that has failed in the context's current batch. It would send it again along with that for the next List,
            // and then find neither.
            context.CurrentBatch.Requests.Clear();
            throw NotRead(named, error);
        }

        // Deleted since the Site's Lists were found.
        return list ?? throw new ScaffoldingException($"{named} was not found.");
    }

    /// <summary>
    /// Whether SharePoint refused a request, could not be reached or did not answer in time. A failed sign-in is none of these. PnP.Core is given no token to cancel with, so
    /// what it cancels has run out of time.
    /// </summary>
    private static bool IsFailedRequest(Exception error) => error is PnPException or HttpRequestException or TaskCanceledException;

    private static string Named(SiteList list, Uri site) => $"List {list.Url} on Site {site}";

    /// <summary>What went wrong reading a Site or List.</summary>
    private static ScaffoldingException NotRead(string named, Exception error) =>
        new(
            error switch
            {
                PnPException { Error: SharePointRestError { HttpResponseCode: var status } } => Refused(named, status),
                TaskCanceledException => $"{named} could not be read: SharePoint did not answer in time. Run the tool again.",
                _ => $"{named} could not be read: {error.Message}",
            },
            error);

    /// <summary>Why SharePoint did not let it be read, by the status that it answered with: its texts are in the Site's language.</summary>
    private static string Refused(string named, int status) => status switch
    {
        404 => $"{named} was not found.",
        401 or 403 => $"{named} is not accessible: SharePoint answered {status}. The app registration needs permission to read it, and so does the user who signed in, if any.",
        _ => $"{named} could not be read: SharePoint answered {status}.",
    };
}
