using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists;

/// <summary>
/// The Site bindings and services of one <see cref="ListContext"/>: every Site Role it queries is bound to exactly one Site. Another Site takes another List Context.
/// </summary>
public sealed class ListContextOptions
{
    /// <summary>How long a List's schema is kept unless <see cref="KeepListSchemasFor"/> says otherwise.</summary>
    internal static readonly TimeSpan DefaultSchemaLifetime = TimeSpan.FromMinutes(10);

    /// <summary>How many requests a query may take without a warning unless <see cref="WarnOfMoreRequestsThan"/> says otherwise.</summary>
    private const int DefaultMostRequests = 20;

    private readonly Dictionary<string, Uri> _siteBindings = new(StringComparer.Ordinal);

    private TimeSpan? _schemaLifetime;
    private bool? _allowIncrementalResults;
    private int? _mostRequests;

    internal IReadOnlyDictionary<string, Uri> SiteBindings => _siteBindings;

    /// <summary>Creates the SharePoint gateway of one List Context; called once per List Context.</summary>
    internal Func<ISharePointGateway>? CreateGateway { get; private set; }

    internal ILoggerFactory? LoggerFactory { get; private set; }

    /// <summary>Whether queries allow incremental results unless they say otherwise.</summary>
    internal bool AllowIncrementalResults => _allowIncrementalResults ?? true;

    /// <summary>
    /// Sets whether SharePoint may answer the queries of the List Context in parts
    /// (<see cref="ListQueryableExtensions.AllowIncrementalResults{TEntity}"/>), which it may unless this says no. Without it, a query that has
    /// SharePoint look through more than 5,000 items is refused, rather than answered in a request for every 5,000. A query says otherwise for
    /// itself with <see cref="ListQueryableExtensions.AllowIncrementalResults{TEntity}"/> or
    /// <see cref="ListQueryableExtensions.WithoutIncrementalResults{TEntity}"/>.
    /// </summary>
    /// <param name="allow">Whether it may.</param>
    public ListContextOptions AllowIncrementalResultsByDefault(bool allow = true)
    {
        _allowIncrementalResults = allow;
        return this;
    }

    /// <summary>The most requests that a query may take before the log warns of it.</summary>
    internal int MostRequests => _mostRequests ?? DefaultMostRequests;

    /// <summary>
    /// Sets how many requests a query may take before its line in the log, in the category <c>SharePoint.Lists.Query</c>, is a warning: 20 unless set. For so many,
    /// SharePoint looks through 100,000 items. A query that takes more may need an index.
    /// </summary>
    /// <remarks>
    /// Set it higher if the application reads that much on purpose, as an export does. <see cref="int.MaxValue"/> warns of no query. To have SharePoint refuse a query that no
    /// index helps, rather than be warned of it, see <see cref="AllowIncrementalResultsByDefault"/>.
    /// </remarks>
    /// <param name="requests">The most that give no warning; 0 or more.</param>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="requests"/> is below 0.</exception>
    public ListContextOptions WarnOfMoreRequestsThan(int requests)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(requests);
        _mostRequests = requests;
        return this;
    }

    /// <summary>How long a List's schema, kept for the process, serves this List Context before it is read again.</summary>
    internal TimeSpan SchemaLifetime => _schemaLifetime ?? DefaultSchemaLifetime;

    /// <summary>Tells how old a List's schema is.</summary>
    internal TimeProvider Clock { get; private set; } = TimeProvider.System;

    /// <summary>
    /// Sets how long the List Context uses a List's schema (its columns, their types, choices and required flags) before
    /// reading it from SharePoint again: 10 minutes unless set. Each Site has the schemas of its own Lists. They are kept for the
    /// process and shared by the List Contexts on the Site, so reading them again costs one request per List and Site each time. A
    /// change made to a List in SharePoint is seen after at most this long; a save about to refuse a value because of the schema,
    /// and a query or save about to refuse a column that is missing from it, read it again first, whatever its age. A schema that
    /// is too old is dropped when another is read, so those of Sites that are no longer used do not stay in memory.
    /// <see cref="TimeSpan.MaxValue"/> keeps them all for the life of the process.
    /// <para>
    /// The id by which SharePoint knows the List is kept as long, and looked up again with those of the other Lists of its Site Role, which costs a Site one request more each time. A List that is
    /// deleted and made again has another id. The next query finds that out by itself. But when a List is renamed and another gets its title, one that is mapped with
    /// <see cref="EntityTypeBuilder{TEntity}.ToListWithTitle"/> stays the old one until its id is too old.
    /// </para>
    /// </summary>
    /// <param name="lifetime">How long; more than zero.</param>
    public ListContextOptions KeepListSchemasFor(TimeSpan lifetime)
    {
        ArgumentOutOfRangeException.ThrowIfLessThanOrEqual(lifetime, TimeSpan.Zero);
        _schemaLifetime = lifetime;
        return this;
    }

    /// <summary>Binds a Site Role to the Site that fills it for this List Context.</summary>
    /// <param name="siteRole">The Site Role, as named in the model, e.g. <c>CustomerSite</c>.</param>
    /// <param name="siteUrl">
    /// The absolute URL of the Site, with https only, since every request to it carries the access token. The library does not know which hosts are
    /// your tenant's: compare the <see cref="Uri.Host"/> yourself before you bind a URL from a user, or from a List that others may edit.
    /// </param>
    /// <exception cref="ArgumentException"><paramref name="siteUrl"/> is not an absolute https URL.</exception>
    public ListContextOptions BindSiteRole(string siteRole, Uri siteUrl)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(siteRole);
        ArgumentNullException.ThrowIfNull(siteUrl);
        if (!IsHttps(siteUrl))
        {
            throw new ArgumentException(NotHttps($"Site Role '{siteRole}'", $"{siteUrl}"), nameof(siteUrl));
        }

        _siteBindings[siteRole] = siteUrl;
        return this;
    }

    /// <summary>
    /// Binds every Site Role listed under <c>SiteRoles</c> in a configuration section, e.g.
    /// <c>{ "SiteRoles": { "Hub": "https://contoso.sharepoint.com/sites/hub" } }</c>.
    /// </summary>
    internal ListContextOptions BindSiteRoles(IConfiguration configuration)
    {
        foreach (var setting in configuration.GetSection("SiteRoles").GetChildren())
        {
            if (!Uri.TryCreate(setting.Value, UriKind.Absolute, out var siteUrl) || !IsHttps(siteUrl))
            {
                throw new InvalidOperationException(NotHttps($"Site Role '{setting.Key}' in configuration ('{setting.Path}')", setting.Value));
            }

            BindSiteRole(setting.Key, siteUrl);
        }

        return this;
    }

    /// <summary>Whether a Site Role can be bound to a URL: every request carries the access token, which only https encrypts.</summary>
    private static bool IsHttps(Uri url) => url.IsAbsoluteUri && url.Scheme == Uri.UriSchemeHttps;

    private static string NotHttps(string boundTo, string? url) =>
        $"The Site URL bound to {boundTo} must be an absolute https URL, so that the access token goes out encrypted, but was '{url}'.";

    /// <summary>
    /// Takes over what a List Context sets itself in <see cref="ListContext.OnConfiguring"/>, except where these options set it already:
    /// the application has the last word on which Site is read and written.
    /// </summary>
    internal void FillInFrom(ListContextOptions own)
    {
        foreach (var (siteRole, siteUrl) in own._siteBindings)
        {
            _siteBindings.TryAdd(siteRole, siteUrl);
        }

        _allowIncrementalResults ??= own._allowIncrementalResults;
        _schemaLifetime ??= own._schemaLifetime;
        _mostRequests ??= own._mostRequests;
    }

    /// <summary>Uses one gateway instance for every List Context created with these options.</summary>
    internal ListContextOptions UseGateway(ISharePointGateway gateway)
    {
        ArgumentNullException.ThrowIfNull(gateway);
        return UseGateway(() => gateway);
    }

    internal ListContextOptions UseGateway(Func<ISharePointGateway> createGateway)
    {
        CreateGateway = createGateway;
        return this;
    }

    internal ListContextOptions UseLoggerFactory(ILoggerFactory loggerFactory)
    {
        LoggerFactory = loggerFactory;
        return this;
    }

    internal ListContextOptions UseClock(TimeProvider clock)
    {
        Clock = clock;
        return this;
    }
}
