using System.Buffers;
using System.Text.RegularExpressions;
using SharePoint.Lists.Scaffolding;

namespace SharePoint.Lists.Tool;

/// <summary>The arguments of <c>dotnet listcontext scaffold</c>, checked. None of them is a secret.</summary>
internal sealed partial record ScaffoldArguments(
    IReadOnlyList<RequestedSite> Sites,
    ScaffoldOptions Options,
    string Output,
    bool Force,
    SignIn SignIn)
{
    /// <summary>
    /// The files whose names the command tells, each once: those of the classes that it names, and the List Context's. What else is written depends on the Lists.
    /// </summary>
    public IEnumerable<string> KnownFiles =>
        Sites.SelectMany(s => s.Lists)
            .Select(l => l.EntityName)
            .OfType<string>()
            .Append(Options.ContextName)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .Select(ScaffoldedFile.NameOf);

    /// <summary>Whether the command names the List Context.</summary>
    public bool NamesListContext { get; init; }

    /// <summary>The same for a folder with these files: a List Context that the command does not name keeps the name that it has there.</summary>
    /// <exception cref="ScaffoldingException">The files do not tell which one is replaced, or the command gives its name to a class.</exception>
    public ScaffoldArguments InPlaceOf(IReadOnlyList<ScaffoldedFile> files)
    {
        if (NamesListContext)
        {
            return this;
        }

        var options = Options with { ContextName = Names.KeptListContext(files, Sites, Options.ContextName) };
        CheckNames(options, Sites);
        return this with { Options = options };
    }

    public static readonly string Usage =
        $"""
        Scaffolds the Entities and the List Context of SharePoint.ListContext from existing SharePoint Lists.

        Usage: dotnet listcontext scaffold [options]

          --site <Role=url>                  A Site to read, and the Site Role it fills in the model. Once per Site.
          --list <[Role:]url[=Name]>         A List, by its URL on the Site, and optionally its Entity's name,
                                             e.g. CustomerSite:Lists/Orders=Order. Once per List. A Site given no
                                             --list has every visible List scaffolded that is not a document library.
          --list "<[Role:]*>"                All of those, together with the Lists named by other --list options: hidden
                                             ones, or ones whose Entity gets a name.
          --context <name>                   The List Context's class name. If left out, it is called after the Site Role, e.g.
                                             CustomerSiteContext, or ModelContext where there are several. With --force, it
                                             keeps the name that it has in the folder.
          --namespace <name>                 The namespace of the generated classes.
          --output <folder>                  Where to write the files; the current folder if left out.
          --system-columns                   Also scaffolds the columns Created, Modified, Author and Editor.
          --no-onconfiguring                 Leaves the Sites out of the List Context, whose OnConfiguring otherwise binds the
                                             ones it was scaffolded from. Your application then has to bind them all.
          --force                            Replaces files this tool generated before, and keeps the names in them. Any other
                                             file is never replaced.
          --tenant-id <id>                   The tenant's id or domain. Not needed when you sign in in the browser and the Sites'
                                             addresses tell it, as contoso.sharepoint.com does.
          --client-id <id>                   Your own app registration's client id. Not needed when you sign in in the browser and
                                             the environment variable {string.Join(" or ", BrowserSignIn.ClientIdVariables)} holds it,
                                             as for PnP PowerShell.
          --certificate-thumbprint <value>   Signs in as the app registration itself, with its certificate in your
                                             certificate store or the machine's. If left out, you sign in in the browser.
          --help                             Shows this text.
          --version                          Shows which version of the tool this is.

        It only signs in to Microsoft's worldwide cloud, not to those of the US government (GCC High and DoD) and of China.
        It only reads from SharePoint, and never takes a password or client secret. It keeps no token when it ends.

        For signing in in the browser, the app registration needs:
          - {BrowserSignIn.RedirectUriNeeded} (a public client)
          - {BrowserSignIn.PermissionNeeded}
        PnP PowerShell makes one that has both, and prints its client id:
          {BrowserSignIn.RegisterAppCommand("contoso.onmicrosoft.com")}
        {BrowserSignIn.NeededToSave}
        You also need access to the Site yourself: the permission only lets the tool read what you can read.
        """;

    /// <summary>The URL in a <c>--list</c> that asks for every visible List.</summary>
    private const string EveryVisibleList = "*";

    /// <summary>What the Sites' hosts end with in the clouds that are known besides the worldwide one.</summary>
    private static readonly string[] OtherClouds = [".sharepoint.us", ".sharepoint-mil.us", ".sharepoint.cn"];

    /// <summary>What a shell reads as its own between double quotes too: bash, PowerShell, which takes typographic quotes for plain ones, or both.</summary>
    private static readonly SearchValues<char> ReadBetweenQuotes = SearchValues.Create("$`!\"“”„");

    private const string SigningInToAnotherCloud = "https://github.com/jeppesc11/entity-framework-sharepoint/blob/main/docs/sign-in.md#in-another-cloud";

    /// <summary>The options that take a value.</summary>
    private static readonly string[] OptionsWithValue =
        ["--site", "--list", "--context", "--namespace", "--output", "--tenant-id", "--client-id", "--certificate-thumbprint"];

    /// <summary>The options that take no value.</summary>
    private static readonly string[] Switches = ["--force", "--no-onconfiguring", "--system-columns"];

    /// <summary>Reads the arguments that follow <c>scaffold</c>.</summary>
    /// <param name="arguments">The arguments.</param>
    /// <param name="environment">Reads an environment variable: <c>null</c> for one that is not set.</param>
    /// <exception cref="ScaffoldingException">
    /// One is missing, unknown or cannot be used. The message never repeats an unknown argument's value: it may be a secret.
    /// </exception>
    public static ScaffoldArguments Parse(IReadOnlyList<string> arguments, Func<string, string?> environment)
    {
        var sites = new List<string>();
        var lists = new List<string>();
        var values = ValuesOf(arguments, new() { ["--site"] = sites, ["--list"] = lists });
        var requested = SitesOf(sites, lists);
        var options = new ScaffoldOptions(values.GetValueOrDefault("--context") ?? Names.ListContext(requested.Select(s => s.SiteRole)), Required(values, "--namespace"))
        {
            SystemColumns = values.ContainsKey("--system-columns"),
            SuppressOnConfiguring = values.ContainsKey("--no-onconfiguring"),
        };
        CheckNames(options, requested);
        return new ScaffoldArguments(
            requested,
            options,
            values.GetValueOrDefault("--output", "."),
            values.ContainsKey("--force"),
            SignInOf(values, requested, environment))
        {
            NamesListContext = values.ContainsKey("--context"),
        };
    }

    private static void CheckNames(ScaffoldOptions options, IReadOnlyList<RequestedSite> sites) => Names.Check(options, [.. sites.SelectMany(NamesAskedIn)]);

    /// <summary>Every option's value, given as <c>--name value</c> or <c>--name=value</c>; empty for a switch.</summary>
    /// <param name="arguments">The arguments.</param>
    /// <param name="repeatable">The options that can be given more than once, whose values are added here instead.</param>
    private static Dictionary<string, string> ValuesOf(IReadOnlyList<string> arguments, Dictionary<string, List<string>> repeatable)
    {
        var values = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (name, value) in OptionsIn(arguments))
        {
            if (repeatable.TryGetValue(name, out var several))
            {
                several.Add(value);
            }
            else if (!values.TryAdd(name, value))
            {
                throw new ScaffoldingException($"Option {name} can be given only once.");
            }
        }

        return values;
    }

    /// <summary>The options in the order given, each with its value.</summary>
    private static IEnumerable<(string Name, string Value)> OptionsIn(IReadOnlyList<string> arguments)
    {
        for (var i = 0; i < arguments.Count; i++)
        {
            var (name, given) = OptionAt(i, arguments);
            if (Switches.Contains(name))
            {
                yield return given is null ? (name, "") : throw new ScaffoldingException($"Option {name} takes no value.");
                continue;
            }

            // Not given after a '=', the value is the argument that follows.
            var value = given ?? arguments.ElementAtOrDefault(++i);
            if (string.IsNullOrWhiteSpace(value) || value.StartsWith("--", StringComparison.Ordinal))
            {
                throw new ScaffoldingException($"Option {name} has no value.");
            }

            yield return (name, value);
        }
    }

    /// <summary>The option an argument names, and the value given with it after a <c>=</c>; <c>null</c> for none.</summary>
    private static (string Name, string? Given) OptionAt(int index, IReadOnlyList<string> arguments)
    {
        if (!arguments[index].StartsWith("--", StringComparison.Ordinal))
        {
            throw new ScaffoldingException($"Argument {index + 1} after 'scaffold' is not an option: every value follows its option's name.");
        }

        var parts = arguments[index].Split('=', 2);
        var name = parts[0];
        if (Switches.Contains(name) || OptionsWithValue.Contains(name))
        {
            return (name, parts.ElementAtOrDefault(1));
        }

        // What follows may be a secret, given in a way this tool does not take, e.g. after a colon.
        var option = LeadingLetters().Match(name).Value;
        throw new ScaffoldingException(option == name
            ? $"There is no option '{name}'."
            : $"There is no option that starts with '{option}' and goes on as given. A value follows its option's name after a space or '='.");
    }

    [GeneratedRegex("^--[A-Za-z-]*")]
    private static partial Regex LeadingLetters();

    private static string Required(Dictionary<string, string> values, string name) =>
        values.GetValueOrDefault(name) ?? throw new ScaffoldingException($"Option {name} is missing.");

    /// <summary>
    /// With the certificate if one is given, otherwise in the browser. Only the browser has defaults: a certificate belongs to one app
    /// registration, which PnP PowerShell's need not be.
    /// </summary>
    private static SignIn SignInOf(Dictionary<string, string> values, IEnumerable<RequestedSite> sites, Func<string, string?> environment)
    {
        if (values.TryGetValue("--certificate-thumbprint", out var thumbprint))
        {
            return new CertificateSignIn(Required(values, "--tenant-id"), Required(values, "--client-id"), thumbprint);
        }

        var tenantId = values.GetValueOrDefault("--tenant-id")
            ?? BrowserSignIn.DefaultTenant(sites.Select(s => s.Url))
            ?? throw new ScaffoldingException(
                "Option --tenant-id is missing, and the Sites' addresses do not tell it: they do when all are on one tenant's sharepoint.com.");
        var clientId = values.GetValueOrDefault("--client-id")
            ?? BrowserSignIn.DefaultClientId(environment)
            ?? throw new ScaffoldingException(
                $"Option --client-id is missing, and the environment variable {string.Join(" or ", BrowserSignIn.ClientIdVariables)} is not set either. " +
                "Give the client id of an app registration of your own. If you have none, PnP PowerShell makes one that is enough for this tool, and prints its client id. " +
                $"{BrowserSignIn.NeededToSave} The command: {BrowserSignIn.RegisterAppCommand(tenantId)}");
        return new BrowserSignIn(tenantId, clientId);
    }

    /// <summary>Every <c>--site</c>, each with the <c>--list</c>s of its Site Role.</summary>
    private static List<RequestedSite> SitesOf(List<string> siteValues, List<string> listValues)
    {
        var sites = siteValues.Select(SiteOf).ToList();
        if (sites.Count == 0)
        {
            throw new ScaffoldingException("Option --site is missing.");
        }

        // Before anything else that may be wrong: no other option helps here.
        var elsewhere = sites.Where(s => IsInAnotherCloud(s.Url)).Select(s => InAnotherCloud(s.Url)).ToList();
        if (elsewhere.Count > 0)
        {
            throw new ScaffoldingException(elsewhere);
        }

        // Configuration, where the Site Roles are bound to their Sites, does not tell casings apart.
        if (sites.GroupBy(s => s.SiteRole, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1) is { } twice)
        {
            throw new ScaffoldingException($"--site gives Site Role {twice.Last().SiteRole} more than once: each Site needs a Site Role of its own.");
        }

        var addresses = listValues.Select(value => ListAddress.ProblemIn(value, sites)).OfType<string>().ToList();
        if (addresses.Count > 0)
        {
            throw new ScaffoldingException(addresses);
        }

        var asked = listValues.Select(value => (Value: value, Asked: ListOf(value, sites))).DistinctBy(l => l.Asked).ToList();
        RefuseTheSameListTwice(asked);
        var lists = asked.ToLookup(l => l.Asked.Role, l => l.Asked.List);
        return sites
            .Select(site =>
            {
                var named = lists[site.SiteRole].Where(l => l.Url != EveryVisibleList).ToList();
                return site with { Lists = named, EveryVisibleList = named.Count < lists[site.SiteRole].Count() };
            })
            .ToList();
    }

    /// <summary>
    /// Refuses two options that name one List, in another casing or percent-encoded, or with another name for the Entity. The same option twice asks for nothing else, and two warnings
    /// can give the same advice, so that is none.
    /// </summary>
    /// <param name="asked">Every <c>--list</c> that asks for something else than the others.</param>
    private static void RefuseTheSameListTwice(IEnumerable<(string Value, (string Role, RequestedList List) Asked)> asked)
    {
        var twice = asked.GroupBy(l => $"{l.Asked.Role}:{Uri.UnescapeDataString(l.Asked.List.Url)}", StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1);
        if (twice is not null)
        {
            throw new ScaffoldingException($"{string.Join(" and ", twice.Select(l => $"--list {l.Value}"))} name the same List. Give one of them.");
        }
    }

    /// <summary>
    /// Whether a Site is on an address of Microsoft 365 for the US government (GCC High, and DoD) or in China. Those sign in elsewhere than at login.microsoftonline.com, where this
    /// tool does.
    /// </summary>
    private static bool IsInAnotherCloud(Uri site) => OtherClouds.Any(cloud => site.Host.EndsWith(cloud, StringComparison.OrdinalIgnoreCase));

    private static string InAnotherCloud(Uri site) =>
        $"Site {site} is in another cloud of Microsoft's, and this tool only signs in to the worldwide one. Write the classes by hand, or call Scaffolder, from the package " +
        $"SharePoint.ListContext.Scaffolding, in a program that signs in itself. How: {SigningInToAnotherCloud}";

    /// <summary>The names asked for a Site's Entities.</summary>
    private static IEnumerable<AskedName> NamesAskedIn(RequestedSite site) =>
        site.Lists
            .Where(l => l.EntityName is not null)
            .Select(l => new AskedName(l.EntityName!, site.SiteRole, l.Url));

    /// <summary>
    /// A <c>--site</c>: <c>Role=url</c>. A colon would end the Site Role, both in a <c>--list</c> and in configuration.
    /// </summary>
    private static RequestedSite SiteOf(string value)
    {
        var parts = value.Split('=', 2);
        if (parts.Length < 2 || string.IsNullOrWhiteSpace(parts[0]) || parts[0].Contains(':') ||
            !Uri.TryCreate(parts[1], UriKind.Absolute, out var url) || !Scaffolder.IsHttps(url))
        {
            throw new ScaffoldingException($"--site {value} is not a Site Role and a Site's https URL, e.g. CustomerSite=https://contoso.sharepoint.com/sites/customer-1.");
        }

        if (parts[0].AsSpan().ContainsAny(ReadBetweenQuotes))
        {
            throw new ScaffoldingException(
                $"--site {value} has a Site Role that cannot be written in a --list, since a shell reads $, `, ! and double quotes as its own. Call the Site something else.");
        }

        return url.Query.Length == 0 && url.Fragment.Length == 0 && !url.AbsolutePath.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase)
            ? new RequestedSite(parts[0], url, [])
            : throw new ScaffoldingException(
                $"--site {value} is the address of a page. Give that of its Site, up to its name, e.g. {parts[0]}=https://contoso.sharepoint.com/sites/customer-1.");
    }

    /// <summary>A <c>--list</c>: <c>[Role:]url[=Name]</c>, or <c>[Role:]*</c>.</summary>
    private static (string Role, RequestedList List) ListOf(string value, List<RequestedSite> sites)
    {
        var nameAt = value.LastIndexOf('=');
        var entityName = nameAt < 0 ? null : value[(nameAt + 1)..];
        var list = nameAt < 0 ? value : value[..nameAt];
        var roleAt = list.IndexOf(':', StringComparison.Ordinal);
        var onlyRole = sites is [var only] ? only.SiteRole : null;
        var role = roleAt < 0 ? onlyRole : list[..roleAt];
        var url = list[(roleAt + 1)..].Trim('/');
        if (url.Length == 0 || entityName is "")
        {
            throw new ScaffoldingException($"--list {value} is not a List's URL on its Site, e.g. CustomerSite:Lists/Orders or CustomerSite:Lists/Orders=Order.");
        }

        if (url == EveryVisibleList && entityName is not null)
        {
            throw new ScaffoldingException($"--list {value} gives one name to every List: name an Entity with its List's URL, e.g. Lists/Orders=Order.");
        }

        if (role is null)
        {
            throw new ScaffoldingException($"--list {value} does not say which Site it is on: with several Sites, start it with the Site Role, e.g. {sites[0].SiteRole}:{value}.");
        }

        return sites.Exists(site => site.SiteRole == role)
            ? (role, new RequestedList(url, entityName))
            : throw new ScaffoldingException($"--list {value} is in Site Role {role}, but --site gives {string.Join(", ", sites.Select(s => s.SiteRole))}.");
    }
}
