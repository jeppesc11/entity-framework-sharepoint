using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace SharePoint.Lists.Scaffolding;

/// <summary>What the classes and properties generated for SharePoint's Lists and columns are called.</summary>
internal static partial class Names
{
    /// <summary>
    /// The property every Entity has for its item's id. No class can have a property called like itself, so no Entity can be
    /// called this; one called <c>ID</c> can.
    /// </summary>
    private const string Key = "Id";

    /// <summary>What every class has already, so no property can be called.</summary>
    private static readonly string[] ObjectMembers =
        ["Equals", "Finalize", "GetHashCode", "GetType", "MemberwiseClone", "ReferenceEquals", "ToString"];

    /// <summary>What the generated List Context has already, besides <see cref="ObjectMembers"/>.</summary>
    private static readonly string[] ListContextMembers =
    [
        "DiscardPendingChange", "Dispose", "DisposeAsync", "EnsureUsersAsync", "GetModelDeviationsAsync", "OnConfiguring", "OnModelCreating",
        "OnModelCreatingPartial", "SaveChangesAsync", "Set", "ValidateModelAsync",
    ];

    /// <summary>The types the generated code names without their namespace: one of its own called the same would hide them.</summary>
    private static readonly string[] TypesInUse =
    [
        "DateOnly", "DateTime", "HyperlinkValue", "IReadOnlyList", "ListContext", "ListContextOptions", "ListModelBuilder", "ListSet", "LookupItemValue",
        "TermValue", "Uri",
    ];

    /// <summary>What no file can be called on Windows, whatever its extension.</summary>
    private static readonly string[] DeviceNames =
    [
        "AUX", "CON", "NUL", "PRN",
        .. Enumerable.Range(0, 10).SelectMany(i => new[] { $"COM{i}", $"LPT{i}" }),
    ];

    /// <summary>
    /// The class name of every List's Entity, in the order of the Lists: the one asked for, the one it has already, or the last part of the List's
    /// URL in PascalCase, with a number if that is taken. Lists of several Site Roles may have the same URL.
    /// </summary>
    /// <param name="lists">The Lists.</param>
    /// <param name="options">What else the generated code is called.</param>
    /// <param name="earlier">What the names stand for in the files that were generated earlier.</param>
    /// <param name="warnings">Where a warning is added about every name that got a number, or stood for something else.</param>
    public static IReadOnlyList<string> Entities(IReadOnlyList<SelectedList> lists, ScaffoldOptions options, EarlierNames earlier, List<string> warnings)
    {
        var wanted = lists.Select(WantedBy).ToList();
        var developers = earlier.DevelopersTypes[options.Namespace].ToList();
        var reserved = earlier.Elsewhere.Select(e => new TakenName(e.Name, $"the Entity of {Of(e)} in {e.ContextName}")).Concat(developers).ToList();
        if (wanted.Exists(n => n.Wanted == Key))
        {
            reserved.Add(new TakenName(Key, "a property every Entity has"));
        }

        // A class that is called like a type of the developer's already was there before that, and keeps its name. Any other cannot be, not even if the command asks for it.
        var taken = developers.Where(type => !earlier.Entities.Any(e => e.Name.Equals(type.Name, StringComparison.OrdinalIgnoreCase)));
        var given = UniqueNames.Of(wanted, [.. TakenFromEntities(options), .. taken], reserved, earlier.Entities.Select(e => new TakenName(e.Name, Of(e))));
        warnings.AddRange(WarningsOf(wanted, given, ""));
        return given.Select(n => n.Name).ToList();

        WantedName WantedBy(SelectedList list) =>
            new(
                list.EntityName ?? FirstName(LastPartOfUrl(list), "UnnamedList"),
                $"{list.SiteRole}/{list.Schema.Url}",
                $"the Entity of {Of(list)}",
                earlier.Entities.Where(e => e.IsOf(list)).Select(e => e.Name).ToList())
            {
                IsAsked = list.EntityName is not null,
            };
    }

    /// <summary>
    /// The name of every List's <c>ListSet</c> on the List Context, in the order of the Lists: the one it has already, or the last part of the List's
    /// URL in PascalCase, so <c>context.Orders</c> holds each <c>Order</c>. Of new ones, an Entity called that has the first right to it.
    /// </summary>
    /// <param name="lists">The Lists.</param>
    /// <param name="entityNames">The name of each List's Entity.</param>
    /// <param name="options">What else the generated code is called.</param>
    /// <param name="earlier">What the names stand for in the files that were generated earlier.</param>
    /// <param name="warnings">Where a warning is added about every name that got a number, or stood for something else.</param>
    public static IReadOnlyList<string> Sets(
        IReadOnlyList<SelectedList> lists, IReadOnlyList<string> entityNames, ScaffoldOptions options, EarlierNames earlier, List<string> warnings)
    {
        var wanted = lists.Zip(entityNames, WantedBy).ToList();
        var given = UniqueNames.Of(
            wanted,
            [TakenBy(options), .. InEveryClass, .. ListContextMembers.Select(n => new TakenName(n, "a member every List Context has"))],
            reserved: earlier.Developers[options.ContextName],
            earlier.ListSets.Select(e => new TakenName(e.SetName, Of(e))));
        warnings.AddRange(WarningsOf(wanted, given, $"{options.ContextName}."));
        return given.Select(n => n.Name).ToList();

        WantedName WantedBy(SelectedList list, string entityName) =>
            new(
                FirstName(LastPartOfUrl(list), entityName),
                entityName,
                $"the ListSet of {Of(list)}",
                earlier.ListSets.Where(e => e.IsOf(list)).Select(e => e.SetName).ToList());
    }

    /// <summary>
    /// The names of an Entity's properties, in the order of <paramref name="wanted"/>, none of them its key's, the class's own,
    /// or one it inherits.
    /// </summary>
    /// <param name="list">The Entity's List.</param>
    /// <param name="entityName">The Entity's name.</param>
    /// <param name="wanted">What each property should be called.</param>
    /// <param name="earlier">What its properties stand for in the files that were generated earlier.</param>
    /// <param name="developers">The members that the developer's own part of the class has.</param>
    /// <param name="warnings">Where a warning is added about every name that got a number, or stood for something else.</param>
    public static IReadOnlyList<string> Properties(
        SelectedList list, string entityName, IReadOnlyList<WantedName> wanted, IReadOnlyList<EarlierProperty> earlier, IEnumerable<TakenName> developers, List<string> warnings)
    {
        var given = UniqueNames.Of(
            wanted,
            [.. InEveryClass, new TakenName(Key, "the item's id"), new TakenName(entityName, "the Entity itself")],
            developers,
            earlier.Select(p => new TakenName(p.Name, $"column '{p.Column}'")));
        warnings.AddRange(WarningsOf(wanted, given, $"{entityName}.", $" of {Of(list)}"));
        return given.Select(n => n.Name).ToList();
    }

    /// <summary>A warning for every name of which there is something to say: what it is the name of, and that.</summary>
    private static IEnumerable<string> WarningsOf(IReadOnlyList<WantedName> wanted, IReadOnlyList<GivenName> given, string scope, string of = "") =>
        wanted.Zip(given).Where(n => n.Second.Remarks.Count > 0).Select(n => $"{scope}{n.Second.Name} is {n.First.What}{of}. {string.Join(' ', n.Second.Remarks)}");

    private static IEnumerable<TakenName> InEveryClass => ObjectMembers.Select(n => new TakenName(n, "a member every class has"));

    /// <summary>What no Entity can be called, whichever its List is.</summary>
    private static IReadOnlyList<TakenName> TakenFromEntities(ScaffoldOptions options) =>
    [
        TakenBy(options), .. TypesInUse.Select(n => new TakenName(n, "a type the generated code uses")),
        .. DeviceNames.Select(n => new TakenName(n, "a name no file can have on Windows")),
    ];

    private static TakenName TakenBy(ScaffoldOptions options) => new(options.ContextName, "the List Context");

    private static string Of(SelectedList list) => $"List {list.Schema.Url} in Site Role {list.SiteRole}";

    private static string Of(EarlierEntity entity) => $"List {entity.ListUrl} in Site Role {entity.SiteRole}";

    /// <summary>
    /// What a column's property should be called, not yet unique: its internal name, decoded, in PascalCase. An internal name
    /// that says nothing, such as the <c>field_7</c> an Excel import gives, leaves it to the display name.
    /// </summary>
    public static string Property(ColumnSchema column)
    {
        var internalName = PascalCase(XmlConvert.DecodeName(WithoutHalfAnEscape(column.InternalName)));
        var displayName = PascalCase(column.DisplayName);
        return GenericInternalName().IsMatch(column.InternalName)
            ? FirstName(displayName, internalName)
            : FirstName(internalName, displayName, "UnnamedColumn");
    }

    /// <summary>
    /// What a List Context is called that the developer gives no name: after its Site Role, as Entity Framework calls a scaffolded
    /// <c>DbContext</c> after its database. Not after the Site, since the model works for every Site that fills the Site Role. With
    /// several Site Roles, or one that makes no name, it is <c>ModelContext</c>, which is what Entity Framework falls back on.
    /// </summary>
    public static string ListContext(IEnumerable<string> siteRoles)
    {
        var names = siteRoles.Select(PascalCase).ToList();
        return names is [{ Length: > 0 } only] && IsListContextName($"{only}Context") ? $"{only}Context" : "ModelContext";
    }

    /// <summary>
    /// The name of the List Context that a command replaces which names none: the one that is in the folder, since the application uses that name, and the command may be another than
    /// the one it got it by, such as with one more Site.
    /// </summary>
    /// <param name="files">The C# files in the folder.</param>
    /// <param name="sites">The Sites of the command.</param>
    /// <param name="name">What it is called in an empty folder.</param>
    /// <exception cref="ScaffoldingException">The files do not tell which one it is.</exception>
    public static string KeptListContext(IEnumerable<ScaffoldedFile> files, IReadOnlyList<RequestedSite> sites, string name)
    {
        var contexts = files.Where(f => f.WasGenerated).SelectMany(f => ListContextFile.Read(f.Content)).ToLookup(e => e.ContextName);
        var names = contexts.Select(c => c.Key).Order(StringComparer.Ordinal).ToList();
        if (names.Count == 0)
        {
            return name;
        }

        if (names.Find(n => n.Equals(name, StringComparison.OrdinalIgnoreCase)) is { } same)
        {
            return same;
        }

        if (names is not [var only])
        {
            throw new ScaffoldingException(
                $"The command does not say which List Context it is for, and the folder has several: {string.Join(", ", names)}. To replace one of them, pass its name, " +
                $"e.g. --context {names[0]}. For a new one beside them, pass another name, e.g. --context {name}.");
        }

        return contexts[only].Any(e => sites.Any(s => e.IsOn(s.Url) || e.SiteRole.Equals(s.SiteRole, StringComparison.OrdinalIgnoreCase)))
            ? only
            : throw new ScaffoldingException(
                $"The command does not say which List Context it is for, and has no Site of the one in the folder, {only}. To replace that one, pass --context {only}. " +
                $"For a new one beside it, pass another name, e.g. --context {name}.");
    }

    /// <summary>Whether a class of this name hides a type that the generated code uses.</summary>
    public static bool IsTypeInUse(string name) => TypesInUse.Contains(name);

    private static bool IsListContextName(string name) =>
        IsClassName(name) && !TypesInUse.Concat(DeviceNames).Contains(name, StringComparer.OrdinalIgnoreCase);

    /// <summary>Checks the names the developer chose. What SharePoint has makes no difference to them, so this can be done before it is asked.</summary>
    /// <param name="options">What the generated code is called.</param>
    /// <param name="asked">The names asked for Entities, one for each List that has one.</param>
    /// <exception cref="ScaffoldingException">One is not a C# name, hides what the generated code uses, or is asked for twice.</exception>
    public static void Check(ScaffoldOptions options, IReadOnlyList<AskedName> asked)
    {
        if (!IsListContextName(options.ContextName))
        {
            throw new ScaffoldingException(
                $"'{options.ContextName}' cannot name the List Context: it is not a C# class name with a capital letter, or is taken.");
        }

        var parts = options.Namespace.Split('.');
        if (!parts.All(CSharpText.IsIdentifier))
        {
            throw new ScaffoldingException($"'{options.Namespace}' is not a C# namespace.");
        }

        if (parts.FirstOrDefault(TypesInUse.Contains) is { } type)
        {
            throw new ScaffoldingException($"'{options.Namespace}' cannot be the namespace: its '{type}' hides the type {type}, which the generated code uses.");
        }

        if (asked.GroupBy(a => a.Name, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1) is { } twice)
        {
            throw new ScaffoldingException(
                $"'{twice.Key}' is asked for as the Entity of {twice.Count()} Lists: {string.Join(", ", twice.Select(a => $"{a.SiteRole}:{a.ListUrl}"))}. Give each its own name.");
        }

        var taken = TakenFromEntities(options).Select(t => t.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
        if (asked.FirstOrDefault(a => !IsClassName(a.Name) || a.Name == Key || taken.Contains(a.Name)) is { } unusable)
        {
            throw new ScaffoldingException(
                $"'{unusable.Name}' cannot name the Entity of List {unusable.ListUrl} in Site Role {unusable.SiteRole}: it is not a C# class name " +
                $"with a capital letter, or is taken. Give the Entity another name with {unusable.SiteRole}:{unusable.ListUrl}=Name.");
        }
    }

    /// <summary>
    /// A text's words, each with a capital first, as one C# name: whatever is no letter or digit only separates words.
    /// A digit first gets an underscore before it, and so does a number after a number: <c>Q1 2024</c> is <c>Q1_2024</c>.
    /// </summary>
    private static string PascalCase(string text)
    {
        // Separators go first: a text from SharePoint may hold half a surrogate pair, which cannot be normalized.
        var words = string.Concat(text.Select(c => char.IsLetterOrDigit(c) || IsMark(c) ? c : ' ')).Normalize();
        var name = new StringBuilder();
        var startsWord = true;
        foreach (var c in words.Where(c => !IsMark(c)))
        {
            // Normalizing can give a surrogate pair, which C# takes in no name.
            var isPart = char.IsLetterOrDigit(c);
            if (isPart)
            {
                if (startsWord && char.IsDigit(c) && (name.Length == 0 || char.IsDigit(name[^1])))
                {
                    name.Append('_');
                }

                name.Append(startsWord ? CapitalOf(c) : c);
            }

            startsWord = !isPart;
        }

        return name.ToString();
    }

    /// <summary>
    /// The capital of a letter, or the letter itself, if there is none that every compiler takes for one. .NET gets its capitals from the operating system, which may know letters
    /// that the compiler does not, so the same List would get another name on another machine.
    /// </summary>
    private static char CapitalOf(char letter) =>
        char.ToUpperInvariant(letter) is var capital && char.IsLetter(capital) && IsOfUnicode8(capital) ? capital : letter;

    /// <summary>
    /// Whether a capital was in Unicode by version 8. The C# compiler that runs on .NET Framework knows no later one, and refuses a name that has it (tried with
    /// every capital that .NET 11 has, on Visual Studio's compiler: it takes all that are let through here, and none of the others).
    /// Some letters had no capital then, though they are older: the Georgian ones, which got theirs in Unicode 11, and some of phonetic alphabets, such as <c>U+0282</c>, which got
    /// <c>U+A7C5</c> in Unicode 12. Those capitals are where version 8 had room left, and so will new ones be: that room is left out here, and not only what is in it by now.
    /// </summary>
    private static bool IsOfUnicode8(char capital) =>
        capital is < '\u1C80' or (>= '\u1D00' and < '\uA7B8' and not ('\u2C2F' or '\uA7AE' or '\uA7AF')) or >= '\uFF00';

    /// <summary>Whether a character is an accent or the like, written on the letter before it.</summary>
    private static bool IsMark(char c) =>
        char.GetUnicodeCategory(c) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark;

    [GeneratedRegex(@"^field_[0-9]+\z", RegexOptions.CultureInvariant)]
    private static partial Regex GenericInternalName();

    /// <summary>
    /// Leaves out the start of an escape such as <c>_x0020_</c> that ends an internal name, and the number SharePoint may have
    /// put after it: SharePoint cuts internal names at 32 characters. A shorter one is whole, <c>pos_x</c> for one.
    /// </summary>
    private static string WithoutHalfAnEscape(string internalName) =>
        internalName.Length < 32 ? internalName : HalfAnEscape().Replace(internalName, "");

    [GeneratedRegex(@"_x[0-9a-fA-F]*\z", RegexOptions.CultureInvariant)]
    private static partial Regex HalfAnEscape();

    /// <summary>The first of the names that is one: a text without letters and digits gives none.</summary>
    private static string FirstName(params string[] names) => names.First(n => n.Length > 0);

    private static string LastPartOfUrl(SelectedList list) => PascalCase(list.Schema.Url.Split('/')[^1]);

    /// <summary>
    /// Whether a text can name a class. The compiler warns about one in lower-case ASCII letters only, which may become a
    /// keyword: <c>record</c> did.
    /// </summary>
    private static bool IsClassName(string name) => CSharpText.IsIdentifier(name) && !name.All(char.IsAsciiLetterLower);
}

/// <summary>A name the developer asked for as the Entity of a List.</summary>
/// <param name="Name">The name.</param>
/// <param name="SiteRole">The Site Role the List is in.</param>
/// <param name="ListUrl">The List's web-relative URL.</param>
internal sealed record AskedName(string Name, string SiteRole, string ListUrl);
