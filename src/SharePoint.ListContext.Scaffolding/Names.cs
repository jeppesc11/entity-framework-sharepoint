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
        "DiscardPendingChange", "Dispose", "DisposeAsync", "EnsureUsersAsync", "OnConfiguring", "OnModelCreating", "OnModelCreatingPartial",
        "SaveChangesAsync", "Set", "ValidateModelAsync",
    ];

    /// <summary>The types the generated code names without their namespace: one of its own called the same would hide them.</summary>
    private static readonly string[] TypesInUse =
    [
        "DateOnly", "DateTime", "IFieldLookupValue", "IFieldTaxonomyValue", "IFieldUrlValue", "IFieldValueCollection", "IReadOnlyList",
        "ListContext", "ListContextOptions", "ListModelBuilder", "ListSet", "Uri",
    ];

    /// <summary>What no file can be called on Windows, whatever its extension.</summary>
    private static readonly string[] DeviceNames =
    [
        "AUX", "CON", "NUL", "PRN",
        .. Enumerable.Range(0, 10).SelectMany(i => new[] { $"COM{i}", $"LPT{i}" }),
    ];

    /// <summary>
    /// The class name of every List's Entity, in the order of the Lists: the one asked for, or the last part of the List's
    /// URL in PascalCase, with a number if that is taken. Lists of several Site Roles may have the same URL.
    /// </summary>
    /// <param name="lists">The Lists.</param>
    /// <param name="options">What else the generated code is called.</param>
    /// <param name="warnings">Where a warning is added about every name that got a number.</param>
    /// <exception cref="ScaffoldingException">A name asked for cannot be used, or was asked for twice.</exception>
    public static IReadOnlyList<string> Entities(IReadOnlyList<SelectedList> lists, ScaffoldOptions options, List<string> warnings)
    {
        var asked = lists.Where(l => l.EntityName is not null).ToLookup(l => l.EntityName!, StringComparer.OrdinalIgnoreCase);
        if (asked.FirstOrDefault(g => g.Count() > 1) is { } twice)
        {
            throw new ScaffoldingException(
                $"'{twice.Key}' is asked for as the Entity of {twice.Count()} Lists: {string.Join(", ", twice.Select(l => $"{l.SiteRole}:{l.Schema.Url}"))}. Give each its own name.");
        }

        List<TakenName> taken =
        [
            TakenBy(options), .. TypesInUse.Select(n => new TakenName(n, "a type the generated code uses")),
            .. DeviceNames.Select(n => new TakenName(n, "a name no file can have on Windows")),
        ];
        foreach (var list in lists.Where(l => l.EntityName is not null))
        {
            if (!IsClassName(list.EntityName!) || list.EntityName == Key || taken.Exists(t => t.Name.Equals(list.EntityName, StringComparison.OrdinalIgnoreCase)))
            {
                throw new ScaffoldingException(
                    $"'{list.EntityName}' cannot name the Entity of List {list.Schema.Url} in Site Role {list.SiteRole}: it is not a C# class name " +
                    $"with a capital letter, or is taken. Give the Entity another name with {list.SiteRole}:{list.Schema.Url}=Name.");
            }

            taken.Add(new TakenName(list.EntityName!, EntityOf(list)));
        }

        var unnamed = lists.Where(l => l.EntityName is null)
            .Select(l => new WantedName(FirstName(LastPartOfUrl(l), "UnnamedList"), $"{l.SiteRole}/{l.Schema.Url}", EntityOf(l)))
            .ToList();
        if (unnamed.Exists(n => n.Wanted == Key))
        {
            taken.Add(new TakenName(Key, "a property every Entity has"));
        }

        var given = UniqueNames.Of(unnamed, taken);
        warnings.AddRange(NumberedOf(unnamed, given, ""));
        var names = new Queue<string>(given.Select(n => n.Name));
        return lists.Select(l => l.EntityName ?? names.Dequeue()).ToList();

        static string EntityOf(SelectedList list) => $"the Entity of {Of(list)}";
    }

    /// <summary>
    /// The name of every List's <c>ListSet</c> on the List Context, in the order of the Lists: the last part of the List's
    /// URL in PascalCase, so <c>context.Orders</c> holds each <c>Order</c>. An Entity called that has the first right to it.
    /// </summary>
    /// <param name="lists">The Lists.</param>
    /// <param name="entityNames">The name of each List's Entity.</param>
    /// <param name="options">What else the generated code is called.</param>
    /// <param name="warnings">Where a warning is added about every name that got a number.</param>
    public static IReadOnlyList<string> Sets(
        IReadOnlyList<SelectedList> lists, IReadOnlyList<string> entityNames, ScaffoldOptions options, List<string> warnings)
    {
        var wanted = lists.Zip(entityNames, (l, entity) => new WantedName(FirstName(LastPartOfUrl(l), entity), entity, $"the ListSet of {Of(l)}")).ToList();
        var given = UniqueNames.Of(
            wanted,
            [TakenBy(options), .. InEveryClass, .. ListContextMembers.Select(n => new TakenName(n, "a member every List Context has"))]);
        warnings.AddRange(NumberedOf(wanted, given, $"{options.ContextName}."));
        return given.Select(n => n.Name).ToList();
    }

    /// <summary>
    /// The names of an Entity's properties, in the order of <paramref name="wanted"/>, none of them its key's, the class's own,
    /// or one it inherits.
    /// </summary>
    /// <param name="list">The Entity's List.</param>
    /// <param name="entityName">The Entity's name.</param>
    /// <param name="wanted">What each property should be called.</param>
    /// <param name="warnings">Where a warning is added about every name that got a number.</param>
    public static IReadOnlyList<string> Properties(SelectedList list, string entityName, IReadOnlyList<WantedName> wanted, List<string> warnings)
    {
        var given = UniqueNames.Of(wanted, [.. InEveryClass, new TakenName(Key, "the item's id"), new TakenName(entityName, "the Entity itself")]);
        warnings.AddRange(NumberedOf(wanted, given, $"{entityName}.", $" of {Of(list)}"));
        return given.Select(n => n.Name).ToList();
    }

    /// <summary>A warning for every name that got a number: what it is the name of, and what has the name without it.</summary>
    private static IEnumerable<string> NumberedOf(IReadOnlyList<WantedName> wanted, IReadOnlyList<GivenName> given, string scope, string of = "") =>
        wanted.Zip(given).Where(n => n.Second.WhyNumbered is not null).Select(n => $"{scope}{n.Second.Name} is {n.First.What}{of}. {n.Second.WhyNumbered}");

    private static IEnumerable<TakenName> InEveryClass => ObjectMembers.Select(n => new TakenName(n, "a member every class has"));

    private static TakenName TakenBy(ScaffoldOptions options) => new(options.ContextName, "the List Context");

    private static string Of(SelectedList list) => $"List {list.Schema.Url} in Site Role {list.SiteRole}";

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

    private static bool IsListContextName(string name) =>
        IsClassName(name) && !TypesInUse.Concat(DeviceNames).Contains(name, StringComparer.OrdinalIgnoreCase);

    /// <summary>Checks the names the developer chose for the List Context and the namespace.</summary>
    /// <exception cref="ScaffoldingException">One is not a C# name, or hides what the generated code uses.</exception>
    public static void Check(ScaffoldOptions options)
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
    /// The capital of a letter, or the letter itself, if there is none that .NET takes for one: on Linux and macOS the capitals come from the operating
    /// system, which may know letters that the compiler does not.
    /// </summary>
    private static char CapitalOf(char letter) => char.ToUpperInvariant(letter) is var capital && char.IsLetter(capital) ? capital : letter;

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
