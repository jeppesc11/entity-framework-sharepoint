using PnP.Core.Services;

namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// Scaffolds the Entities and the List Context of SharePoint.ListContext from Lists that exist: reads their schemas, and
/// generates the code. It only reads from SharePoint, and writes no files.
/// </summary>
public sealed class Scaffolder
{
    private readonly ISchemaReader _reader;

    /// <summary>A scaffolder that reads through PnP.Core.</summary>
    /// <param name="contexts">PnP.Core's factory, whose default authentication provider signs in.</param>
    public Scaffolder(IPnPContextFactory contexts)
        : this(new PnPCoreSchemaReader(contexts ?? throw new ArgumentNullException(nameof(contexts))))
    {
    }

    /// <summary>A scaffolder that reads through this seam.</summary>
    internal Scaffolder(ISchemaReader reader) => _reader = reader;

    /// <summary>Scaffolds Lists of one or more Sites into one List Context. The same Lists give the same files.</summary>
    /// <param name="sites">The Sites, each in a Site Role of its own, and which of their Lists.</param>
    /// <param name="options">What the generated code is called, and what is part of it.</param>
    /// <param name="cancellationToken">Cancels the read between requests.</param>
    /// <returns>The files, and a warning for everything that was left out or that the model cannot do.</returns>
    /// <exception cref="ScaffoldingException">
    /// A Site or List cannot be scaffolded, or a name asked for cannot be used in C#. A sign-in that fails throws what the
    /// authentication provider throws.
    /// </exception>
    /// <exception cref="ArgumentException">Two of the Sites have the same Site Role, or a URL is not an absolute https URL.</exception>
    public Task<ScaffoldedCode> ScaffoldAsync(
        IReadOnlyList<RequestedSite> sites, ScaffoldOptions options, CancellationToken cancellationToken = default) =>
        ScaffoldAsync(sites, options, () => [], cancellationToken);

    /// <summary>
    /// Scaffolds Lists of one or more Sites into one List Context, to replace files that were generated earlier. A List or a column that is in those keeps the
    /// names it has there, so that code which uses them goes on with the same one.
    /// </summary>
    /// <param name="sites">The Sites, each in a Site Role of its own, and which of their Lists.</param>
    /// <param name="options">What the generated code is called, and what is part of it.</param>
    /// <param name="earlier">
    /// The C# files in the folder that the new ones are for. Of those that were not generated, only the names count that your own part of a generated class has: nothing new gets one.
    /// </param>
    /// <param name="cancellationToken">Cancels the read between requests.</param>
    /// <returns>The files, and a warning for everything that was left out or that the model cannot do.</returns>
    /// <exception cref="ScaffoldingException">
    /// A Site or List cannot be scaffolded, or a name asked for cannot be used in C#. A sign-in that fails throws what the
    /// authentication provider throws.
    /// </exception>
    /// <exception cref="ArgumentException">Two of the Sites have the same Site Role, or a URL is not an absolute https URL.</exception>
    public Task<ScaffoldedCode> ScaffoldAsync(
        IReadOnlyList<RequestedSite> sites, ScaffoldOptions options, IReadOnlyList<ScaffoldedFile> earlier, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(earlier);
        return ScaffoldAsync(sites, options, () => earlier, cancellationToken);
    }

    /// <summary>
    /// The same, but it asks for the earlier files only when it has read the Lists: signing in can take minutes, in which the files may change.
    /// </summary>
    internal async Task<ScaffoldedCode> ScaffoldAsync(
        IReadOnlyList<RequestedSite> sites, ScaffoldOptions options, Func<IReadOnlyList<ScaffoldedFile>> earlier, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(sites);
        ArgumentNullException.ThrowIfNull(options);
        if (sites.GroupBy(s => s.SiteRole, StringComparer.OrdinalIgnoreCase).FirstOrDefault(g => g.Count() > 1) is { } twice)
        {
            throw new ArgumentException($"Site Role {twice.Key} is given more than once: each Site needs a Site Role of its own.", nameof(sites));
        }

        if (sites.FirstOrDefault(s => !IsHttps(s.Url)) is { } unencrypted)
        {
            throw new ArgumentException(
                $"The URL of Site Role '{unencrypted.SiteRole}' must be an absolute https URL, so that the access token goes out encrypted, but was '{unencrypted.Url}'.", nameof(sites));
        }

        var (lists, leftOut) = await ListSelection.ReadAsync(_reader, sites, cancellationToken).ConfigureAwait(false);
        var code = CodeGenerator.Generate(lists, options, earlier());
        return code with { Warnings = [.. leftOut, .. code.Warnings] };
    }

    /// <summary>Whether a Site can be read at a URL: every request carries the access token, which only https encrypts.</summary>
    internal static bool IsHttps(Uri url) => url.IsAbsoluteUri && url.Scheme == Uri.UriSchemeHttps;
}
