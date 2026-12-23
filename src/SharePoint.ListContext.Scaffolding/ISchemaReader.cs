namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// The seam between SharePoint and code generation: everything the scaffolding knows of a Site comes through it, as plain
/// records. It only reads.
/// </summary>
internal interface ISchemaReader
{
    /// <summary>Finds every List of a Site, hidden ones and document libraries included.</summary>
    /// <param name="site">The Site's absolute URL.</param>
    /// <param name="cancellationToken">Cancels the read between requests.</param>
    /// <exception cref="ScaffoldingException">The Site was not found or is not accessible; the message names it.</exception>
    Task<IReadOnlyList<SiteList>> FindListsAsync(Uri site, CancellationToken cancellationToken);

    /// <summary>Reads the columns of Lists of one Site.</summary>
    /// <param name="site">The absolute URL of the Site the Lists are on.</param>
    /// <param name="lists">The Lists, as <see cref="FindListsAsync"/> found them.</param>
    /// <param name="cancellationToken">Cancels the read between requests.</param>
    /// <returns>The Lists, in the same order.</returns>
    /// <exception cref="ScaffoldingException">The Site or some of the Lists could not be read; it names every one of them.</exception>
    Task<IReadOnlyList<ListSchema>> ReadListsAsync(Uri site, IReadOnlyList<SiteList> lists, CancellationToken cancellationToken);
}
