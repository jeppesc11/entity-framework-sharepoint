namespace SharePoint.Lists;

/// <summary>
/// One way a Site differs from the model of a <see cref="ListContext"/>, as <see cref="ListContext.GetModelDeviationsAsync"/> finds it: a List or a column that is not there, a column
/// that does not fit its property, or a required column that every Add leaves empty.
/// </summary>
public sealed class ModelDeviation
{
    // It has no enum of kinds, which would grow with every new check: to correct a Site by applying its template again takes the List, not the kind.
    // The constructor is for tests of applications, which are to compile with a later release too. So what is known of a deviation one day, and is not a parameter now,
    // becomes a property to set. Each parameter is called as its property, or .NET could not read one from JSON.

    /// <summary>
    /// Makes a deviation, for an application's own tests:
    /// <c>new ModelDeviation("Lists/Orders", site, "Segment", "List Lists/Orders has no column 'Segment'.")</c>.
    /// </summary>
    /// <param name="list">The List, e.g. <c>Lists/Orders</c>.</param>
    /// <param name="site">The Site that differs.</param>
    /// <param name="column">The internal name of the column; <c>null</c> if the List itself is missing.</param>
    /// <param name="message">What is wrong, as a sentence.</param>
    /// <param name="stopsOnlyAdds">Whether all but an Add works.</param>
    /// <exception cref="ArgumentException">It stops only Adds, and has no column: a List that is missing stops everything.</exception>
    public ModelDeviation(string list, Uri site, string? column, string message, bool stopsOnlyAdds = false)
    {
        ArgumentNullException.ThrowIfNull(list);
        ArgumentNullException.ThrowIfNull(site);
        ArgumentNullException.ThrowIfNull(message);
        if (stopsOnlyAdds && column is null)
        {
            throw new ArgumentException("What stops only Adds is a required column, and a List that is missing stops everything: name the column.", nameof(column));
        }

        Site = site;
        List = list;
        Column = column;
        Message = message;
        StopsOnlyAdds = stopsOnlyAdds;
    }

    /// <summary>The Site that differs, by the address that its Site Role is bound to.</summary>
    public Uri Site { get; }

    /// <summary>
    /// The List, as the model identifies it: its web-relative URL, e.g. <c>Lists/ProjectRequests</c>, or its title, e.g. <c>title 'Employee Tasks'</c>.
    /// </summary>
    public string List { get; }

    /// <summary>The internal name of the column that is missing, or is not as the model has it; <c>null</c> if the List itself is missing.</summary>
    public string? Column { get; }

    /// <summary>What is wrong, as a sentence that names the Site, the List and the column: the one that is in the error of <see cref="ListContext.ValidateModelAsync"/>.</summary>
    public string Message { get; }

    /// <summary>
    /// Whether the List can be read, and its items changed, but nothing can be added: the column is required and has no default value, and the Entity has no property that is written
    /// to it. <see cref="ListContext.ValidateModelAsync"/> does not throw for it, so that an application that only reads still starts.
    /// </summary>
    public bool StopsOnlyAdds { get; }

    /// <summary>The <see cref="Message"/>.</summary>
    public override string ToString() => Message;
}
