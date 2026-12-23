namespace SharePoint.Lists.Scaffolding;

/// <summary>What the generated code is called, and what is part of it.</summary>
/// <param name="ContextName">The List Context's class name, e.g. <c>PortalContext</c>.</param>
/// <param name="Namespace">The namespace of every generated class, e.g. <c>Contoso.Portal</c>.</param>
public sealed record ScaffoldOptions(string ContextName, string Namespace)
{
    /// <summary>Whether every Entity gets the columns <c>Created</c>, <c>Modified</c>, <c>Author</c> and <c>Editor</c>, which SharePoint fills in itself.</summary>
    public bool SystemColumns { get; init; }

    /// <summary>
    /// Whether the List Context gets no <c>OnConfiguring</c>, which binds each Site Role to the Site its Lists were scaffolded from. The
    /// application then has to bind every Site Role itself, and creating a List Context fails for one it forgets.
    /// </summary>
    public bool SuppressOnConfiguring { get; init; }
}
