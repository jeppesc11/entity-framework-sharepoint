namespace SharePoint.Lists;

/// <summary>
/// Creates List Contexts registered with <c>AddListContext</c>: fixed Site Roles (e.g. Hub) come from the registration
/// and its configuration, varying ones (e.g. CustomerSite) are bound per List Context. It is a singleton, unless it is registered
/// with another lifetime.
/// </summary>
/// <typeparam name="TContext">The List Context.</typeparam>
public interface IListContextFactory<out TContext>
    where TContext : ListContext
{
    /// <summary>
    /// Creates a List Context. The caller owns it and disposes it, which releases the SharePoint connections it opened.
    /// </summary>
    /// <param name="bindSiteRoles">Binds the varying Site Roles, e.g. <c>sites => sites.BindSiteRole("CustomerSite", customerSiteUrl)</c>.</param>
    TContext Create(Action<ListContextOptions>? bindSiteRoles = null);
}
