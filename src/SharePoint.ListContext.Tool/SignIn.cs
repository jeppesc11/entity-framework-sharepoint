namespace SharePoint.Lists.Tool;

/// <summary>How to sign in, as the developer's own app registration.</summary>
/// <param name="TenantId">The tenant's id or domain.</param>
/// <param name="ClientId">The app registration's client id.</param>
internal abstract record SignIn(string TenantId, string ClientId);
