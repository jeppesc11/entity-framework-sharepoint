namespace SharePoint.Lists.Tool;

/// <summary>Signing in as the app registration itself, with a certificate from the certificate store.</summary>
/// <param name="TenantId">The tenant's id or domain.</param>
/// <param name="ClientId">The app registration's client id.</param>
/// <param name="Thumbprint">The certificate's thumbprint.</param>
internal sealed record CertificateSignIn(string TenantId, string ClientId, string Thumbprint) : SignIn(TenantId, ClientId);
