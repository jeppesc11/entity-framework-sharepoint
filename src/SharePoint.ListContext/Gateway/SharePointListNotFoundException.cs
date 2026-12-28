namespace SharePoint.Lists.Gateway;

/// <summary>
/// The gateway's signal that a Site gives no List with an id that was found there earlier: the List is gone since, or was found by somebody else and whoever is signed in
/// may not see it. The gateway knows the List only by id, so whoever asked turns this into an error that names the List and the Entity as the model does.
/// </summary>
internal sealed class SharePointListNotFoundException(Guid id, Uri site) : Exception($"Site {site} gives no List with id {id}.");
