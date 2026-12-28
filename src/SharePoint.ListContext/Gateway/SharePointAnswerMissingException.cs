namespace SharePoint.Lists.Gateway;

/// <summary>
/// The gateway's signal that a request got a response with the status of a success, but without what it asked for: a proxy or a gateway on the way emptied or replaced SharePoint's.
/// Whoever asked turns this into an error that names the List as the model does.
/// </summary>
internal sealed class SharePointAnswerMissingException(Exception? readingError = null)
    : Exception("The response has the status of a success, but not what was asked for.", readingError)
{
    /// <summary>What has happened, and what may be to blame.</summary>
    public const string Cause =
        "the response has the status of a success, but not what was asked for. A proxy or a gateway between the application and SharePoint may have emptied or replaced it.";

    /// <summary>What an error says after it has named the answer that is missing.</summary>
    public const string Explanation =
        Cause + " Nothing is known of what SharePoint has, so this is not taken for a List that is empty or does not exist. Try again.";
}
