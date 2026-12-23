namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// The scaffolding cannot be done as asked, e.g. a List does not exist. The message is written for the developer, says
/// what to do, and never holds a token or a secret.
/// </summary>
public sealed class ScaffoldingException : Exception
{
    /// <param name="message">What is wrong.</param>
    /// <param name="innerException">What caused it, if anything.</param>
    internal ScaffoldingException(string message, Exception? innerException = null)
        : base(message, innerException) =>
        Problems = [message];

    /// <summary>Several things are wrong at once, e.g. two Lists that do not exist.</summary>
    /// <param name="problems">What is wrong, one sentence each.</param>
    internal ScaffoldingException(IReadOnlyList<string> problems)
        : base(string.Join(Environment.NewLine, problems)) =>
        Problems = problems;

    /// <summary>Everything that is wrong, one sentence each: the message itself if it is only one thing.</summary>
    public IReadOnlyList<string> Problems { get; }
}
