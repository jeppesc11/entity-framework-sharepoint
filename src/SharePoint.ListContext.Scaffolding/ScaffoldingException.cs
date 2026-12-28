namespace SharePoint.Lists.Scaffolding;

/// <summary>
/// The scaffolding cannot be done as asked, e.g. a List does not exist. The message is written for the developer, says
/// what to do, and never holds a token or a secret.
/// </summary>
public sealed class ScaffoldingException : Exception
{
    /// <summary>One thing is wrong. A program can make what <see cref="Scaffolder"/> throws, for its own tests.</summary>
    /// <param name="message">What is wrong.</param>
    /// <param name="innerException">What caused it, if anything.</param>
    public ScaffoldingException(string message, Exception? innerException = null)
        : base(message, innerException)
    {
        ArgumentNullException.ThrowIfNull(message);
        Problems = [message];
    }

    /// <summary>Several things are wrong at once, e.g. two Lists that do not exist. The message is made of them, one on each line.</summary>
    /// <param name="problems">What is wrong, one sentence each.</param>
    /// <exception cref="ArgumentException">There is none.</exception>
    public ScaffoldingException(IReadOnlyList<string> problems)
        : base(MessageFor(problems)) =>
        Problems = problems;

    /// <summary>Everything that is wrong, one sentence each: the message itself if it is only one thing.</summary>
    public IReadOnlyList<string> Problems { get; }

    private static string MessageFor(IReadOnlyList<string> problems)
    {
        ArgumentNullException.ThrowIfNull(problems);
        return problems.Count > 0 ? string.Join(Environment.NewLine, problems) : throw new ArgumentException("Nothing is wrong: give at least one sentence.", nameof(problems));
    }
}
