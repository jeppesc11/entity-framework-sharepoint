namespace SharePoint.Lists.Execution;

/// <summary>How a query has ended.</summary>
internal abstract record QueryEnd
{
    private QueryEnd()
    {
    }

    /// <summary>The caller has got all that it asked for.</summary>
    /// <param name="Items">How many items that was.</param>
    public sealed record Ran(int Items) : QueryEnd;

    /// <summary>The caller wanted no more, as after a <c>break</c> in an <c>await foreach</c>.</summary>
    /// <param name="Items">How many items it had got by then.</param>
    public sealed record Left(int Items) : QueryEnd;

    /// <summary>The caller has cancelled it.</summary>
    /// <param name="Items">How many items it had got by then.</param>
    public sealed record Cancelled(int Items) : QueryEnd;

    /// <summary>The caller has got an exception that says what went wrong.</summary>
    /// <param name="Error">The exception.</param>
    public sealed record Failed(Exception Error) : QueryEnd;
}
