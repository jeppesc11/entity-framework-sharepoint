namespace SharePoint.Lists.Writing;

/// <summary>Why a change is refused before anything is sent, by whether the application can correct it. The one is an <see cref="InvalidChangeException"/>, the other is not.</summary>
internal abstract record Refusal
{
    private Refusal(string reason) => Reason = reason;

    /// <summary>What is wrong, and what to do about it, for the developer.</summary>
    public string Reason { get; init; }

    /// <summary>Another value corrects the change, or registering it in another way, such as with fewer columns.</summary>
    /// <param name="Reason">What is wrong, and what to do about it.</param>
    /// <param name="PropertyName">The property that is wrong; <c>null</c> if it is none.</param>
    public sealed record OfChange(string Reason, string? PropertyName) : Refusal(Reason);

    /// <summary>No value corrects it: the model does not fit the List, or the library does not write the column at all.</summary>
    /// <param name="Reason">What is wrong, and what to do about it.</param>
    public sealed record OfModel(string Reason) : Refusal(Reason);
}
