namespace SharePoint.Lists;

/// <summary>
/// Something is missing in how the application sets up its List Contexts. To the application it is an <see cref="InvalidOperationException"/> like any other. A save tells it by its type from
/// what keeps it from reaching a Site: that may pass, and this does not.
/// </summary>
/// <param name="message">What is missing, and how to add it.</param>
/// <param name="innerException">What PnP.Core says of it, if it was the one to find out.</param>
internal sealed class NotSetUpException(string message, Exception? innerException = null) : InvalidOperationException(message, innerException);
