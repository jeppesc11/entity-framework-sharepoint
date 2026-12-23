using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

internal static class WriteRequests
{
    extension(WriteRequest request)
    {
        /// <summary>The column values the request sends, as JSON; <c>null</c> for a recycle or delete, which sends none.</summary>
        public string? Body =>
            request switch
            {
                WriteRequest.Add add => add.Body,
                WriteRequest.Update update => update.Body,
                WriteRequest.Overwrite overwrite => overwrite.Body,
                _ => null,
            };
    }
}
