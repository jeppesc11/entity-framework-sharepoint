using System.Reflection;
using PnP.Core;
using PnP.Core.Services;

namespace SharePoint.Lists.Scaffolding.Tests;

/// <summary>
/// The errors of a Site that cannot be opened, which the tenant tests cannot all provoke: the app they run as can read
/// every Site. What a Site that opens gives is verified by the integration suite.
/// </summary>
public sealed class PnPCoreSchemaReaderTests
{
    private static readonly Uri Site = new("https://contoso.sharepoint.com/sites/hub");

    [Theory]
    [InlineData(404, "was not found")]
    [InlineData(401, "is not accessible")]
    [InlineData(403, "is not accessible")]
    [InlineData(403, "The app registration needs permission to read it, and so does the user who signed in, if any.")]
    [InlineData(500, "SharePoint answered 500")]
    public async Task A_Site_that_cannot_be_opened_gives_an_error_naming_it(int status, string says)
    {
        var refused = new SharePointRestServiceException(ErrorType.SharePointRestServiceError, status, "", null);
        var reader = new PnPCoreSchemaReader(FailingFactory.With(refused));

        var error = await Assert.ThrowsAsync<ScaffoldingException>(() => reader.FindListsAsync(Site, CancellationToken.None));

        Assert.Contains($"Site {Site} ", error.Message);
        Assert.Contains(says, error.Message);
    }

    public class FailingFactory : DispatchProxy
    {
        private Exception _error = null!;

        public static IPnPContextFactory With(Exception error)
        {
            var factory = Create<IPnPContextFactory, FailingFactory>();
            ((FailingFactory)(object)factory)._error = error;
            return factory;
        }

        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args) => throw _error;
    }
}
