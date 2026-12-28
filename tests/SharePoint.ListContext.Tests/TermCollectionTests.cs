using System.Net;
using System.Text;
using System.Text.Json;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http;
using PnP.Core.Services;
using SharePoint.Lists.Gateway;

namespace SharePoint.Lists.Tests;

/// <summary>
/// Reading a multi-value managed metadata column. PnP.Core loses the terms of the object SharePoint answers with,
/// so the gateway hands PnP.Core the array inside it. The responses here are as a live tenant sent them, shortened. What
/// PnP.Core makes of the array is verified by the integration suite.
/// </summary>
public sealed class TermCollectionTests
{
    private const string Cloud = """{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValue","Label":"Cloud","TermGuid":"d3ae298e-4ef5-489e-a572-26fa66dbc454","WssId":1}""";
    private const string Research = """{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValue","Label":"R\uff06D","TermGuid":"91ef9969-e764-40c9-b77c-1db907b40363","WssId":3}""";
    private static readonly Uri Query = new("https://contoso.sharepoint.com/sites/customer-1/_vti_bin/client.svc/ProcessQuery");

    [Fact]
    public void Each_collection_of_terms_becomes_the_array_it_holds_and_the_rest_stays_byte_for_byte()
    {
        Assert.Equal(
            Response("[]", $"[{Cloud}]", $"[{Research},{Cloud}]"),
            AsArrays(Response(Collection(""), Collection(Cloud), Collection($"{Research},{Cloud}"))));
    }

    [Fact]
    public void Whitespace_and_further_properties_of_a_collection_do_not_matter()
    {
        Assert.Equal(
            $$"""{ "Topics": [ {{Cloud}} ], "Title": "a" }""",
            AsArrays($$"""{ "Topics": { "_ObjectType_": "SP.Taxonomy.TaxonomyFieldValueCollection", "Other": {"a":[1]}, "_Child_Items_": [ {{Cloud}} ], "More": 1 }, "Title": "a" }"""));
    }

    [Theory]
    [InlineData("""{"Department":{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValue","Label":"Cloud"}}""")] // One term.
    [InlineData("""{"Reviewers$SP.FieldUserValue$  Array":[{"_ObjectType_":"SP.FieldUserValue","LookupId":3}]}""")]
    [InlineData("""{"Title":"SP.Taxonomy.TaxonomyFieldValueCollection"}""")] // Text an item holds.
    [InlineData("""{"Title":"{\"_ObjectType_\":\"SP.Taxonomy.TaxonomyFieldValueCollection\",\"_Child_Items_\":[]}"}""")]
    [InlineData("""{"Topics":{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValueCollection"}}""")] // Not the shape SharePoint sends.
    [InlineData("""<html>SP.Taxonomy.TaxonomyFieldValueCollection</html>""")]
    [InlineData("")]
    public void Any_other_response_is_left_as_it_is(string body)
    {
        Assert.Null(AsArrays(body));
    }

    [Fact]
    public async Task A_query_in_the_scope_gets_the_arrays_with_the_responses_headers_kept()
    {
        await using var pipeline = Pipeline.Create(Response(Collection(Cloud)));

        using var own = OwnRequestScope.Begin((_, _) => Task.FromResult(true), CancellationToken.None);
        using var scope = QueryAnswerScope.Begin(hasTermCollections: true, new HashSet<string>());
        var response = await pipeline.SendAsync();

        var body = await response.Content.ReadAsStringAsync();
        Assert.Equal(Response($"[{Cloud}]"), body);
        Assert.Equal("application/json; charset=utf-8", response.Content.Headers.ContentType!.ToString());
        Assert.Equal(Encoding.UTF8.GetByteCount(body), response.Content.Headers.ContentLength);
        using var parsed = JsonDocument.Parse(body);
    }

    [Fact]
    public async Task A_response_without_terms_can_still_be_read_in_the_scope()
    {
        await using var pipeline = Pipeline.Create("""{"Title":"a"}""");

        using var own = OwnRequestScope.Begin((_, _) => Task.FromResult(true), CancellationToken.None);
        using var scope = QueryAnswerScope.Begin(hasTermCollections: true, new HashSet<string>());
        var response = await pipeline.SendAsync();

        Assert.Equal("""{"Title":"a"}""", await response.Content.ReadAsStringAsync());
    }

    [Fact]
    public async Task The_applications_own_PnP_Core_requests_outside_the_scope_are_not_touched()
    {
        await using var pipeline = Pipeline.Create(Response(Collection(Cloud)));
        using (QueryAnswerScope.Begin(hasTermCollections: true, new HashSet<string>()))
        {
        }

        var response = await pipeline.SendAsync();

        Assert.Equal(Response(Collection(Cloud)), await response.Content.ReadAsStringAsync());
    }

    private static string? AsArrays(string body) =>
        TermCollections.AsArrays(Encoding.UTF8.GetBytes(body)) is { } replaced ? Encoding.UTF8.GetString(replaced.Span) : null;

    private static string Collection(string terms) =>
        $$"""{"_ObjectType_":"SP.Taxonomy.TaxonomyFieldValueCollection","_Child_Items_":[{{terms}}]}""";

    /// <summary>The answer to a CAML query, with one item per value of the Topics column.</summary>
    private static string Response(params string[] topics) =>
        """[{"SchemaVersion":"15.0.0.0","ErrorInfo":null},4,{"_ObjectType_":"SP.ListItemCollection","ListItemCollectionPosition":null,"_Child_Items_":[""" +
        string.Join(",", topics.Select((value, i) =>
            $$"""{"_ObjectType_":"SP.ListItem","Id":{{i + 1}},"ID$  Int32":{{i + 1}},"Title":"Æ \u002f {{i}}","Topics":{{value}},"MetaInfo":""}""")) +
        "]}]";

    /// <summary>PnP.Core's SharePoint HTTP pipeline as <c>AddListContext</c> configures it, answered by a stub.</summary>
    private sealed class Pipeline(ServiceProvider provider, HttpMessageInvoker client) : IAsyncDisposable
    {
        public static Pipeline Create(string body)
        {
            var services = new ServiceCollection();
            services.AddLogging();
            services.AddPnPCore(options => options.DisableTelemetry = true);
            services.AddListContext<ProjectsContext>();
            services.Configure<HttpClientFactoryOptions>(
                nameof(SharePointRestClient),
                options => options.HttpMessageHandlerBuilderActions.Add(builder => builder.PrimaryHandler = new Stub(body)));
            var provider = services.BuildServiceProvider();
            var handler = provider.GetRequiredService<IHttpMessageHandlerFactory>().CreateHandler(nameof(SharePointRestClient));
            return new Pipeline(provider, new HttpMessageInvoker(handler, disposeHandler: false));
        }

        public Task<HttpResponseMessage> SendAsync() =>
            client.SendAsync(new HttpRequestMessage(HttpMethod.Post, Query) { Content = new StringContent("<Request />") }, CancellationToken.None);

        public ValueTask DisposeAsync()
        {
            client.Dispose();
            return provider.DisposeAsync();
        }
    }

    private sealed class Stub(string body) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken) =>
            Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(body, Encoding.UTF8, "application/json") });
    }
}
