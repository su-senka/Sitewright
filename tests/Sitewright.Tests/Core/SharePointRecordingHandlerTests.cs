using System.Net;
using System.Net.Http.Headers;
using System.Text;
using AwesomeAssertions;
using Sitewright.Core.Tests.Contracts;

namespace Sitewright.Core.Tests.Core;

public sealed class SharePointRecordingHandlerTests : IDisposable
{
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "sp-recordings-" + Guid.NewGuid().ToString("N"));

    public void Dispose()
    {
        if (Directory.Exists(_directory))
            Directory.Delete(_directory, recursive: true);
    }

    [Fact]
    public async Task SendAsync_WritesRedactedExchangeAndLeavesResponseReadable()
    {
        var inner = new QueueMessageHandler(_ =>
        {
            var response = SharePointContractTestHelpers.JsonResponse("{\"FormDigestValue\":\"0xSECRET,20 Dec 2026\",\"FormDigestTimeoutSeconds\":1800}");
            response.Headers.Add("Set-Cookie", "FedAuth=secret-cookie");
            response.Headers.Add("SPRequestGuid", "c0ffee00-0000-0000-0000-000000000001");
            return response;
        });
        using var client = new HttpClient(new SharePointRecordingHandler(new SharePointRecordingOptions { Directory = _directory }) { InnerHandler = inner });

        using var request = new HttpRequestMessage(HttpMethod.Post, "https://sharepoint.contoso.local/sites/team/_api/contextinfo");
        request.Headers.Authorization = new AuthenticationHeaderValue("Negotiate", "secret-token");
        request.Headers.Add("X-RequestDigest", "secret-digest");
        request.Content = new StringContent("{\"a\":1}", Encoding.UTF8, "application/json");

        using var response = await client.SendAsync(request);
        var body = await response.Content.ReadAsStringAsync();

        body.Should().Contain("0xSECRET", "the caller still gets the real response");
        var file = Directory.GetFiles(_directory).Should().ContainSingle().Subject;
        Path.GetFileName(file).Should().Contain("POST-contextinfo");

        var recording = await File.ReadAllTextAsync(file);
        recording.Should().NotContain("secret-token").And.NotContain("secret-digest").And.NotContain("secret-cookie").And.NotContain("0xSECRET");
        recording.Should().Contain("[redacted]").And.Contain("c0ffee00-0000-0000-0000-000000000001").And.Contain("{\\u0022a\\u0022:1}");
    }

    [Fact]
    public async Task SendAsync_DoesNotReadStreamedUploadsOrBinaryDownloads()
    {
        var inner = new QueueMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new ByteArrayContent([1, 2, 3]) { Headers = { ContentType = new MediaTypeHeaderValue("application/octet-stream") } }
        });
        using var client = new HttpClient(new SharePointRecordingHandler(new SharePointRecordingOptions { Directory = _directory }) { InnerHandler = inner });

        var upload = new NonRewindableStream(Encoding.UTF8.GetBytes("file content"));
        using var request = new HttpRequestMessage(HttpMethod.Post, "https://sharepoint.contoso.local/sites/team/_api/web/files/add")
        {
            Content = new StreamContent(upload)
        };

        using var response = await client.SendAsync(request);

        (await response.Content.ReadAsByteArrayAsync()).Should().Equal(1, 2, 3);
        var recording = await File.ReadAllTextAsync(Directory.GetFiles(_directory).Single());
        recording.Should().Contain("streamed body, not captured").And.Contain("body not captured (application/octet-stream");
        recording.Should().NotContain("file content");
    }

    [Fact]
    public void Constructor_WhenDirectoryMissing_Throws()
    {
        var act = () => new SharePointRecordingHandler(new SharePointRecordingOptions());

        act.Should().Throw<ArgumentException>();
    }

    private sealed class NonRewindableStream(byte[] data) : MemoryStream(data)
    {
        public override bool CanSeek => false;
    }
}
