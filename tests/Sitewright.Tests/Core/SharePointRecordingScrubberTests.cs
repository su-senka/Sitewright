using System.Text.Json;
using System.Text.Json.Nodes;
using AwesomeAssertions;
using Sitewright.Core.Tests.Contracts;
using Sitewright.Core.Tests.Recordings;

namespace Sitewright.Core.Tests.Core;

public sealed class SharePointRecordingScrubberTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "sp-scrub-" + Guid.NewGuid().ToString("N"));

    public void Dispose()
    {
        if (Directory.Exists(_root))
            Directory.Delete(_root, recursive: true);
    }

    // Values a real farm could return. None of them may survive scrubbing.
    private static readonly string[] Originals =
    [
        "spfarm01.corp.fabrikam.com", "FABRIKAM\\alice.smith", "alice.smith", "Alice Smith", "alice.smith@fabrikam.com",
        "10.20.30.40", "s-1-5-21-2127521184-1604012920-1887927527-1105", "Fabrikam Legal"
    ];

    [Fact]
    public void Scrub_ReplacesHostsLoginsEmailsNamesAndIps()
    {
        var body = new JsonObject
        {
            ["Id"] = 7,
            ["LoginName"] = "i:0#.w|fabrikam\\alice.smith",
            ["Title"] = "Alice Smith",
            ["Email"] = "alice.smith@fabrikam.com",
            ["PrincipalType"] = 1,
            ["Groups"] = new JsonArray(new JsonObject
            {
                ["LoginName"] = "c:0+.w|s-1-5-21-2127521184-1604012920-1887927527-1105",
                ["Title"] = "Fabrikam Legal",
                ["PrincipalType"] = 4
            }),
            ["Author"] = new JsonObject { ["LoginName"] = "SHAREPOINT\\system", ["Title"] = "System Account", ["PrincipalType"] = 1 },
            ["__metadata"] = new JsonObject { ["type"] = "SP.User", ["uri"] = "https://spfarm01.corp.fabrikam.com/sites/legal/_api/web/getuserbyid(7)" },
            ["Note"] = "Requested from 10.20.30.40 by Alice Smith; Microsoft.SharePoint, Version=16.0.0.0"
        }.ToJsonString();

        var recording = Recording(
            "GET",
            "https://spfarm01.corp.fabrikam.com/sites/legal/_api/web/siteusers?$filter=LoginName%20eq%20%27i%3A0%23.w%7Cfabrikam%5Calice.smith%27",
            body);

        var scrubbed = new SharePointRecordingScrubber(Options()).Scrub(recording);

        foreach (var original in Originals)
            scrubbed.Should().NotContainEquivalentOf(original);

        var root = JsonNode.Parse(scrubbed)!;
        root["Request"]!["Url"]!.GetValue<string>().Should()
            .Be("https://sharepoint.contoso.local/sites/legal/_api/web/siteusers?$filter=LoginName eq 'i:0#.w|CONTOSO\\user1'");

        var user = JsonNode.Parse(root["Response"]!["Body"]!.GetValue<string>())!;
        user["LoginName"]!.GetValue<string>().Should().Be("i:0#.w|CONTOSO\\user1");
        user["Title"]!.GetValue<string>().Should().Be("User 1");
        user["Email"]!.GetValue<string>().Should().MatchRegex(@"^user\d+@contoso\.com$");
        user["Groups"]![0]!["Title"]!.GetValue<string>().Should().Be("Contoso Group");
        user["Author"]!["LoginName"]!.GetValue<string>().Should().Be("SHAREPOINT\\system", "well-known accounts stay");
        user["Author"]!["Title"]!.GetValue<string>().Should().Be("System Account");
        user["__metadata"]!["type"]!.GetValue<string>().Should().Be("SP.User", "type names are not host names");
        user["Note"]!.GetValue<string>().Should().Be("Requested from 192.0.2.1 by User 1; Microsoft.SharePoint, Version=16.0.0.0");
    }

    [Fact]
    public void Scrub_LeavesSchemaHostsAndBuildNumbersAlone()
    {
        var recording = Recording("GET", "https://sp/sites/team/_api/web", "{\"odata.metadata\":\"http://schemas.microsoft.com/ado/2007/08/dataservices\",\"Type\":\"SP.Web\"}",
            ("MicrosoftSharePointTeamServices", "16.0.0.17928"));

        var scrubbed = new SharePointRecordingScrubber().Scrub(recording);

        scrubbed.Should().Contain("schemas.microsoft.com").And.Contain("16.0.0.17928").And.Contain("SP.Web");
        JsonNode.Parse(scrubbed)!["Request"]!["Url"]!.GetValue<string>().Should().Be("https://sharepoint.contoso.local/sites/team/_api/web");
    }

    [Fact]
    public async Task ScrubDirectoryAsync_UsesOnePlaceholderPerPersonAcrossFilesAndKeepsTheOriginals()
    {
        var source = Directory.CreateDirectory(Path.Combine(_root, "raw")).FullName;
        var target = Path.Combine(_root, "scrubbed");
        var first = Recording("GET", "https://spfarm01.corp.fabrikam.com/sites/legal/_api/web/currentuser",
            "{\"LoginName\":\"i:0#.w|fabrikam\\\\alice.smith\",\"Title\":\"Alice Smith\"}");
        var second = Recording("POST", "https://spfarm01.corp.fabrikam.com/sites/legal/_api/web/ensureuser",
            "{\"Id\":7,\"LoginName\":\"i:0#.w|FABRIKAM\\\\alice.smith\",\"Title\":\"Alice Smith\"}");
        await File.WriteAllTextAsync(Path.Combine(source, "0001.json"), first);
        await File.WriteAllTextAsync(Path.Combine(source, "0002.json"), second);

        var count = await new SharePointRecordingScrubber().ScrubDirectoryAsync(source, target);

        count.Should().Be(2);
        (await File.ReadAllTextAsync(Path.Combine(source, "0001.json"))).Should().Be(first);
        var a = JsonNode.Parse(JsonNode.Parse(await File.ReadAllTextAsync(Path.Combine(target, "0001.json")))!["Response"]!["Body"]!.GetValue<string>())!;
        var b = JsonNode.Parse(JsonNode.Parse(await File.ReadAllTextAsync(Path.Combine(target, "0002.json")))!["Response"]!["Body"]!.GetValue<string>())!;
        a["LoginName"]!.GetValue<string>().Should().Be(b["LoginName"]!.GetValue<string>()).And.Be("i:0#.w|CONTOSO\\user1");
        a["Title"]!.GetValue<string>().Should().Be("User 1");
    }

    [Fact]
    public async Task ScrubDirectoryAsync_RefusesToOverwriteTheOriginals()
    {
        var source = Directory.CreateDirectory(Path.Combine(_root, "raw")).FullName;

        var act = () => new SharePointRecordingScrubber().ScrubDirectoryAsync(source, source + Path.DirectorySeparatorChar);

        await act.Should().ThrowAsync<ArgumentException>();
    }

    [Fact]
    public async Task RecordScrubReplay_DrivesTheClientWithScrubbedResponses()
    {
        var raw = Path.Combine(_root, "raw");
        var scrubbed = Path.Combine(_root, "scrubbed");

        // 1. Record what a "real" farm returns.
        var farm = new QueueMessageHandler(_ => SharePointContractTestHelpers.JsonResponse(
            "{\"Id\":7,\"LoginName\":\"i:0#.w|fabrikam\\\\alice.smith\",\"Title\":\"Alice Smith\",\"Email\":\"alice.smith@fabrikam.com\",\"IsSiteAdmin\":false}"));
        using (var recordingClient = new HttpClient(new SharePointRecordingHandler(new SharePointRecordingOptions { Directory = raw }) { InnerHandler = farm })
               { BaseAddress = new Uri("https://spfarm01.corp.fabrikam.com/sites/legal/") })
        {
            await CreateSiteClient(recordingClient, "https://spfarm01.corp.fabrikam.com/sites/legal").GetCurrentUserAsync();
        }

        // 2. Scrub. 3. Replay against the client pointed at the placeholder host.
        await new SharePointRecordingScrubber().ScrubDirectoryAsync(raw, scrubbed);
        foreach (var file in Directory.GetFiles(scrubbed))
            foreach (var original in Originals)
                (await File.ReadAllTextAsync(file)).Should().NotContainEquivalentOf(original);

        var replay = RecordingReplayHandler.FromDirectory(scrubbed);
        using var replayClient = new HttpClient(replay) { BaseAddress = new Uri("https://sharepoint.contoso.local/sites/legal/") };

        var user = await CreateSiteClient(replayClient, "https://sharepoint.contoso.local/sites/legal").GetCurrentUserAsync();

        user.LoginName.Should().Be("i:0#.w|CONTOSO\\user1");
        user.Title.Should().Be("User 1");
        user.Email.Should().MatchRegex(@"^user\d+@contoso\.com$");
        replay.Unused.Should().BeEmpty();
    }

    private static SharePointRecordingScrubOptions Options()
    {
        var options = new SharePointRecordingScrubOptions();
        options.Replacements["Fabrikam Legal"] = "Contoso Group";
        return options;
    }

    private static SharePointSiteClient CreateSiteClient(HttpClient client, string siteUrl)
        => new(client, new SharePointRequestExecutor(new SharePointFormDigestProvider(new SharePointOnPremOptions { SiteBaseUrl = siteUrl })));

    private static string Recording(string method, string url, string responseBody, params (string Name, string Value)[] responseHeaders)
    {
        var headers = new JsonObject { ["Content-Type"] = new JsonArray("application/json;odata=nometadata;charset=utf-8") };
        foreach (var (name, value) in responseHeaders)
            headers[name] = new JsonArray(value);

        return new JsonObject
        {
            ["StartedUtc"] = "2026-12-24T10:00:00+00:00",
            ["Request"] = new JsonObject
            {
                ["Method"] = method, ["Url"] = url, ["StatusCode"] = null,
                ["Headers"] = new JsonObject { ["Authorization"] = new JsonArray("[redacted]") }, ["Body"] = null, ["BodyNote"] = null
            },
            ["Response"] = new JsonObject
            {
                ["Method"] = null, ["Url"] = null, ["StatusCode"] = 200, ["Headers"] = headers, ["Body"] = responseBody, ["BodyNote"] = null
            }
        }.ToJsonString(new JsonSerializerOptions { WriteIndented = true });
    }
}
