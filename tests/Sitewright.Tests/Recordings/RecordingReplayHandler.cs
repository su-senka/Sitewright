using System.Net;
using System.Text;
using System.Text.Json;

namespace Sitewright.Core.Tests.Recordings;

/// <summary>
/// Answers requests from recordings written by <see cref="SharePointRecordingHandler"/> (scrubbed or not), so a real
/// server's responses can drive the clients in a test. Requests are matched by method and decoded path and query, in
/// recording order; each recorded exchange is used once.
/// </summary>
internal sealed class RecordingReplayHandler : HttpMessageHandler
{
    private readonly List<RecordedExchange> _exchanges;
    private readonly bool[] _used;

    private RecordingReplayHandler(List<RecordedExchange> exchanges)
    {
        _exchanges = exchanges;
        _used = new bool[exchanges.Count];
    }

    /// <summary>Loads every <c>*.json</c> file in <paramref name="directory"/>, ordered by file name (the recorder's timestamp order).</summary>
    public static RecordingReplayHandler FromDirectory(string directory)
        => FromJson(Directory.EnumerateFiles(directory, "*.json").Order(StringComparer.Ordinal).Select(File.ReadAllText));

    public static RecordingReplayHandler FromJson(IEnumerable<string> recordings)
        => new(recordings.Select(json => JsonSerializer.Deserialize<RecordedExchange>(json)
                                       ?? throw new InvalidDataException("Empty recording.")).ToList());

    /// <summary>Recorded exchanges no request has used yet.</summary>
    public IEnumerable<string> Unused
        => _exchanges.Where((_, i) => !_used[i]).Select(e => $"{e.Request?.Method} {e.Request?.Url}");

    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var key = Key(request.Method.Method, request.RequestUri?.ToString());
        for (var i = 0; i < _exchanges.Count; i++)
        {
            var exchange = _exchanges[i];
            if (_used[i] || Key(exchange.Request?.Method, exchange.Request?.Url) != key)
                continue;

            _used[i] = true;
            return Task.FromResult(ToResponse(exchange.Response, request));
        }

        throw new InvalidOperationException($"No recorded response for {key}. Unused recordings: {string.Join(", ", Unused)}");
    }

    private static HttpResponseMessage ToResponse(RecordedMessage recorded, HttpRequestMessage request)
    {
        var response = new HttpResponseMessage((HttpStatusCode)(recorded.StatusCode ?? 200)) { RequestMessage = request };
        var content = new ByteArrayContent(Encoding.UTF8.GetBytes(recorded.Body ?? string.Empty));

        foreach (var (name, values) in recorded.Headers ?? new Dictionary<string, string[]>())
        {
            if (name.Equals("Content-Length", StringComparison.OrdinalIgnoreCase))
                continue;

            if (!response.Headers.TryAddWithoutValidation(name, values))
                content.Headers.TryAddWithoutValidation(name, values);
        }

        response.Content = content;
        return response;
    }

    /// <summary>Method plus decoded path and query, ignoring the host (scrubbing replaces it).</summary>
    private static string Key(string? method, string? url)
    {
        if (url is null)
            return $"{method} ?";

        var pathAndQuery = Uri.TryCreate(url, UriKind.Absolute, out var uri) ? uri.PathAndQuery : url;
        return $"{method?.ToUpperInvariant()} {Uri.UnescapeDataString(pathAndQuery).ToLowerInvariant()}";
    }

    private sealed record RecordedExchange(DateTimeOffset StartedUtc, RecordedMessage? Request, RecordedMessage Response);

    private sealed record RecordedMessage(
        string? Method,
        string? Url,
        int? StatusCode,
        Dictionary<string, string[]>? Headers,
        string? Body,
        string? BodyNote);
}
