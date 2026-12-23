using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace Sitewright.Core;

/// <summary>Settings for <see cref="SharePointRecordingHandler"/>.</summary>
public sealed class SharePointRecordingOptions
{
    /// <summary>Directory the recordings are written to. Created when missing. Required.</summary>
    public string Directory { get; set; } = string.Empty;

    /// <summary>Longest text body kept per request or response, in characters. Longer bodies are truncated. Default: 64 KiB.</summary>
    public int MaxBodyCharacters { get; set; } = 64 * 1024;

    /// <summary>
    /// Header names whose values are replaced with <c>[redacted]</c>. Defaults cover credentials, cookies and the form digest.
    /// </summary>
    public ISet<string> RedactedHeaders { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        "Authorization",
        "Proxy-Authorization",
        "WWW-Authenticate",
        "Proxy-Authenticate",
        "Persistent-Auth",
        "Cookie",
        "Set-Cookie",
        "X-RequestDigest"
    };
}

/// <summary>
/// Writes every request and response that passes through it to a JSON file, one file per exchange, so that real
/// SharePoint behaviour can be captured once and replayed in tests. Credentials, cookies and form digests are redacted;
/// streamed upload bodies and binary downloads are never read, only their size is noted.
/// </summary>
/// <remarks>
/// Recordings still contain site URLs, file names, user logins and e-mail addresses. Review them before sharing.
/// Failures while recording are swallowed: recording never changes what the caller sees.
/// </remarks>
public sealed partial class SharePointRecordingHandler : DelegatingHandler
{
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };

    private readonly SharePointRecordingOptions _options;
    private long _sequence;

    /// <param name="options">Where and how to record.</param>
    public SharePointRecordingHandler(SharePointRecordingOptions options)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        if (string.IsNullOrWhiteSpace(options.Directory))
            throw new ArgumentException("A recording directory is required.", nameof(options));
    }

    /// <inheritdoc />
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
    {
        var started = DateTimeOffset.UtcNow;
        var requestRecord = await TryRecordRequestAsync(request, cancellationToken);

        var response = await base.SendAsync(request, cancellationToken);

        try
        {
            var responseRecord = await RecordResponseAsync(response, cancellationToken);
            await WriteAsync(started, requestRecord, responseRecord, request, cancellationToken);
        }
        catch (Exception) when (!cancellationToken.IsCancellationRequested)
        {
            // Recording is diagnostic only.
        }

        return response;
    }

    private async Task<RecordedMessage?> TryRecordRequestAsync(HttpRequestMessage request, CancellationToken ct)
    {
        try
        {
            var headers = Redact(request.Headers.Concat(request.Content?.Headers ?? Enumerable.Empty<KeyValuePair<string, IEnumerable<string>>>()));
            var (body, note) = await ReadRequestBodyAsync(request.Content, ct);
            return new RecordedMessage(request.Method.Method, request.RequestUri?.ToString(), null, headers, body, note);
        }
        catch (Exception) when (!ct.IsCancellationRequested)
        {
            return null;
        }
    }

    private async Task<RecordedMessage> RecordResponseAsync(HttpResponseMessage response, CancellationToken ct)
    {
        var headers = Redact(response.Headers.Concat(response.Content?.Headers ?? Enumerable.Empty<KeyValuePair<string, IEnumerable<string>>>()));
        var (body, note) = await ReadResponseBodyAsync(response.Content, ct);
        return new RecordedMessage(null, null, (int)response.StatusCode, headers, body, note);
    }

    private async Task<(string? Body, string? Note)> ReadRequestBodyAsync(HttpContent? content, CancellationToken ct)
    {
        if (content is null)
            return (null, null);

        // Only byte-array content (JSON, chunks) can be read without consuming the caller's stream.
        if (content is not ByteArrayContent)
            return (null, $"streamed body, not captured ({DescribeLength(content.Headers)})");

        if (!IsText(content.Headers.ContentType))
        {
            var bytes = await content.ReadAsByteArrayAsync(ct);
            return (null, $"binary body, {bytes.Length} bytes");
        }

        return (Truncate(RedactBody(await content.ReadAsStringAsync(ct))), null);
    }

    private async Task<(string? Body, string? Note)> ReadResponseBodyAsync(HttpContent? content, CancellationToken ct)
    {
        if (content is null)
            return (null, null);

        // Downloads are streamed to the caller; reading them here would buffer whole files.
        if (!IsStructuredText(content.Headers.ContentType))
            return (null, $"body not captured ({content.Headers.ContentType?.MediaType ?? "no content type"}, {DescribeLength(content.Headers)})");

        await content.LoadIntoBufferAsync(ct);
        return (Truncate(RedactBody(await content.ReadAsStringAsync(ct))), null);
    }

    private async Task WriteAsync(
        DateTimeOffset started,
        RecordedMessage? request,
        RecordedMessage response,
        HttpRequestMessage original,
        CancellationToken ct)
    {
        System.IO.Directory.CreateDirectory(_options.Directory);

        var sequence = Interlocked.Increment(ref _sequence);
        var name = $"{started:yyyyMMddTHHmmssfff}-{sequence:D4}-{original.Method.Method}-{Slug(original.RequestUri)}.json";
        var path = Path.Combine(_options.Directory, name);

        var record = new RecordedExchange(started, request, response);
        await using var stream = File.Create(path);
        await JsonSerializer.SerializeAsync(stream, record, JsonOptions, ct);
    }

    private Dictionary<string, string[]> Redact(IEnumerable<KeyValuePair<string, IEnumerable<string>>> headers)
    {
        var result = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        foreach (var (name, values) in headers)
            result[name] = _options.RedactedHeaders.Contains(name) ? ["[redacted]"] : values.ToArray();

        return result;
    }

    private static string RedactBody(string body) => FormDigestValue().Replace(body, "$1\"[redacted]\"");

    private string Truncate(string body)
        => body.Length <= _options.MaxBodyCharacters
            ? body
            : body[.._options.MaxBodyCharacters] + $"… [truncated, {body.Length} characters]";

    private static bool IsText(MediaTypeHeaderValue? contentType)
    {
        var mediaType = contentType?.MediaType;
        return mediaType is not null
               && (mediaType.StartsWith("text/", StringComparison.OrdinalIgnoreCase) || IsStructuredText(contentType));
    }

    private static bool IsStructuredText(MediaTypeHeaderValue? contentType)
    {
        var mediaType = contentType?.MediaType;
        return mediaType is not null
               && (mediaType.Contains("json", StringComparison.OrdinalIgnoreCase)
                   || mediaType.Contains("xml", StringComparison.OrdinalIgnoreCase));
    }

    private static string DescribeLength(HttpContentHeaders headers)
        => headers.ContentLength is { } length ? $"{length} bytes" : "length unknown";

    private static string Slug(Uri? uri)
    {
        var path = uri?.AbsolutePath ?? "request";
        var apiIndex = path.IndexOf("/_api/", StringComparison.OrdinalIgnoreCase);
        if (apiIndex >= 0)
            path = path[(apiIndex + 6)..];

        var slug = NonSlugCharacters().Replace(Uri.UnescapeDataString(path), "-").Trim('-');
        return slug.Length <= 60 ? slug : slug[..60];
    }

    [GeneratedRegex("(\"FormDigestValue\"\\s*:\\s*)\"[^\"]*\"")]
    private static partial Regex FormDigestValue();

    [GeneratedRegex("[^A-Za-z0-9]+")]
    private static partial Regex NonSlugCharacters();

    private sealed record RecordedExchange(DateTimeOffset StartedUtc, RecordedMessage? Request, RecordedMessage Response);

    private sealed record RecordedMessage(
        string? Method,
        string? Url,
        int? StatusCode,
        IReadOnlyDictionary<string, string[]> Headers,
        string? Body,
        string? BodyNote);
}
