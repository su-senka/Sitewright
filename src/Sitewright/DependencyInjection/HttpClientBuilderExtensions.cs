using Microsoft.Extensions.DependencyInjection;
using Sitewright.Core;

namespace Sitewright.DependencyInjection;

/// <summary>Opt-in additions to the SharePoint HTTP client pipeline.</summary>
public static class HttpClientBuilderExtensions
{
    /// <summary>
    /// Records every SharePoint request and response to JSON files in <paramref name="directory"/>, with credentials,
    /// cookies and form digests redacted. Meant for capturing real server behaviour to build test fixtures or to attach to
    /// a bug report; leave it off in production.
    /// </summary>
    /// <remarks>
    /// Add it last inside <c>configureHttpClient</c> so it sees the request as it goes on the wire. Recordings still contain
    /// URLs, file names, logins and e-mail addresses: review them before sharing.
    /// </remarks>
    /// <param name="builder">The SharePoint HTTP client builder passed to <c>configureHttpClient</c>.</param>
    /// <param name="directory">Where to write the recordings. Created when missing.</param>
    /// <param name="configure">Optional further settings, e.g. extra headers to redact.</param>
    public static IHttpClientBuilder AddSharePointRecording(
        this IHttpClientBuilder builder,
        string directory,
        Action<SharePointRecordingOptions>? configure = null)
    {
        ArgumentNullException.ThrowIfNull(builder);
        ArgumentException.ThrowIfNullOrWhiteSpace(directory);

        var options = new SharePointRecordingOptions { Directory = directory };
        configure?.Invoke(options);

        return builder.AddHttpMessageHandler(() => new SharePointRecordingHandler(options));
    }
}
