using System.Text.Json;

namespace Sitewright.Core;

/// <summary>
/// The <c>code</c> and <c>message</c> of a SharePoint REST error body, in either the JSON light (<c>odata.error</c>) or
/// verbose (<c>error</c>) form. SharePoint puts the server exception into <c>code</c>, e.g.
/// <c>-2147024894, System.IO.FileNotFoundException</c>.
/// </summary>
internal sealed record SharePointErrorBody(string Code, string Message)
{
    // HRESULTs for ERROR_FILE_NOT_FOUND (0x80070002) and ERROR_PATH_NOT_FOUND (0x80070003), as SharePoint prints them.
    private static readonly string[] NotFoundMarkers =
    [
        "System.IO.FileNotFoundException",
        "System.IO.DirectoryNotFoundException",
        "-2147024894",
        "-2147024893"
    ];

    // The error SharePoint returns for a rejected form digest. The message is localized, so the code is checked first.
    private const string SecurityValidationCode = "-2130575251";

    /// <summary>
    /// Whether the server reported a missing file or folder. SharePoint Server sometimes answers HTTP 500 instead of 404 for
    /// these; only a 500 that carries one of these markers is treated as "not found", so real server errors still surface.
    /// </summary>
    public bool IsFileNotFound => NotFoundMarkers.Any(marker => Code.Contains(marker, StringComparison.OrdinalIgnoreCase));

    /// <summary>Whether SharePoint rejected the request's form digest ("The security validation for this page is invalid").</summary>
    public bool IsSecurityValidationFailure =>
        Code.StartsWith(SecurityValidationCode, StringComparison.Ordinal)
        || Message.Contains("security validation", StringComparison.OrdinalIgnoreCase);

    /// <summary>Reads the error body, or returns <see langword="null"/> when the response has no SharePoint error JSON.</summary>
    public static async Task<SharePointErrorBody?> ReadAsync(HttpResponseMessage response, CancellationToken ct = default)
    {
        ArgumentNullException.ThrowIfNull(response);

        if (response.Content is null)
            return null;

        string payload;
        try
        {
            // Buffers the content, so the error factory can read it again afterwards.
            payload = await response.Content.ReadAsStringAsync(ct);
        }
        catch (InvalidOperationException)
        {
            return null;
        }

        if (string.IsNullOrWhiteSpace(payload))
            return null;

        try
        {
            using var document = JsonDocument.Parse(payload);
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object)
                return null;

            if (!(root.TryGetProperty("odata.error", out var error) || root.TryGetProperty("error", out error))
                || error.ValueKind != JsonValueKind.Object)
            {
                return null;
            }

            var code = error.TryGetProperty("code", out var codeElement) && codeElement.ValueKind == JsonValueKind.String
                ? codeElement.GetString() ?? string.Empty
                : string.Empty;

            var message = string.Empty;
            if (error.TryGetProperty("message", out var messageElement))
            {
                message = messageElement.ValueKind switch
                {
                    JsonValueKind.String => messageElement.GetString() ?? string.Empty,
                    JsonValueKind.Object when messageElement.TryGetProperty("value", out var value) && value.ValueKind == JsonValueKind.String
                        => value.GetString() ?? string.Empty,
                    _ => string.Empty
                };
            }

            return new SharePointErrorBody(code, message);
        }
        catch (JsonException)
        {
            return null;
        }
    }

    /// <summary>
    /// True for 404, and for 500 when the body says the file or folder does not exist. Use for idempotent operations
    /// that should treat "already gone" as success.
    /// </summary>
    public static async Task<bool> IsNotFoundAsync(HttpResponseMessage response, CancellationToken ct = default)
    {
        if (response.StatusCode == System.Net.HttpStatusCode.NotFound)
            return true;

        if (response.StatusCode != System.Net.HttpStatusCode.InternalServerError)
            return false;

        var error = await ReadAsync(response, ct);
        return error?.IsFileNotFound == true;
    }
}
