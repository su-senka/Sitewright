using System.Net;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace Sitewright.Core;

/// <summary>Settings for <see cref="SharePointRecordingScrubber"/>.</summary>
public sealed class SharePointRecordingScrubOptions
{
    /// <summary>
    /// Extra text to replace, such as an organisation, site or library name: key is the original, value the placeholder.
    /// Matched case-insensitively, longest first.
    /// </summary>
    public IDictionary<string, string> Replacements { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Host names that are never replaced. Defaults cover XML and OData schema hosts.</summary>
    public ISet<string> KeptHosts { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
    {
        "schemas.microsoft.com",
        "schemas.xmlsoap.org",
        "schemas.openxmlformats.org",
        "www.w3.org",
        "sharepoint.contoso.local"
    };
}

/// <summary>
/// Replaces host names, logins, e-mail addresses, user display names and IP addresses in recordings written by
/// <see cref="SharePointRecordingHandler"/> with stable placeholders (<c>sharepoint.contoso.local</c>,
/// <c>i:0#.w|CONTOSO\user1</c>, <c>user1@contoso.com</c>, <c>User 1</c>), so they can be shared or committed as test fixtures.
/// </summary>
/// <remarks>
/// One instance keeps its mapping, so the same person gets the same placeholder in every file it scrubs.
/// It does not know file, folder, list or field names, or metadata values: review the output, and pass anything else
/// that identifies your organisation in <see cref="SharePointRecordingScrubOptions.Replacements"/>.
/// </remarks>
public sealed partial class SharePointRecordingScrubber
{
    private static readonly JsonSerializerOptions Indented = new() { WriteIndented = true, Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    private static readonly JsonSerializerOptions Compact = new() { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };

    private readonly SharePointRecordingScrubOptions _options;
    private readonly Dictionary<string, string> _hosts = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _domains = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _windowsLogins = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _otherLogins = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _emails = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _sids = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string> _displayNames = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _ips = new(StringComparer.Ordinal);
    private int _users;

    /// <param name="options">Optional settings.</param>
    public SharePointRecordingScrubber(SharePointRecordingScrubOptions? options = null)
        => _options = options ?? new SharePointRecordingScrubOptions();

    /// <summary>Number of distinct values replaced so far, across all files this instance has scrubbed.</summary>
    public int ReplacedValueCount
        => _hosts.Count + _domains.Count + _windowsLogins.Count + _otherLogins.Count + _emails.Count + _sids.Count
           + _displayNames.Count + _ips.Count + _options.Replacements.Count;

    /// <summary>Scrubs one recording. The result is the same JSON with sensitive values replaced.</summary>
    /// <exception cref="JsonException">The input is not JSON.</exception>
    public string Scrub(string recordingJson)
    {
        ArgumentNullException.ThrowIfNull(recordingJson);
        var root = Parse(recordingJson);
        Collect(root);
        return Replace(root).ToJsonString(Indented);
    }

    /// <summary>
    /// Scrubs every <c>*.json</c> recording in <paramref name="sourceDirectory"/> and writes the results, with the same
    /// file names, to <paramref name="targetDirectory"/>. All files are read first, so a value found in one file is also
    /// replaced in the others. The source files are not changed.
    /// </summary>
    /// <returns>The number of files written.</returns>
    public async Task<int> ScrubDirectoryAsync(string sourceDirectory, string targetDirectory, CancellationToken ct = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sourceDirectory);
        ArgumentException.ThrowIfNullOrWhiteSpace(targetDirectory);

        if (Path.GetFullPath(sourceDirectory).TrimEnd(Path.DirectorySeparatorChar)
            .Equals(Path.GetFullPath(targetDirectory).TrimEnd(Path.DirectorySeparatorChar), StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Write scrubbed recordings to a different directory, so the originals can be checked against them.", nameof(targetDirectory));

        var files = new List<(string Name, JsonNode Root)>();
        foreach (var path in Directory.EnumerateFiles(sourceDirectory, "*.json").Order(StringComparer.Ordinal))
        {
            var root = Parse(await File.ReadAllTextAsync(path, ct));
            Collect(root);
            files.Add((Path.GetFileName(path), root));
        }

        Directory.CreateDirectory(targetDirectory);
        foreach (var (name, root) in files)
            await File.WriteAllTextAsync(Path.Combine(targetDirectory, ScrubText(name)), Replace(root).ToJsonString(Indented), ct);

        return files.Count;
    }

    private static JsonNode Parse(string json)
        => JsonNode.Parse(json) ?? throw new JsonException("The recording is empty.");

    // ---- Collecting -------------------------------------------------------------------------------------------------

    private void Collect(JsonNode root)
    {
        foreach (var text in Strings(root))
        {
            // Request and response bodies are JSON (or XML) inside a string.
            if (TryParseJson(text) is { } body)
            {
                CollectUsers(body);
                foreach (var nested in Strings(body))
                    CollectFromText(Unescape(nested));
            }
            else
            {
                CollectFromText(Unescape(text));
            }
        }
    }

    private void CollectFromText(string text)
    {
        foreach (Match match in UrlHost().Matches(text))
        {
            var host = match.Groups["host"].Value;
            if (!_options.KeptHosts.Contains(host) && !_hosts.ContainsKey(host))
                _hosts[host] = _hosts.Count == 0 ? "sharepoint.contoso.local" : $"sharepoint{_hosts.Count + 1}.contoso.local";
        }

        foreach (Match match in Claim().Matches(text))
            CollectIdentity(match.Groups["id"].Value);

        foreach (Match match in Email().Matches(text))
            MapEmail(match.Value);

        foreach (Match match in Ipv4().Matches(text))
        {
            if (IPAddress.TryParse(match.Value, out var ip) && !IPAddress.IsLoopback(ip) && !LooksLikeVersion(text, match)
                && !_ips.ContainsKey(match.Value))
                _ips[match.Value] = $"192.0.2.{_ips.Count % 254 + 1}";
        }
    }

    private void CollectIdentity(string id)
    {
        var backslash = id.IndexOf('\\');
        if (backslash > 0)
        {
            MapWindowsLogin(id[..backslash], id[(backslash + 1)..]);
        }
        else if (id.Contains('@'))
        {
            MapEmail(id);
        }
        else if (SidPattern().IsMatch(id))
        {
            if (!_sids.ContainsKey(id))
                _sids[id] = $"s-1-5-21-1000000000-1000000000-1000000000-{1000 + _sids.Count + 1}";
        }
        else if (!_otherLogins.ContainsKey(id) && !IsWellKnownAccount(id))
        {
            _otherLogins[id] = $"user{++_users}";
        }
    }

    /// <summary>Objects that describe a person (they have a <c>LoginName</c>): remember their display name.</summary>
    private void CollectUsers(JsonNode node)
    {
        switch (node)
        {
            case JsonObject obj:
                if (obj["LoginName"] is JsonValue login && login.TryGetValue<string>(out var loginName)
                    && !IsWellKnownAccount(loginName)
                    && obj["Title"] is JsonValue title && title.TryGetValue<string>(out var displayName)
                    && LooksLikePerson(obj, loginName)
                    && displayName.Length > 0 && !_displayNames.ContainsKey(displayName))
                {
                    _displayNames[displayName] = $"User {_displayNames.Count + 1}";
                }

                foreach (var (_, child) in obj)
                    if (child is not null)
                        CollectUsers(child);
                break;

            case JsonArray array:
                foreach (var child in array)
                    if (child is not null)
                        CollectUsers(child);
                break;
        }
    }

    private static bool LooksLikePerson(JsonObject obj, string loginName)
    {
        // PrincipalType 1 = user, 4 = security group. SharePoint groups (8) keep their titles.
        if (obj["PrincipalType"] is JsonValue type && type.TryGetValue<int>(out var principalType))
            return principalType is 1 or 4;

        return loginName.Contains('|') || loginName.Contains('\\');
    }

    private void MapWindowsLogin(string domain, string user)
    {
        if (!_domains.ContainsKey(domain))
            _domains[domain] = _domains.Count == 0 ? "CONTOSO" : $"DOMAIN{_domains.Count + 1}";

        var key = $"{domain}\\{user}";
        if (_windowsLogins.ContainsKey(key) || IsWellKnownAccount(key))
            return;

        _windowsLogins[key] = $"{_domains[domain]}\\user{++_users}";
    }

    private static bool LooksLikeVersion(string text, Match match)
    {
        // 16.0.0.0 in "Version=16.0.0.0", or a SharePoint build such as 16.0.0.5000.
        var before = text[..match.Index];
        return match.Value.StartsWith("15.0.", StringComparison.Ordinal)
               || match.Value.StartsWith("16.0.", StringComparison.Ordinal)
               || before.EndsWith("Version=", StringComparison.OrdinalIgnoreCase)
               || before.EndsWith("v", StringComparison.OrdinalIgnoreCase);
    }

    private void MapEmail(string email)
    {
        if (email.EndsWith("@contoso.com", StringComparison.OrdinalIgnoreCase) || email.EndsWith("@sharepoint", StringComparison.OrdinalIgnoreCase))
            return;

        if (!_emails.ContainsKey(email))
            _emails[email] = $"user{++_users}@contoso.com";
    }

    private static bool IsWellKnownAccount(string login)
        => login.EndsWith("SHAREPOINT\\system", StringComparison.OrdinalIgnoreCase)
           || login.EndsWith("NT AUTHORITY\\authenticated users", StringComparison.OrdinalIgnoreCase)
           || login.Contains("spo-grid-all-users", StringComparison.OrdinalIgnoreCase)
           || login.Equals("app@sharepoint", StringComparison.OrdinalIgnoreCase)
           || login.Equals("true", StringComparison.OrdinalIgnoreCase)
           || login.Equals("windows", StringComparison.OrdinalIgnoreCase);

    // ---- Replacing --------------------------------------------------------------------------------------------------

    private JsonNode Replace(JsonNode node)
    {
        switch (node)
        {
            case JsonObject obj:
                foreach (var key in obj.Select(p => p.Key).ToList())
                {
                    if (obj[key] is { } child && Replace(child) is var replaced && !ReferenceEquals(replaced, child))
                        obj[key] = replaced;
                }
                return obj;

            case JsonArray array:
                for (var i = 0; i < array.Count; i++)
                {
                    if (array[i] is { } child && Replace(child) is var replaced && !ReferenceEquals(replaced, child))
                        array[i] = replaced;
                }
                return array;

            case JsonValue value when value.TryGetValue<string>(out var text):
                if (TryParseJson(text) is { } body)
                    return JsonValue.Create(Replace(body).ToJsonString(Compact));
                return JsonValue.Create(ScrubText(Unescape(text)));

            default:
                return node;
        }
    }

    private string ScrubText(string text)
    {
        if (text.Length == 0)
            return text;

        // Distinctive values: plain replacement, longest first, so "CONTOSO\jdoe" goes before "jdoe".
        var plain = _windowsLogins
            .Concat(_emails)
            .Concat(_sids)
            .Concat(_otherLogins.Select(p => new KeyValuePair<string, string>("|" + p.Key, "|" + p.Value)))
            .Concat(_options.Replacements)
            .OrderByDescending(p => p.Key.Length);

        foreach (var (original, placeholder) in plain)
            text = text.Replace(original, placeholder, StringComparison.OrdinalIgnoreCase);

        // Host names and IPs only as whole tokens: an intranet host "sp" must not turn "SP.User" into something else.
        foreach (var (original, placeholder) in _hosts.Concat(_ips).OrderByDescending(p => p.Key.Length))
            text = Regex.Replace(text, $@"(?<![A-Za-z0-9.-]){Regex.Escape(original)}(?![A-Za-z0-9.-])", placeholder.Replace("$", "$$"),
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        // Display names as whole words.
        foreach (var (original, placeholder) in _displayNames.OrderByDescending(p => p.Key.Length))
            text = Regex.Replace(text, $@"(?<!\p{{L}}){Regex.Escape(original)}(?!\p{{L}})", placeholder.Replace("$", "$$"),
                RegexOptions.CultureInvariant);

        // Remaining DOMAIN\ prefixes, e.g. a login the server reported without the claims prefix.
        foreach (var (original, placeholder) in _domains)
            text = text.Replace(original + "\\", placeholder + "\\", StringComparison.OrdinalIgnoreCase);

        return text;
    }

    /// <summary>Recorded URLs keep percent-encoding (<c>%5C</c>, <c>%7C</c>); decode them so logins in query strings are found.</summary>
    private static string Unescape(string text)
    {
        if (!text.StartsWith("http", StringComparison.OrdinalIgnoreCase) || !text.Contains('%'))
            return text;

        try
        {
            return Uri.UnescapeDataString(text);
        }
        catch (UriFormatException)
        {
            return text;
        }
    }

    // ---- Helpers ----------------------------------------------------------------------------------------------------

    private static IEnumerable<string> Strings(JsonNode node)
    {
        switch (node)
        {
            case JsonObject obj:
                foreach (var (_, child) in obj)
                    if (child is not null)
                        foreach (var s in Strings(child))
                            yield return s;
                break;
            case JsonArray array:
                foreach (var child in array)
                    if (child is not null)
                        foreach (var s in Strings(child))
                            yield return s;
                break;
            case JsonValue value when value.TryGetValue<string>(out var text):
                yield return text;
                break;
        }
    }

    private static JsonNode? TryParseJson(string text)
    {
        var trimmed = text.AsSpan().TrimStart();
        if (trimmed.Length == 0 || (trimmed[0] != '{' && trimmed[0] != '['))
            return null;

        try
        {
            return JsonNode.Parse(text);
        }
        catch (JsonException)
        {
            return null;
        }
    }

    [GeneratedRegex(@"https?://(?<host>[A-Za-z0-9.-]+)", RegexOptions.CultureInvariant)]
    private static partial Regex UrlHost();

    // i:0#.w|contoso\jdoe, i:0#.f|membership|jdoe, i:05.t|adfs|jdoe@contoso.com, c:0+.w|s-1-5-21-...
    [GeneratedRegex(@"(?<![A-Za-z0-9])[ic]:0[^|\s""]{0,6}\|(?:[A-Za-z0-9 _.-]+\|)?(?<id>[^\s""'|,;<>()\[\]{}&?=]+)", RegexOptions.CultureInvariant)]
    private static partial Regex Claim();

    [GeneratedRegex(@"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+", RegexOptions.CultureInvariant)]
    private static partial Regex Email();

    [GeneratedRegex(@"(?<![\d.])(?:\d{1,3}\.){3}\d{1,3}(?![\d.])", RegexOptions.CultureInvariant)]
    private static partial Regex Ipv4();

    [GeneratedRegex(@"^s-1-5-[0-9-]+$", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase)]
    private static partial Regex SidPattern();
}
