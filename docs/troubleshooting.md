# Diagnostics and troubleshooting

## Check the connection first

Most integration problems with on-prem SharePoint are authentication or URL problems. Before debugging application code, ask SharePoint who it thinks you are:

```csharp
var site = provider.GetRequiredService<ISharePointSiteClient>();
var user = await site.GetCurrentUserAsync();   // i:0#.w|contoso\svc-sharepoint
var web = await site.GetWebInfoAsync();        // title, URL, LCID, "SharePoint Server Subscription Edition (16.0.0.18xxx)"
```

The sample CLI does the same from the command line: `sitewright-sample <siteUrl> whoami`.

## Health checks

```csharp
builder.Services.AddSharePointOnPrem(builder.Configuration.GetSection("SharePoint"), http => /* credentials */);
builder.Services.AddHealthChecks().AddSharePointOnPrem(tags: ["ready"]);

app.MapHealthChecks("/health/ready", new() { Predicate = r => r.Tags.Contains("ready") });
```

The check is **Healthy** when SharePoint answers and accepts the credentials. Its data contains `login`, `webUrl`, `serverVersion` and `product`. Rejected credentials, unreachable hosts, and timeouts each produce a distinct description.

## Correlation ids

Every `SharePointException` created from an HTTP response carries `CorrelationId`, the `SPRequestGuid` header. Give it to the farm administrator: `Get-SPLogEvent | ? Correlation -eq <guid>` or ULS Viewer shows the server-side error behind a vague REST message.

## Common errors

| Symptom | Cause | What to do |
| --- | --- | --- |
| `SharePointUnauthorizedException` (401) on every call | No credentials on the HTTP handler. | Configure `configureHttpClient` (see [auth.md](auth.md)). On Linux/macOS, install `gss-ntlmssp` / Kerberos libraries. |
| 403 *"The security validation for this page is invalid"* | Expired or foreign form digest (application pool recycle, digest from another site). | Handled automatically for replayable writes: the digest is refreshed and the write retried once. Streamed `UploadAsync` cannot be replayed, so retry the upload yourself. A 403 with any other SharePoint error (such as *Access denied*) is not retried. |
| 403 on writes only | The account can read but not contribute. | Check permissions with `GetFolderRoleAssignmentsAsync`, or test with `whoami`. |
| `SharePointNotFoundException` for a path you can see in the browser | Path does not belong to `SiteBaseUrl`'s web, or contains a typo in the library URL (`Shared Documents` vs. `Documents`). | Use the server-relative URL from the browser address bar, decoded. |
| 500 for a file or folder that does not exist | SharePoint can report "not found" as 500 with `System.IO.FileNotFoundException` in the error code. | Treated as "not found" where the operation is idempotent. Any other 500 is thrown as `SharePointException`. If you see a 500 that should have meant "not found", please send a recording (below). |
| Upload fails for large files | Single-request limit (web application maximum upload size) or `HttpTimeoutMinutes`. | Use `UploadChunkedAsync`; raise the timeout. |
| `SharePointTransientException` (429/503) | Throttling or farm under load. | Wait for `RetryAfter`, or add a resilience handler for GET requests. |
| Validation error about `%` | Paths must be passed decoded. | Pass `/sites/team/Shared Documents`, not `Shared%20Documents`. |

## Recording traffic

To capture what your farm actually returns, for a bug report or a test fixture, add the recorder to the SharePoint HTTP client:

```csharp
services.AddSharePointOnPrem(
    configureCore: o => o.SiteBaseUrl = "https://sharepoint.contoso.local/sites/team",
    configureHttpClient: http =>
    {
        http.ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler { Credentials = CredentialCache.DefaultCredentials });
        http.AddSharePointRecording("./recordings");
    });
```

Or set `SP_RECORD_DIR=./recordings` when running the sample CLI.

Each request/response pair goes to its own JSON file. The recorder:

- replaces `Authorization`, `Cookie`, `Set-Cookie`, `X-RequestDigest`, `WWW-Authenticate` and similar headers with `[redacted]`, and redacts `FormDigestValue` in bodies;
- never reads streamed upload bodies, and skips response bodies that are not JSON, XML or text (file downloads), noting only their size;
- truncates text bodies after 64 KiB;
- never changes the response your code sees, and swallows its own failures.

Recordings **still contain site URLs, file and folder names, user logins, display names and e-mail addresses**. Review and edit them before you share them. Leave the recorder off in production.
