# Sitewright

A typed .NET client for the **SharePoint Server Subscription Edition (on-premises) REST API**: files, folders, metadata, versions, site groups, users and item-level permissions.

> **Preview.** Every server response in the tests is written by hand from Microsoft's documentation. Nothing has been checked against a live farm yet. Read [Help confirm it against a real farm](#help-confirm-it-against-a-real-farm) before you rely on it.
>
> Sitewright is an independent project. It is not affiliated with or endorsed by Microsoft. SharePoint is a trademark of Microsoft Corporation.

The SharePoint SDKs Microsoft maintains today (PnP Core, Microsoft Graph) target SharePoint Online, and Microsoft's on-premises CSOM runs only on .NET Framework. Sitewright targets on-premises farms from modern .NET. It wraps the `_api/web` REST endpoints behind small, testable interfaces that integrate with `IHttpClientFactory` and dependency injection.

## Why this exists

Calling the on-prem REST API directly looks easy until you hit its quirks:

- Every write needs a **form digest**. The digest silently expires when the application pool recycles, and writes then fail with *"The security validation for this page is invalid"*.
- Names inside `GetFileByServerRelativeUrl('...')` are OData literals, so a file called `O'Brien.docx` breaks the request unless the quote is doubled **before** URL encoding.
- SharePoint stores users as claims (`i:0#.w|contoso\jdoe`) while people type `CONTOSO\JDoe`, so naive membership comparisons add and remove the wrong people.
- A missing file or folder can come back as **HTTP 500** instead of 404, and so can a real server failure. Treating every 500 as "not found" turns outages into silent no-ops.
- Large files need the `StartUpload` / `ContinueUpload` / `FinishUpload` session API, and Windows authentication has to be configured on the right `HttpClient` handler.

This library handles all of these behind a typed API. Contract tests pin the exact REST requests it sends.

## Features

- **Files**: upload (single request or chunked, with progress), streaming download, exists, delete to the recycle bin, copy, move, rename, web URL
- **Metadata**: read and update list item fields, typed value helpers
- **Versioning**: check out, check in (minor/major/overwrite), undo check-out, version history
- **Folders**: ensure a path (creates missing parents), exists, create, delete to the recycle bin, list files and subfolders
- **Security**: site groups, users, membership sync with a dry-run plan, break/reset inheritance, role assignments on folders and files
- **Diagnostics**: current user, web info, server product and build, ASP.NET Core health check
- **Reliability**: typed exceptions with `SPRequestGuid` correlation ids, `RetryAfter` exposed on throttling errors, automatic form digest refresh

## How it compares with SharePoint in the cloud

Sitewright has its own typed API. It does not imitate Microsoft Graph. Under the hood it calls the same `_api` REST endpoints that SharePoint Online also has, so code and knowledge carry over to SharePoint Online REST far better than to Graph.

| Operation | SharePoint Online REST | Microsoft Graph |
| --- | --- | --- |
| Upload, download, exists | Close: same endpoints | Partial: different `driveItem` shape |
| Chunked upload | Close: same `StartUpload` / `ContinueUpload` / `FinishUpload` | Partial: Graph upload sessions differ |
| Delete to the recycle bin | Close: same `recycle()` | Close: Graph deletes also go to the recycle bin |
| Copy, move, rename | Close: same `copyto` / `moveto` | Partial: async copy, PATCH to move |
| Metadata, check-in/out, versions | Close | Partial |
| Folders: ensure, create, list | Close | Partial |
| Break or reset inheritance, role assignments | Close | None |
| Site groups, members, ensure user | Close, but login claims differ (`i:0#.w|` on-prem, `i:0#.f|membership|` online) | None |
| Group membership sync with a dry run | Sitewright only | Sitewright only |
| Form digests | Handled for you; SharePoint Online with OAuth doesn't need them | Not applicable |

## Packages

| Package | Contents |
| --- | --- |
| `Sitewright` | The clients, options, error types and `AddSharePointOnPrem(...)` for dependency injection. **Install this one.** |
| `Sitewright.HealthChecks` | `AddHealthChecks().AddSharePointOnPrem()`: checks connectivity and credentials |

```bash
dotnet add package Sitewright
```

## Requirements

- .NET 10
- **SharePoint Server Subscription Edition**, including Microsoft 365 Local. That is the only on-premises version Microsoft still supports: SharePoint Server 2016 and 2019 reached end of support on 14 July 2026. The REST calls used here also exist on 2016 and 2019, and most exist on 2013 SP1. Those versions are not tested, and bugs that only affect them won't be prioritized.
- An account with at least Read access to the site, on a web application zone that uses Windows authentication. See [Authentication](https://github.com/su-senka/Sitewright/blob/master/docs/auth.md) for Linux containers, proxies and what isn't supported.

## Quick start

Start with a read-only call. If it prints your login and the server version, authentication works.

```csharp
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Sitewright.Abstractions;
using Sitewright.DependencyInjection;

var services = new ServiceCollection();

services.AddSharePointOnPrem(
    configureCore: o => o.SiteBaseUrl = "https://sharepoint.contoso.local/sites/team",
    configureIdentity: o => o.Domain = "CONTOSO",
    // On-prem SharePoint usually needs Windows authentication (NTLM/Kerberos).
    configureHttpClient: http => http.ConfigurePrimaryHttpMessageHandler(
        () => new HttpClientHandler { Credentials = CredentialCache.DefaultCredentials }));

using var provider = services.BuildServiceProvider();

var site = provider.GetRequiredService<ISharePointSiteClient>();
var me = await site.GetCurrentUserAsync();
var web = await site.GetWebInfoAsync();
Console.WriteLine($"{me.LoginName} on {web.Title} ({web.ProductName})");
```

Then write something:

```csharp
var folders = provider.GetRequiredService<ISharePointFolderClient>();
var files = provider.GetRequiredService<ISharePointFileClient>();

await folders.EnsureFolderPathAsync("/sites/team/Shared Documents/Reports/2026");

await using var stream = File.OpenRead("report.pdf");
var stored = await files.UploadAsync(new UploadFileRequest(
    "/sites/team/Shared Documents/Reports/2026", "report.pdf", stream, "application/pdf"));

foreach (var file in await folders.GetFilesAsync("/sites/team/Shared Documents/Reports/2026"))
    Console.WriteLine($"{file.Name} ({file.Length} bytes)");
```

If a call fails, see [Diagnostics and troubleshooting](https://github.com/su-senka/Sitewright/blob/master/docs/troubleshooting.md).

### Configuration binding

```json
{
  "SharePoint": {
    "SiteBaseUrl": "https://sharepoint.contoso.local/sites/team",
    "HttpTimeoutMinutes": 10,
    "Identity": { "Domain": "CONTOSO" },
    "StorageScope": { "BaseFolderServerRelativeUrl": "/sites/team/Shared Documents" }
  }
}
```

```csharp
builder.Services.AddSharePointOnPrem(builder.Configuration.GetSection("SharePoint"));
```

## Conventions

- **Paths are server-relative and decoded**: `/sites/team/Shared Documents/a b.docx`, not `Shared%20Documents`. The library encodes them. `.` and `..` segments are rejected.
- **Errors are typed**: `SharePointNotFoundException`, `SharePointUnauthorizedException`, `SharePointConflictException`, `SharePointTransientException` (429/502/503/504), `SharePointValidationException`. All derive from `SharePointException`, which carries `StatusCode`, `RequestUrl`, and `CorrelationId` (the `SPRequestGuid` to look up in the ULS logs).
- **Idempotent where it makes sense**: `EnsureFolderPathAsync`, `EnsureGroupAsync`, folder `DeleteAsync`, `DeleteGroupAsync`, and membership add/remove tolerate "already exists" or "already gone". A 500 only counts as "already gone" when its body says the file or folder was not found.
- **Deletes are recoverable**: file and folder `DeleteAsync` move items to the site recycle bin and return its item id.
- **No side effects you didn't ask for**: granting a role never creates a group, and breaking inheritance leaves children's unique permissions alone unless you pass `clearSubscopes: true`.
- **Form digests** for write requests are fetched and cached automatically.

## Documentation

- [Authentication and HTTP pipeline](https://github.com/su-senka/Sitewright/blob/master/docs/auth.md)
- [Files and folders](https://github.com/su-senka/Sitewright/blob/master/docs/files.md)
- [Security: groups, users, permissions](https://github.com/su-senka/Sitewright/blob/master/docs/security.md)
- [Diagnostics and troubleshooting](https://github.com/su-senka/Sitewright/blob/master/docs/troubleshooting.md)
- [Safe automation: dry runs, recycle-first deletes, what is safe to retry](https://github.com/su-senka/Sitewright/blob/master/docs/safe-automation.md)
- [Changelog](https://github.com/su-senka/Sitewright/blob/master/CHANGELOG.md)
- [Security policy](https://github.com/su-senka/Sitewright/blob/master/SECURITY.md) and [contributing](https://github.com/su-senka/Sitewright/blob/master/CONTRIBUTING.md)

## Known limitations

- File and folder names containing `%` or `#` are not supported (the library uses the `*ByServerRelativeUrl` endpoints).
- `UploadAsync` sends the file in one request. Use `UploadChunkedAsync` for large files.
- No built-in retries. Add a resilience handler through `configureHttpClient` if you need them (see [docs/auth.md](https://github.com/su-senka/Sitewright/blob/master/docs/auth.md)). Only retry idempotent requests: a retried upload or role binding can run twice.
- No permanent delete, list item queries, search, or `$batch` yet.

## Help confirm it against a real farm

The sample CLI is a quick smoke test. It authenticates as the current Windows user, or with `SP_USERNAME` / `SP_PASSWORD` / `SP_DOMAIN`:

```bash
dotnet run --project samples/Sitewright.Sample -- https://sharepoint.contoso.local/sites/team whoami
# User:    i:0#.w|contoso\jdoe (John Doe)
# Web:     Team <https://sharepoint.contoso.local/sites/team>
# Server:  SharePoint Server Subscription Edition 26H2 (16.0.0.20326)

dotnet run --project samples/Sitewright.Sample -- <siteUrl> ls "/sites/team/Shared Documents"
dotnet run --project samples/Sitewright.Sample -- <siteUrl> upload ./big.iso "/sites/team/Shared Documents"
```

Commands: `whoami`, `health`, `ls`, `upload`, `download`, `versions`, `smoke`, `scrub`.

`smoke "<library>"` runs every client call against a scratch folder and a scratch site group, then deletes both (see [Smoke test](https://github.com/su-senka/Sitewright/blob/master/docs/troubleshooting.md#smoke-test)). It's the most useful thing you can run for this project.

Set `SP_RECORD_DIR=./recordings` to write every request and response to JSON files, with credentials, cookies and form digests redacted. These recordings are how the library gets checked against real servers: attaching them to an issue helps more than anything else. **Recordings still contain host names, URLs, file names, logins and display names.** Run `scrub` on them before you share them, then read the result: it replaces host names, logins, e-mails, user display names and IPs, but not file, folder or list names (see [Scrubbing recordings](https://github.com/su-senka/Sitewright/blob/master/docs/troubleshooting.md#scrubbing-recordings)). Don't share recordings that contain your organisation's data.

## Building from source

```bash
dotnet test Sitewright.slnx
dotnet pack Sitewright.slnx -c Release -o artifacts
```

## License

[MIT](https://github.com/su-senka/Sitewright/blob/master/LICENSE)
