# Changelog

All notable changes to this project are documented here. The project follows [Semantic Versioning](https://semver.org/). While the version is `0.x`, minor versions may contain breaking changes.

## 0.1.0 (unreleased)

First public release, as a preview. The server responses in the tests are written by hand from Microsoft's documentation; nothing has been checked against a live farm yet.

### Files and folders
- `ISharePointFileClient`: upload (one request, or chunked with progress and non-seekable stream support), streaming download, exists, delete to the recycle bin (returns the recycle bin item id), copy, move, rename, web URL.
- Metadata: read and update list item fields, with typed value helpers.
- Versioning: `CheckOutAsync`, `CheckInAsync`, `UndoCheckOutAsync`, `GetVersionsAsync`.
- `ISharePointFolderClient`: ensure a path (creates missing parents), exists, create, delete to the recycle bin, list files and subfolders.
- A chunked upload over an existing file keeps the original content until the upload finishes. With `Overwrite` false it refuses to start when the file exists.

### Security
- `ISharePointSecurityClient`: site groups, users, adding and removing members, break and reset inheritance, role assignments on folders and files.
- `SyncGroupMembershipAsync` matches members by user id. `PlanGroupMembershipSyncAsync` returns the same plan (`ToAdd`, `ToRemove`, `Unchanged`) without changing the group.
- `BreakInheritanceAsync` takes `clearSubscopes`, default `false`, so children keep their unique permissions.
- Granting a role never creates a missing group; it throws `SharePointNotFoundException`.
- Login normalization through `ILoginNameNormalizer` (`jdoe`, `CONTOSO\jdoe` → `i:0#.w|CONTOSO\jdoe`).

### Site, diagnostics, hosting
- `ISharePointSiteClient`: current user and web information, including the server build, product name and Subscription Edition feature update (`SharePointWebInfo.FeatureUpdate`, `SharePointProductVersion.GetFeatureUpdate`).
- `AddSharePointOnPrem(...)` for dependency injection, with an `IConfiguration` overload and a `configureHttpClient` callback. All clients share one named `HttpClient` (`ServiceCollectionExtensions.HttpClientName`).
- `Sitewright.HealthChecks`: `AddHealthChecks().AddSharePointOnPrem()`.
- `IHttpClientBuilder.AddSharePointRecording(directory)`: opt-in recording of requests and responses to JSON files, with credentials, cookies and form digests redacted.
- `SharePointRecordingScrubber`: replaces host names, logins, e-mail addresses, user display names and IP addresses in recordings with stable placeholders, so they can be shared or used as test fixtures.
- Sample CLI (`samples/Sitewright.Sample`): `whoami`, `health`, `ls`, `upload`, `download`, `versions`, plus `smoke` (runs every client call against a scratch folder and group, then cleans up) and `scrub`.

### Behaviour
- Form digests are fetched, cached and refreshed. A write rejected because the digest went stale is retried once.
- Typed exceptions (`SharePointNotFoundException`, `SharePointUnauthorizedException`, `SharePointConflictException`, `SharePointTransientException`, `SharePointValidationException`) carry `StatusCode`, `RequestUrl` and the `SPRequestGuid` correlation id. `SharePointTransientException.RetryAfter` exposes throttling hints. The library does not retry by itself.
- A 500 counts as "not found" only when its error body says the file or folder doesn't exist.
- Names containing apostrophes are escaped correctly.
- Supported server: SharePoint Server Subscription Edition. 2016 and 2019 are out of Microsoft support since 14 July 2026 and are not tested.
