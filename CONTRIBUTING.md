# Contributing

Thanks for helping. The most useful contribution right now is **evidence from a real farm**. Every server response in the tests is written by hand from Microsoft's documentation, so a recording from SharePoint Server Subscription Edition can confirm or correct the library's assumptions.

## Reporting a bug

Open an issue with the bug report template. It asks for:
- the SharePoint Server build (`dotnet run --project samples/Sitewright.Sample -- <siteUrl> whoami`),
- the exception, including `StatusCode` and `CorrelationId`,
- if you can, a recording of the failing call (set `SP_RECORD_DIR`, see the README).

The best report is a recorded `smoke` run:

```bash
SP_RECORD_DIR=./recordings dotnet run --project samples/Sitewright.Sample -- <siteUrl> smoke "/sites/team/Shared Documents"
dotnet run --project samples/Sitewright.Sample -- scrub ./recordings ./recordings-scrubbed --replace "YourOrg=Contoso"
```

**Scrub recordings before you attach them, then read them.** The recorder redacts credentials, cookies and form digests. `scrub` also replaces host names, logins, e-mail addresses, user display names and IPs. Neither touches file, folder or list names or metadata values. Don't attach anything that contains your organisation's data.

## Pull requests

1. Open an issue first for anything bigger than a small fix, so we can agree on the shape.
2. Build and test: `dotnet test Sitewright.slnx`. The build must stay free of warnings.
3. Add a test for the change. Tests use a mocked `HttpMessageHandler` and pin the exact request the library sends.
4. Mark any server behaviour you haven't seen on a real farm as unconfirmed, in the code comment and in the PR description.
5. Add a line to `CHANGELOG.md` under the unreleased version.

Things that are out of scope: SharePoint Online, SAML or OIDC token acquisition, and versions older than Subscription Edition beyond small, safe fixes.

## Sign your commits off (DCO)

By contributing you certify the [Developer Certificate of Origin](https://developercertificate.org/): you wrote the change, or have the right to submit it under the project's MIT licence. Add a `Signed-off-by` line to each commit:

```bash
git commit -s -m "Fix ..."
```

Don't submit code you wrote for an employer unless the employer allows it.
