# Security policy

Sitewright handles credentials and changes permissions on SharePoint sites, so security bugs matter more than usual here.

## Reporting a vulnerability

Please **don't open a public issue**. Report it privately through [GitHub's private vulnerability reporting](https://github.com/su-senka/Sitewright/security/advisories/new) instead.

Include what you can:
- the version of Sitewright and of .NET,
- the SharePoint Server build (`sitewright-sample <siteUrl> whoami` prints it),
- what an attacker or a mistaken caller can make happen, and the steps to reproduce it.

Never include real credentials, host names or data from your organisation. Use placeholders.

This is a spare-time project with one maintainer. You should get a first answer within 7 days. Fixes go into the latest release only.

## Supported versions

| Version | Supported |
| --- | --- |
| Latest 0.x release | Yes |
| Anything older | No |

## Scope

In scope: anything in this repository that leaks credentials, form digests or cookies (including through the recording handler), sends requests to a host other than the configured site, or changes data or permissions the caller didn't ask for.

Out of scope: vulnerabilities in SharePoint Server itself. Report those to Microsoft through the [MSRC](https://msrc.microsoft.com/report).
