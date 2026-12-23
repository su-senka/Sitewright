# Authentication and HTTP pipeline

The library sends all requests through one named `HttpClient` (`ServiceCollectionExtensions.HttpClientName`, `"Sitewright"`). It does not implement authentication itself. You configure credentials on that client's handler through the `configureHttpClient` callback, which receives the `IHttpClientBuilder`.

## Windows authentication (NTLM / Kerberos)

Most on-prem farms use Windows authentication.

Run as the current process identity (service account, app pool identity):

```csharp
services.AddSharePointOnPrem(
    configureCore: o => o.SiteBaseUrl = "https://sharepoint.contoso.local/sites/team",
    configureHttpClient: http => http.ConfigurePrimaryHttpMessageHandler(
        () => new HttpClientHandler { Credentials = CredentialCache.DefaultCredentials }));
```

Use explicit credentials:

```csharp
configureHttpClient: http => http.ConfigurePrimaryHttpMessageHandler(
    () => new HttpClientHandler { Credentials = new NetworkCredential("svc-sharepoint", password, "CONTOSO") })
```

On Linux and macOS, NTLM and Kerberos need the GSSAPI libraries (`libgssapi-krb5` / `gss-ntlmssp`). Kerberos also needs a valid ticket or keytab.

### Linux containers

None of the recipes in this section has been tested against a farm by this project yet. Reports are welcome.

- **Kerberos (preferred).** Install `krb5-user` (Debian/Ubuntu) or `krb5-workstation` (RHEL), mount a `krb5.conf` that names your realm and KDCs, and give the container a keytab for the service account. Either run `kinit -kt /etc/krb5.keytab svc-sharepoint@CONTOSO.LOCAL` before the app starts, or set `KRB5_CLIENT_KTNAME=/etc/krb5.keytab` so GSSAPI gets a ticket by itself. Then use `CredentialCache.DefaultCredentials` as above. The site URL's host name must have an SPN for the SharePoint app pool account, or Kerberos falls back to NTLM or fails.
- **NTLM.** Install `gss-ntlmssp` and pass a `NetworkCredential` as above. NTLM does not work through most proxies.

### HTTP version

SharePoint Server Subscription Edition turns off HTTP/2 and HTTP/3 on IIS sites that use Windows authentication. The library builds every request as an `HttpRequestMessage`, which .NET sends over HTTP/1.1 by default, so nothing needs configuring. Don't raise the version on the shared client.

## Proxies and TLS

Set them on the same handler:

```csharp
configureHttpClient: http => http.ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler
{
    Credentials = CredentialCache.DefaultCredentials,
    Proxy = new WebProxy("http://proxy.contoso.local:8080") { BypassProxyOnLocal = true },
    // Client certificate, if the farm or a reverse proxy asks for one:
    ClientCertificates = { X509CertificateLoader.LoadPkcs12FromFile("client.pfx", certPassword) },
})
```

For an internal CA, install its root certificate in the machine or container trust store (`update-ca-certificates` on Debian/Ubuntu) rather than disabling certificate validation.

## What is not supported

- **Basic authentication** works only if an administrator enables it in IIS. It sends the password with every request, so use it only over TLS, and prefer Windows authentication.
- **SAML (AD FS, WS-Federation) and OIDC web applications.** These sign users in through a browser. Microsoft documents no way for a background service to get a token for them, and the library does not try. The usual workaround is a separate zone on the web application with Windows authentication, used only by service accounts.
- **Azure ACS and client secrets.** Those are SharePoint Online features. There is no tenant or ACS on SharePoint Server.

## Other handlers

`configureHttpClient` exposes the full `IHttpClientBuilder`, so you can add logging, proxies, or resilience:

```csharp
// Microsoft.Extensions.Http.Resilience
configureHttpClient: http => http.AddStandardResilienceHandler()
```

Upload requests stream the caller's `Stream` and cannot be replayed. If you add retries, limit them to idempotent (GET) requests or buffer uploads.

## Login normalization

`ISharePointSecurityClient` normalizes login names through `ILoginNameNormalizer`, so callers can pass short forms and membership sync can compare them with what SharePoint stores:

| Input | Result (defaults: `ClaimsPrefix = "i:0#.w|"`, `Domain = "CONTOSO"`) |
| --- | --- |
| `jdoe` | `i:0#.w\|CONTOSO\jdoe` |
| `CONTOSO\jdoe` | `i:0#.w\|CONTOSO\jdoe` |
| `i:0#.w\|CONTOSO\jdoe`, `c:0+.w\|s-1-5-21-...` | unchanged (already claims-encoded) |
| `jdoe@contoso.com` | unchanged |

- `Domain` is optional. Without it, bare logins like `jdoe` are rejected.
- For classic-mode (non-claims) web applications, set `ClaimsPrefix` to an empty string.
- To use different rules, register your own `ILoginNameNormalizer` before or after calling `AddSharePointOnPrem`.

## Notes

- `SiteBaseUrl` is the web all requests go to. Paths you pass must belong to that web's site collection.
- The default timeout is 5 minutes (`HttpTimeoutMinutes`). Raise it for large uploads.
