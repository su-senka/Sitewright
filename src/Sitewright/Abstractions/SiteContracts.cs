namespace Sitewright.Abstractions;

/// <summary>
/// Site-level information, mainly for connectivity and authentication diagnostics.
/// </summary>
public interface ISharePointSiteClient
{
    /// <summary>Reads the configured web's title, URLs, language, and the SharePoint server build.</summary>
    Task<SharePointWebInfo> GetWebInfoAsync(CancellationToken ct = default);

    /// <summary>Returns the user SharePoint authenticated the requests as. Answers "which account am I really using?".</summary>
    Task<SharePointUserInfo> GetCurrentUserAsync(CancellationToken ct = default);
}

/// <summary>Basic information about a SharePoint web.</summary>
/// <param name="Title">Web title.</param>
/// <param name="Url">Absolute web URL.</param>
/// <param name="ServerRelativeUrl">Server-relative web URL, e.g. <c>/sites/team</c>.</param>
/// <param name="Language">Web locale id (LCID), e.g. 1033 for English.</param>
/// <param name="ServerVersion">Build from the <c>MicrosoftSharePointTeamServices</c> response header, e.g. <c>16.0.0.10337</c>.</param>
public sealed record SharePointWebInfo(
    string Title,
    string Url,
    string ServerRelativeUrl,
    int Language,
    string? ServerVersion)
{
    /// <summary>
    /// Best-effort product name derived from <see cref="ServerVersion"/>: SharePoint 2013, 2016, 2019, or Subscription Edition.
    /// </summary>
    public string? ProductName => SharePointProductVersion.GetProductName(ServerVersion);

    /// <summary>
    /// Subscription Edition feature update derived from <see cref="ServerVersion"/>, e.g. <c>26H2</c> or <c>RTM</c>;
    /// <see langword="null"/> for other products or an unknown build. See <see cref="SharePointProductVersion.GetFeatureUpdate"/>.
    /// </summary>
    public string? FeatureUpdate => SharePointProductVersion.GetFeatureUpdate(ServerVersion);
}

/// <summary>A SharePoint site user.</summary>
/// <param name="Id">Site user id.</param>
/// <param name="LoginName">Login name, e.g. <c>i:0#.w|contoso\svc-sharepoint</c>.</param>
/// <param name="Title">Display name.</param>
/// <param name="Email">E-mail address, if SharePoint knows it.</param>
/// <param name="IsSiteAdmin">Whether the user is a site collection administrator.</param>
public sealed record SharePointUserInfo(
    int Id,
    string LoginName,
    string Title,
    string? Email,
    bool IsSiteAdmin);

/// <summary>Maps SharePoint server build numbers to product names.</summary>
public static class SharePointProductVersion
{
    /// <summary>
    /// Returns the product name for a build such as <c>16.0.0.10337</c>, or <see langword="null"/> when it cannot be determined.
    /// </summary>
    public static string? GetProductName(string? serverVersion)
    {
        if (!TryGetBuild(serverVersion, out var major, out var build))
            return null;

        // 2016, 2019 and Subscription Edition all report major version 16; they differ by build number
        // (16.0.4xxx-5xxx, 16.0.10xxx, 16.0.14xxx and later).
        return major switch
        {
            15 => "SharePoint 2013",
            16 when build >= 14000 => "SharePoint Server Subscription Edition",
            16 when build >= 10000 => "SharePoint 2019",
            16 => "SharePoint 2016",
            _ => null
        };
    }

    // First build of each Subscription Edition feature update, from Microsoft's update history
    // (https://learn.microsoft.com/officeupdates/sharepoint-updates). Feature updates ship in the March and September updates.
    private static readonly (int Build, string Name)[] FeatureUpdates =
    [
        (14000, "RTM"),   // 14326 (Nov 2021), 14931 (Apr 2022)
        (15601, "22H2"),
        (16130, "23H1"),
        (16731, "23H2"),
        (17328, "24H1"),
        (17928, "24H2"),
        (18526, "25H1"),
        (19127, "25H2"),
        (19725, "26H1"),
        (20326, "26H2"),
    ];

    /// <summary>
    /// Returns the Subscription Edition feature update for a build, e.g. <c>26H2</c> for <c>16.0.0.20326</c>, <c>RTM</c> for
    /// builds before Version 22H2, or <c>newer than 26H2</c> for a build this version of the library doesn't know yet.
    /// Returns <see langword="null"/> for other products and unparseable versions. The release ring (Early or Standard) is a
    /// farm setting and can't be read from the build.
    /// </summary>
    public static string? GetFeatureUpdate(string? serverVersion)
    {
        if (!TryGetBuild(serverVersion, out var major, out var build) || major != 16 || build < FeatureUpdates[0].Build)
            return null;

        var latest = FeatureUpdates[^1];
        if (build > latest.Build)
            return $"newer than {latest.Name}";

        return FeatureUpdates.Last(f => f.Build <= build).Name;
    }

    /// <summary>
    /// The header is usually <c>16.0.0.20326</c> (build in the last field). A full version such as <c>16.0.20326.20440</c>
    /// has the build in the third field.
    /// </summary>
    private static bool TryGetBuild(string? serverVersion, out int major, out int build)
    {
        major = build = 0;
        if (!Version.TryParse(serverVersion, out var version))
            return false;

        major = version.Major;
        build = version.Build > 0 ? version.Build : Math.Max(version.Revision, 0);
        return true;
    }
}
