using Sitewright.Abstractions;
using Sitewright.Core;
using System.Collections.Concurrent;
using System.Net;
using System.Text.Json;

namespace Sitewright.Security;

internal sealed class SharePointSecurityClient(
    HttpClient httpClient,
    ILoginNameNormalizer loginNameNormalizer,
    ISharePointRequestExecutor requestExecutor) : ISharePointSecurityClient
{
    private readonly HttpClient _httpClient = httpClient ?? throw new ArgumentNullException(nameof(httpClient));
    private readonly ILoginNameNormalizer _loginNameNormalizer = loginNameNormalizer ?? throw new ArgumentNullException(nameof(loginNameNormalizer));
    private readonly ISharePointRequestExecutor _requestExecutor = requestExecutor ?? throw new ArgumentNullException(nameof(requestExecutor));

    // Instance-level cache: avoids cross-site corruption in multi-tenant processes and prevents test interference.
    private readonly ConcurrentDictionary<string, int> _roleDefinitionIdCache = new(StringComparer.OrdinalIgnoreCase);

    // SP.RoleType values for the built-in permission levels. Resolving these by type works regardless of the server's
    // language; any other name (custom or localized permission levels) is resolved by role definition name.
    private static readonly Dictionary<string, int> RoleNameToType = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Read"] = 2,
        ["Contribute"] = 3,
        ["Design"] = 4,
        ["Full Control"] = 5,
        ["Edit"] = 6
    };

    public async Task BreakInheritanceAsync(
        string serverRelativeFolder,
        bool copyRoleAssignments,
        bool clearSubscopes = false,
        CancellationToken ct = default)
    {
        var validatedFolder = ServerRelativeUrl.Validate(serverRelativeFolder);
        var encodedFolder = ODataLiteral.Encode(validatedFolder);

        // clearSubscopes=true would also reset unique permissions on every child, so it is opt-in.
        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFolderByServerRelativeUrl('{encodedFolder}')/ListItemAllFields/breakroleinheritance(copyRoleAssignments={Bool(copyRoleAssignments)},clearSubscopes={Bool(clearSubscopes)})");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions { IncludeFormDigest = true },
            ct);
    }

    public async Task ResetInheritanceAsync(string serverRelativeFolder, CancellationToken ct = default)
    {
        var validatedFolder = ServerRelativeUrl.Validate(serverRelativeFolder);
        var encodedFolder = ODataLiteral.Encode(validatedFolder);

        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFolderByServerRelativeUrl('{encodedFolder}')/ListItemAllFields/resetroleinheritance");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions { IncludeFormDigest = true },
            ct);
    }

    public async Task BreakFileInheritanceAsync(string serverRelativeFile, bool copyRoleAssignments, CancellationToken ct = default)
    {
        var validatedFile = ServerRelativeUrl.Validate(serverRelativeFile);
        var encodedFile = ODataLiteral.Encode(validatedFile);

        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFileByServerRelativeUrl('{encodedFile}')/ListItemAllFields/breakroleinheritance(copyRoleAssignments={Bool(copyRoleAssignments)},clearSubscopes=false)");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions { IncludeFormDigest = true },
            ct);
    }

    public async Task ResetFileInheritanceAsync(string serverRelativeFile, CancellationToken ct = default)
    {
        var validatedFile = ServerRelativeUrl.Validate(serverRelativeFile);
        var encodedFile = ODataLiteral.Encode(validatedFile);

        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFileByServerRelativeUrl('{encodedFile}')/ListItemAllFields/resetroleinheritance");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions { IncludeFormDigest = true },
            ct);
    }

    public async Task<int> EnsureGroupAsync(string groupName, string? description = null, CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(groupName))
            throw new SharePointValidationException("Group name must be provided.");

        var existingId = await TryGetGroupIdAsync(groupName, ct);
        if (existingId.HasValue)
            return existingId.Value;

        using var message = new HttpRequestMessage(HttpMethod.Post, "_api/web/sitegroups");

        message.Content = SharePointContentFactory.CreateVerboseEntityContent(
            "SP.Group",
            new Dictionary<string, object?>
            {
                ["Title"] = groupName,
                ["Description"] = description ?? string.Empty
            });

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions
            {
                IncludeFormDigest = true,
                EnsureSuccessStatusCode = false
            },
            ct);

        if (response.StatusCode == HttpStatusCode.Conflict)
        {
            var resolvedId = await TryGetGroupIdAsync(groupName, ct);
            return resolvedId ?? throw new SharePointConflictException($"Group '{groupName}' conflict but the existing Id could not be resolved.");
        }

        await _requestExecutor.EnsureSuccessAsync(response, ct);

        var payload = await response.Content.ReadAsStringAsync(ct);
        using var document = JsonDocument.Parse(payload);
        return ReadRequiredId(document.RootElement, $"group '{groupName}'");
    }

    public async Task DeleteGroupAsync(string groupName, CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(groupName))
            throw new SharePointValidationException("Group name must be provided.");

        var groupId = await TryGetGroupIdAsync(groupName, ct);
        if (!groupId.HasValue)
            return;

        using var message = new HttpRequestMessage(HttpMethod.Post, $"_api/web/sitegroups/removebyid({groupId.Value})");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions
            {
                IncludeFormDigest = true,
                EnsureSuccessStatusCode = false
            },
            ct);

        if (response.StatusCode == HttpStatusCode.NotFound)
            return;

        await _requestExecutor.EnsureSuccessAsync(response, ct);
    }

    public async Task<int> EnsureUserAsync(string loginName, CancellationToken ct = default)
        => (await EnsureUserCoreAsync(NormalizeLogin(loginName), ct)).Id;

    public async Task<IReadOnlyList<string>> GetGroupMembersAsync(string groupName, CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(groupName))
            throw new SharePointValidationException("Group name must be provided.");

        var groupId = await TryGetGroupIdAsync(groupName, ct);
        if (!groupId.HasValue)
            return Array.Empty<string>();

        var members = await GetGroupMembersByIdAsync(groupId.Value, ct);
        return members.Select(member => member.LoginName).ToList();
    }

    public async Task AddUsersToGroupAsync(string groupName, IEnumerable<string> loginNames, CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(groupName))
            throw new SharePointValidationException("Group name must be provided.");

        var logins = NormalizeLogins(loginNames);
        if (logins.Count == 0)
            return;

        var groupId = await GetRequiredGroupIdAsync(groupName, ct);
        foreach (var loginName in logins)
            await AddUserToGroupAsync(groupId, loginName, ct);
    }

    public async Task RemoveUsersFromGroupAsync(string groupName, IEnumerable<string> loginNames, CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(groupName))
            throw new SharePointValidationException("Group name must be provided.");

        var logins = NormalizeLogins(loginNames);
        if (logins.Count == 0)
            return;

        var groupId = await TryGetGroupIdAsync(groupName, ct);
        if (!groupId.HasValue)
            return;

        foreach (var loginName in logins)
        {
            var encodedLogin = ODataLiteral.Encode(loginName);
            using var message = new HttpRequestMessage(
                HttpMethod.Post,
                $"_api/web/sitegroups/getbyid({groupId.Value})/users/removebyloginname(@v)?@v='{encodedLogin}'");

            using var response = await _requestExecutor.SendAsync(
                _httpClient,
                message,
                new SharePointSendOptions
                {
                    IncludeFormDigest = true,
                    EnsureSuccessStatusCode = false
                },
                ct);

            if (response.StatusCode == HttpStatusCode.NotFound)
                continue;

            await _requestExecutor.EnsureSuccessAsync(response, ct);
        }
    }

    public async Task BindRoleToFolderAsync(string serverRelativeFolder, string principalName, string roleName, CancellationToken ct = default)
    {
        var validatedFolder = ServerRelativeUrl.Validate(serverRelativeFolder);
        var principalId = await ResolvePrincipalIdAsync(principalName, ct);
        var roleDefinitionId = await GetRoleDefinitionIdAsync(roleName, ct);
        var encodedFolder = ODataLiteral.Encode(validatedFolder);

        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFolderByServerRelativeUrl('{encodedFolder}')/ListItemAllFields/roleassignments/addroleassignment(principalid={principalId},roledefid={roleDefinitionId})");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions { IncludeFormDigest = true },
            ct);
    }

    public async Task RemoveRoleFromFolderAsync(string serverRelativeFolder, string principalName, CancellationToken ct = default)
    {
        var validatedFolder = ServerRelativeUrl.Validate(serverRelativeFolder);
        var principalId = await ResolvePrincipalIdOrNullAsync(principalName, ct);
        if (!principalId.HasValue)
            return;

        var encodedFolder = ODataLiteral.Encode(validatedFolder);
        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFolderByServerRelativeUrl('{encodedFolder}')/ListItemAllFields/roleassignments/getbyprincipalid({principalId.Value})");

        message.Headers.Add("IF-MATCH", "*");
        message.Headers.Add("X-HTTP-Method", "DELETE");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions
            {
                IncludeFormDigest = true,
                EnsureSuccessStatusCode = false
            },
            ct);

        if (response.StatusCode == HttpStatusCode.NotFound)
            return;

        await _requestExecutor.EnsureSuccessAsync(response, ct);
    }

    public async Task BindRoleToFileAsync(string serverRelativeFile, string principalName, string roleName, CancellationToken ct = default)
    {
        var validatedFile = ServerRelativeUrl.Validate(serverRelativeFile);
        var principalId = await ResolvePrincipalIdAsync(principalName, ct);
        var roleDefinitionId = await GetRoleDefinitionIdAsync(roleName, ct);
        var encodedFile = ODataLiteral.Encode(validatedFile);

        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFileByServerRelativeUrl('{encodedFile}')/ListItemAllFields/roleassignments/addroleassignment(principalid={principalId},roledefid={roleDefinitionId})");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions { IncludeFormDigest = true },
            ct);
    }

    public async Task RemoveRoleFromFileAsync(string serverRelativeFile, string principalName, CancellationToken ct = default)
    {
        var validatedFile = ServerRelativeUrl.Validate(serverRelativeFile);
        var principalId = await ResolvePrincipalIdOrNullAsync(principalName, ct);
        if (!principalId.HasValue)
            return;

        var encodedFile = ODataLiteral.Encode(validatedFile);
        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/GetFileByServerRelativeUrl('{encodedFile}')/ListItemAllFields/roleassignments/getbyprincipalid({principalId.Value})");

        message.Headers.Add("IF-MATCH", "*");
        message.Headers.Add("X-HTTP-Method", "DELETE");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions
            {
                IncludeFormDigest = true,
                EnsureSuccessStatusCode = false
            },
            ct);

        if (response.StatusCode == HttpStatusCode.NotFound)
            return;

        await _requestExecutor.EnsureSuccessAsync(response, ct);
    }

    public async Task<IReadOnlyList<SharePointPrincipalRoleAssignment>> GetFolderRoleAssignmentsAsync(string serverRelativeFolder, CancellationToken ct = default)
    {
        var validatedFolder = ServerRelativeUrl.Validate(serverRelativeFolder);
        var encodedFolder = ODataLiteral.Encode(validatedFolder);

        using var message = new HttpRequestMessage(
            HttpMethod.Get,
            $"_api/web/GetFolderByServerRelativeUrl('{encodedFolder}')/ListItemAllFields/RoleAssignments?$expand=Member,RoleDefinitionBindings&$select=PrincipalId,Member/Title,Member/LoginName,Member/PrincipalType,RoleDefinitionBindings/Id,RoleDefinitionBindings/Name");

        using var response = await _requestExecutor.SendAsync(_httpClient, message, ct: ct);
        var payload = await response.Content.ReadAsStringAsync(ct);
        using var document = JsonDocument.Parse(payload);

        if (!document.RootElement.TryGetProperty("value", out var value)
            || value.ValueKind != JsonValueKind.Array)
        {
            return Array.Empty<SharePointPrincipalRoleAssignment>();
        }

        return value.EnumerateArray()
            .Select(MapRoleAssignment)
            .ToList();
    }

    public async Task<IReadOnlyList<SharePointPrincipalRoleAssignment>> GetFileRoleAssignmentsAsync(string serverRelativeFile, CancellationToken ct = default)
    {
        var validatedFile = ServerRelativeUrl.Validate(serverRelativeFile);
        var encodedFile = ODataLiteral.Encode(validatedFile);

        using var message = new HttpRequestMessage(
            HttpMethod.Get,
            $"_api/web/GetFileByServerRelativeUrl('{encodedFile}')/ListItemAllFields/RoleAssignments?$expand=Member,RoleDefinitionBindings&$select=PrincipalId,Member/Title,Member/LoginName,Member/PrincipalType,RoleDefinitionBindings/Id,RoleDefinitionBindings/Name");

        using var response = await _requestExecutor.SendAsync(_httpClient, message, ct: ct);
        var payload = await response.Content.ReadAsStringAsync(ct);
        using var document = JsonDocument.Parse(payload);

        if (!document.RootElement.TryGetProperty("value", out var value)
            || value.ValueKind != JsonValueKind.Array)
        {
            return Array.Empty<SharePointPrincipalRoleAssignment>();
        }

        return value.EnumerateArray()
            .Select(MapRoleAssignment)
            .ToList();
    }

    public async Task<SharePointGroupMembershipPlan> PlanGroupMembershipSyncAsync(
        string groupName,
        IEnumerable<string> desiredLoginNames,
        CancellationToken ct = default)
        => (await PlanAsync(groupName, desiredLoginNames, ct)).Plan;

    public async Task<SharePointGroupMembershipPlan> SyncGroupMembershipAsync(
        string groupName,
        IEnumerable<string> desiredLoginNames,
        CancellationToken ct = default)
    {
        var (groupId, plan) = await PlanAsync(groupName, desiredLoginNames, ct);

        foreach (var member in plan.ToAdd)
            await AddUserToGroupAsync(groupId, member.LoginName, ct);

        foreach (var member in plan.ToRemove)
            await RemoveUserFromGroupByIdAsync(groupId, member.Id, ct);

        return plan;
    }

    private async Task<(int GroupId, SharePointGroupMembershipPlan Plan)> PlanAsync(
        string groupName,
        IEnumerable<string> desiredLoginNames,
        CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(groupName))
            throw new SharePointValidationException("Group name must be provided.");

        var desired = NormalizeLogins(desiredLoginNames);
        var groupId = await GetRequiredGroupIdAsync(groupName, ct);
        var members = await GetGroupMembersByIdAsync(groupId, ct);

        // Match by principal id, not by login text: the same user can be written as a UPN, DOMAIN\user or a claims
        // login, and SharePoint stores only one of them. A literal (case-insensitive) match avoids a round trip;
        // anything else is resolved by SharePoint itself through ensureuser.
        var membersByLogin = members
            .GroupBy(member => member.LoginName, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);
        var memberIds = members.Select(member => member.Id).ToHashSet();

        var keptIds = new HashSet<int>();
        var toAdd = new List<SharePointGroupMember>();

        foreach (var login in desired)
        {
            if (membersByLogin.TryGetValue(login, out var literalMatch))
            {
                keptIds.Add(literalMatch.Id);
                continue;
            }

            var resolved = await EnsureUserCoreAsync(login, ct);
            if (memberIds.Contains(resolved.Id))
                keptIds.Add(resolved.Id);
            else if (toAdd.All(pending => pending.Id != resolved.Id))
                toAdd.Add(resolved);
        }

        var toRemove = members.Where(member => !keptIds.Contains(member.Id)).ToList();
        var unchanged = members.Where(member => keptIds.Contains(member.Id)).ToList();

        return (groupId, new SharePointGroupMembershipPlan(groupName, toAdd, toRemove, unchanged));
    }

    private async Task<int> GetRequiredGroupIdAsync(string groupName, CancellationToken ct)
        => await TryGetGroupIdAsync(groupName, ct)
           ?? throw new SharePointNotFoundException($"SharePoint group '{groupName}' was not found.");

    // A collection query answers "no such group" with an empty list. getbyname answers it with an error whose status
    // differs between versions (404 or 500), which cannot be told apart from a real server failure.
    private async Task<int?> TryGetGroupIdAsync(string groupName, CancellationToken ct)
    {
        var encodedName = ODataLiteral.Encode(groupName);
        using var message = new HttpRequestMessage(
            HttpMethod.Get,
            $"_api/web/sitegroups?$filter=Title%20eq%20'{encodedName}'&$select=Id,Title");

        using var response = await _requestExecutor.SendAsync(_httpClient, message, ct: ct);
        return await ReadFirstIdAsync(response, ct);
    }

    private async Task<int?> TryGetUserPrincipalIdAsync(string loginName, CancellationToken ct)
    {
        var normalizedLogin = NormalizeLogin(loginName);
        var encodedLogin = ODataLiteral.Encode(normalizedLogin);
        using var message = new HttpRequestMessage(
            HttpMethod.Get,
            $"_api/web/siteusers?$filter=LoginName%20eq%20'{encodedLogin}'&$select=Id,LoginName");

        using var response = await _requestExecutor.SendAsync(_httpClient, message, ct: ct);
        return await ReadFirstIdAsync(response, ct);
    }

    private async Task<IReadOnlyList<SharePointGroupMember>> GetGroupMembersByIdAsync(int groupId, CancellationToken ct)
    {
        using var message = new HttpRequestMessage(
            HttpMethod.Get,
            $"_api/web/sitegroups/getbyid({groupId})/users?$select=Id,LoginName,PrincipalType");

        using var response = await _requestExecutor.SendAsync(_httpClient, message, ct: ct);
        var payload = await response.Content.ReadAsStringAsync(ct);
        using var document = JsonDocument.Parse(payload);

        return ReadValueArray(document.RootElement)
            .Select(ReadMember)
            .Where(member => member is not null)
            .Select(member => member!)
            .ToList();
    }

    private async Task<SharePointGroupMember> EnsureUserCoreAsync(string normalizedLogin, CancellationToken ct)
    {
        using var message = new HttpRequestMessage(HttpMethod.Post, "_api/web/ensureuser");
        message.Content = SharePointContentFactory.CreateJsonContent(new { logonName = normalizedLogin });

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions { IncludeFormDigest = true },
            ct);

        var payload = await response.Content.ReadAsStringAsync(ct);
        using var document = JsonDocument.Parse(payload);
        var user = Unwrap(document.RootElement);
        var id = ReadRequiredId(user, $"user '{normalizedLogin}'");

        return ReadMember(user) ?? new SharePointGroupMember(id, normalizedLogin, null);
    }

    private async Task AddUserToGroupAsync(int groupId, string loginName, CancellationToken ct)
    {
        using var message = new HttpRequestMessage(HttpMethod.Post, $"_api/web/sitegroups/getbyid({groupId})/users");
        message.Content = SharePointContentFactory.CreateVerboseEntityContent(
            "SP.User",
            new Dictionary<string, object?> { ["LoginName"] = loginName });

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions
            {
                IncludeFormDigest = true,
                EnsureSuccessStatusCode = false
            },
            ct);

        if (response.StatusCode == HttpStatusCode.Conflict)
            return;

        await _requestExecutor.EnsureSuccessAsync(response, ct);
    }

    private async Task RemoveUserFromGroupByIdAsync(int groupId, int userId, CancellationToken ct)
    {
        using var message = new HttpRequestMessage(
            HttpMethod.Post,
            $"_api/web/sitegroups/getbyid({groupId})/users/removebyid({userId})");

        using var response = await _requestExecutor.SendAsync(
            _httpClient,
            message,
            new SharePointSendOptions
            {
                IncludeFormDigest = true,
                EnsureSuccessStatusCode = false
            },
            ct);

        if (response.StatusCode == HttpStatusCode.NotFound)
            return;

        await _requestExecutor.EnsureSuccessAsync(response, ct);
    }

    private async Task<int> ResolvePrincipalIdAsync(string principalName, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(principalName))
            throw new SharePointValidationException("Principal name must be provided.");

        var existingGroupId = await TryGetGroupIdAsync(principalName, ct);
        if (existingGroupId.HasValue)
            return existingGroupId.Value;

        if (LooksLikeLogin(principalName))
        {
            var existingUserId = await TryGetUserPrincipalIdAsync(principalName, ct);
            return existingUserId ?? await EnsureUserAsync(principalName, ct);
        }

        // Granting a role must not create a group as a side effect: a typo would silently create an empty group and
        // give it permissions.
        throw new SharePointNotFoundException(
            $"SharePoint group '{principalName}' was not found. Create it with EnsureGroupAsync first, or pass a user login (DOMAIN\\user, user@domain or a claims login).");
    }

    private async Task<int?> ResolvePrincipalIdOrNullAsync(string principalName, CancellationToken ct)
    {
        var existingGroupId = await TryGetGroupIdAsync(principalName, ct);
        if (existingGroupId.HasValue)
            return existingGroupId.Value;

        if (LooksLikeLogin(principalName))
            return await TryGetUserPrincipalIdAsync(principalName, ct);

        return null;
    }

    private async Task<int> GetRoleDefinitionIdAsync(string roleName, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(roleName))
            throw new SharePointValidationException("Role name must be provided.");

        if (_roleDefinitionIdCache.TryGetValue(roleName, out var cached))
            return cached;

        int roleDefinitionId;
        if (RoleNameToType.TryGetValue(roleName, out var roleType))
        {
            // Every site has the built-in levels, so a failure here is a real error and is reported as such.
            using var message = new HttpRequestMessage(HttpMethod.Get, $"_api/web/roledefinitions/getbytype({roleType})?$select=Id");
            using var response = await _requestExecutor.SendAsync(
                _httpClient,
                message,
                new SharePointSendOptions { EnsureSuccessStatusCode = false },
                ct);

            if (response.StatusCode == HttpStatusCode.NotFound)
                throw RoleNotFound(roleName, response);

            await _requestExecutor.EnsureSuccessAsync(response, ct);

            var payload = await response.Content.ReadAsStringAsync(ct);
            using var document = JsonDocument.Parse(payload);
            roleDefinitionId = ReadRequiredId(Unwrap(document.RootElement), $"role definition for '{roleName}'");
        }
        else
        {
            // Custom or localized names: a collection query returns an empty list for an unknown name instead of an
            // error status that can't be told apart from a server failure.
            using var message = new HttpRequestMessage(
                HttpMethod.Get,
                $"_api/web/roledefinitions?$filter=Name%20eq%20'{ODataLiteral.Encode(roleName)}'&$select=Id,Name");
            using var response = await _requestExecutor.SendAsync(_httpClient, message, ct: ct);

            roleDefinitionId = await ReadFirstIdAsync(response, ct) ?? throw RoleNotFound(roleName, response);
        }

        _roleDefinitionIdCache[roleName] = roleDefinitionId;
        return roleDefinitionId;
    }

    private static SharePointValidationException RoleNotFound(string roleName, HttpResponseMessage response)
        => new($"Role definition '{roleName}' was not found on the site.")
        {
            RequestUrl = response.RequestMessage?.RequestUri?.ToString(),
            StatusCode = response.StatusCode
        };

    private static string Bool(bool value) => value ? "true" : "false";

    private static async Task<int?> ReadFirstIdAsync(HttpResponseMessage response, CancellationToken ct)
    {
        var payload = await response.Content.ReadAsStringAsync(ct);
        using var document = JsonDocument.Parse(payload);

        foreach (var entry in ReadValueArray(document.RootElement))
        {
            if (entry.TryGetProperty("Id", out var idElement) && idElement.TryGetInt32(out var id))
                return id;
        }

        return null;
    }

    // Collections come back as {"value":[...]} (JSON light) or {"d":{"results":[...]}} (verbose).
    private static IEnumerable<JsonElement> ReadValueArray(JsonElement root)
    {
        if (root.ValueKind != JsonValueKind.Object)
            return [];

        if (root.TryGetProperty("value", out var value) && value.ValueKind == JsonValueKind.Array)
            return value.EnumerateArray().Select(element => element.Clone()).ToList();

        if (root.TryGetProperty("d", out var d)
            && d.ValueKind == JsonValueKind.Object
            && d.TryGetProperty("results", out var results)
            && results.ValueKind == JsonValueKind.Array)
        {
            return results.EnumerateArray().Select(element => element.Clone()).ToList();
        }

        return [];
    }

    private static JsonElement Unwrap(JsonElement root)
        => root.ValueKind == JsonValueKind.Object && root.TryGetProperty("d", out var d) && d.ValueKind == JsonValueKind.Object
            ? d
            : root;

    private static SharePointGroupMember? ReadMember(JsonElement entry)
    {
        if (!entry.TryGetProperty("Id", out var idElement) || !idElement.TryGetInt32(out var id))
            return null;

        var login = entry.TryGetProperty("LoginName", out var loginElement) && loginElement.ValueKind == JsonValueKind.String
            ? loginElement.GetString()
            : null;
        if (string.IsNullOrWhiteSpace(login))
            return null;

        int? principalType = entry.TryGetProperty("PrincipalType", out var typeElement) && typeElement.TryGetInt32(out var parsedType)
            ? parsedType
            : null;

        return new SharePointGroupMember(id, login, principalType);
    }

    private IReadOnlyList<string> NormalizeLogins(IEnumerable<string> loginNames)
    {
        ArgumentNullException.ThrowIfNull(loginNames);

        return loginNames
            .Where(name => !string.IsNullOrWhiteSpace(name))
            .Select(NormalizeLogin)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    private string NormalizeLogin(string loginName)
    {
        if (string.IsNullOrWhiteSpace(loginName))
            throw new SharePointValidationException("Login name must be provided.");

        return _loginNameNormalizer.Normalize(loginName);
    }

    private static bool LooksLikeLogin(string principalName)
    {
        return principalName.Contains('\\')
               || principalName.Contains('@')
               || principalName.Contains('|');
    }

    private static int ReadRequiredId(JsonElement element, string context)
    {
        element = Unwrap(element);
        if (!element.TryGetProperty("Id", out var idElement) || !idElement.TryGetInt32(out var id))
            throw new SharePointValidationException($"SharePoint response for {context} did not include a valid Id.");
        return id;
    }

    private static SharePointPrincipalRoleAssignment MapRoleAssignment(JsonElement roleAssignment)
    {
        var principalId = roleAssignment.TryGetProperty("PrincipalId", out var principalIdElement)
            && principalIdElement.TryGetInt32(out var parsedPrincipalId)
            ? parsedPrincipalId
            : 0;

        var principalTitle = default(string);
        var principalLoginName = default(string);
        var principalType = default(int?);

        if (roleAssignment.TryGetProperty("Member", out var member)
            && member.ValueKind == JsonValueKind.Object)
        {
            principalTitle = member.TryGetProperty("Title", out var titleElement)
                ? titleElement.GetString()
                : null;
            principalLoginName = member.TryGetProperty("LoginName", out var loginElement)
                ? loginElement.GetString()
                : null;

            if (member.TryGetProperty("PrincipalType", out var typeElement)
                && typeElement.TryGetInt32(out var parsedType))
            {
                principalType = parsedType;
            }
        }

        var roles = roleAssignment.TryGetProperty("RoleDefinitionBindings", out var bindings)
            && bindings.ValueKind == JsonValueKind.Array
            ? bindings.EnumerateArray()
                .Select(binding => new SharePointRoleDefinition(
                    binding.TryGetProperty("Id", out var idElement) && idElement.TryGetInt32(out var parsedRoleId) ? parsedRoleId : 0,
                    binding.TryGetProperty("Name", out var nameElement) ? nameElement.GetString() ?? string.Empty : string.Empty))
                .Where(role => role.Id > 0 || !string.IsNullOrWhiteSpace(role.Name))
                .ToList()
            : [];

        return new SharePointPrincipalRoleAssignment(
            principalId,
            principalTitle,
            principalLoginName,
            principalType,
            roles);
    }
}
