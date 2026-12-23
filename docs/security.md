# Security (Groups, Users, Roles)

## Capabilities
Available through `ISharePointSecurityClient`:
- folder inheritance: `BreakInheritanceAsync`, `ResetInheritanceAsync`
- file inheritance: `BreakFileInheritanceAsync`, `ResetFileInheritanceAsync`
- groups: `EnsureGroupAsync`, `DeleteGroupAsync`, `GetGroupMembersAsync`
- users: `EnsureUserAsync`
- membership: `AddUsersToGroupAsync`, `RemoveUsersFromGroupAsync`, `PlanGroupMembershipSyncAsync`, `SyncGroupMembershipAsync`
- role binding: `BindRoleToFolderAsync`, `RemoveRoleFromFolderAsync`
- file role binding: `BindRoleToFileAsync`, `RemoveRoleFromFileAsync`
- permission inspection: `GetFolderRoleAssignmentsAsync`, `GetFileRoleAssignmentsAsync`

## Membership sync example
```csharp
using System.Net;
using Microsoft.Extensions.DependencyInjection;
using Sitewright.Abstractions;
using Sitewright.DependencyInjection;

var services = new ServiceCollection();
services.AddSharePointOnPrem(
    configureCore: o => o.SiteBaseUrl = "https://sharepoint.contoso.local/sites/team",
    configureIdentity: o => o.Domain = "CONTOSO",
    configureHttpClient: http => http.ConfigurePrimaryHttpMessageHandler(
        () => new HttpClientHandler { Credentials = CredentialCache.DefaultCredentials }));

using var provider = services.BuildServiceProvider();
var security = provider.GetRequiredService<ISharePointSecurityClient>();

const string group = "Team Readers";
await security.EnsureGroupAsync(group, "Read access for root assignment tree");

string[] desired =
[
    "jdoe",                      // bare login, expanded with the configured Domain
    "CONTOSO\\asmith",            // DOMAIN\user
    "i:0#.w|contoso\\bjones",    // claims login, as SharePoint reports it
    "cwhite@contoso.com"         // UPN, resolved by SharePoint
];

// Dry run: see what would change before touching the group.
var plan = await security.PlanGroupMembershipSyncAsync(group, desired);
foreach (var member in plan.ToRemove)
    Console.WriteLine($"would remove {member.LoginName}");

var applied = await security.SyncGroupMembershipAsync(group, desired);
Console.WriteLine($"added {applied.ToAdd.Count}, removed {applied.ToRemove.Count}");
```

## Folder role binding example
```csharp
await security.BreakInheritanceAsync("/sites/team/Shared Documents/Contracts", copyRoleAssignments: false);
await security.BindRoleToFolderAsync("/sites/team/Shared Documents/Contracts", "Team Readers", "Read");
await security.BindRoleToFolderAsync("/sites/team/Shared Documents/Contracts", "Team Owners", "Edit");

// Break inheritance on a specific file before setting file-level permissions
await security.BreakFileInheritanceAsync("/sites/team/Shared Documents/Contracts/report.xlsx", copyRoleAssignments: false);
await security.BindRoleToFileAsync("/sites/team/Shared Documents/Contracts/report.xlsx", "Team Owners", "Edit");

var assignments = await security.GetFolderRoleAssignmentsAsync("/sites/team/Shared Documents/Contracts");
foreach (var assignment in assignments)
{
    Console.WriteLine($"{assignment.PrincipalTitle}: {string.Join(", ", assignment.Roles.Select(r => r.Name))}");
}

var fileAssignments = await security.GetFileRoleAssignmentsAsync("/sites/team/Shared Documents/Contracts/report.xlsx");
```

## Role names
These names resolve by SharePoint role type, so they work on servers in any language:
- `Read`
- `Contribute`
- `Edit`
- `Design`
- `Full Control`

Any other name, such as a custom permission level or a localized name like `Lesen` (German "Read"), is looked up with `roledefinitions?$filter=Name eq '...'`. An unknown name throws `SharePointValidationException`. A server error while resolving a role is reported as the server error, not as "role not found".

## Behavior notes
- Membership operations are idempotent for conflicts/not-found removal paths.
- Groups are looked up with `sitegroups?$filter=Title eq '...'`. A missing group is an empty result; a server error is thrown, never read as "missing".
- `SyncGroupMembershipAsync` and `PlanGroupMembershipSyncAsync` throw `SharePointNotFoundException` when the group does not exist. Call `EnsureGroupAsync` first.
- **Sync matches members by user id.** A desired login that literally matches a member (case-insensitive) is kept without a request. Any other desired login is resolved with `ensureuser`, and the user id SharePoint returns is compared with the members' ids. So `jdoe@contoso.com`, `CONTOSO\jdoe` and `i:0#.w|contoso\jdoe` all match the same member. Resolving can add a user to the site's user list (that is what `ensureuser` does); it does not change group membership or permissions.
- **Sync removes every member that is not desired**, including AD security groups that are members of the SharePoint group. Run `PlanGroupMembershipSyncAsync` first if the group may contain members you don't manage.
- Principal names may be group names or user login names. A name is resolved as a site group first. If no group exists and the name contains `\`, `@` or `|`, it is treated as a user (added to the site with `ensureuser` if needed).
- **`BindRoleToFolderAsync` / `BindRoleToFileAsync` never create groups.** A name that is not an existing group and does not look like a login throws `SharePointNotFoundException`. A bare login such as `jdoe` counts as a group name here; pass `CONTOSO\jdoe` for users.
- Binding a role requires the item to have unique permissions; call `BreakInheritanceAsync` / `BreakFileInheritanceAsync` first.
- `BreakInheritanceAsync` sends `clearSubscopes=false` unless you pass `clearSubscopes: true`. With `true`, SharePoint is commonly described as also resetting unique permissions on the folder's children. Microsoft's [CSOM reference](https://learn.microsoft.com/dotnet/api/microsoft.sharepoint.client.securableobject.breakroleinheritance?view=sharepoint-csom) lists the parameter without describing it, so treat that as unverified until it has been checked on a farm. `BreakFileInheritanceAsync` always sends `false`: a file has no children.
- Groups, group members and folders are created with the OData verbose body (`__metadata` plus `Content-Type: application/json;odata=verbose`), the format Microsoft's REST examples use. Earlier builds sent `__metadata` with an `odata=nometadata` content type, which SharePoint may reject.
- `GetFolderRoleAssignmentsAsync` returns expanded principal + role bindings from `RoleAssignments` on the folder list item.
- `GetFileRoleAssignmentsAsync` returns expanded principal + role bindings from `RoleAssignments` on the file list item.

