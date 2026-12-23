using Sitewright.Abstractions;
using System.Net;
using AwesomeAssertions;
using Sitewright.Core.Tests.Contracts;
using Sitewright.Security;

namespace Sitewright.Core.Tests.Security;

public class SharePointSecurityClientTests
{
    private const string Digest = "{\"FormDigestValue\":\"digest-1\",\"FormDigestTimeoutSeconds\":1800}";

    // sitegroups / siteusers / roledefinitions are looked up with $filter, so a match is a one-element collection.
    private static HttpResponseMessage Match(int id) => SharePointContractTestHelpers.JsonResponse($"{{\"value\":[{{\"Id\":{id}}}]}}");

    private static HttpResponseMessage NoMatch() => SharePointContractTestHelpers.JsonResponse("{\"value\":[]}");

    [Fact]
    public async Task EnsureGroupAsync_WhenGroupAlreadyExists_ReturnsExistingIdWithoutCreateCall()
    {
        var handler = new QueueMessageHandler(_ => Match(42));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var result = await sut.EnsureGroupAsync("Team Readers", "ignored");

        result.Should().Be(42);
        handler.Requests.Should().HaveCount(1);
        handler.Requests[0].Uri.Should().Contain("sitegroups?$filter=Title%20eq%20'Team%20Readers'");
    }

    [Fact]
    public async Task EnsureGroupAsync_WhenMissing_CreatesGroupWithVerboseEntity()
    {
        var handler = new QueueMessageHandler(
            _ => NoMatch(),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => SharePointContractTestHelpers.JsonResponse("{\"Id\":91}", HttpStatusCode.Created));

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var result = await sut.EnsureGroupAsync("Team Writers", "writers");

        result.Should().Be(91);
        handler.Requests[2].Uri.Should().EndWith("_api/web/sitegroups");
        handler.Requests[2].ContentHeaders["Content-Type"].Should().ContainSingle().Which.Should().Contain("odata=verbose");
        handler.Requests[2].Body.Should().Contain("\"__metadata\":{\"type\":\"SP.Group\"}").And.Contain("\"Title\":\"Team Writers\"");
    }

    [Fact]
    public async Task EnsureGroupAsync_WhenLookupFailsWith500_ThrowsInsteadOfCreating()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse(SharePointContractTestHelpers.ServerError, HttpStatusCode.InternalServerError));

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var act = () => sut.EnsureGroupAsync("Team Readers");

        await act.Should().ThrowAsync<SharePointException>();
        handler.Requests.Should().ContainSingle("a server error is not evidence that the group is missing");
    }

    [Fact]
    public async Task EnsureGroupAsync_WhenCreateConflicts_ResolvesExistingGroupId()
    {
        var handler = new QueueMessageHandler(
            _ => NoMatch(),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.Conflict),
            _ => Match(77));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var result = await sut.EnsureGroupAsync("Team Writers", "writers");

        result.Should().Be(77);
        handler.Requests.Should().HaveCount(4);
        handler.Requests[2].Headers["X-RequestDigest"].Should().ContainSingle().Which.Should().Be("digest-1");
    }

    [Fact]
    public async Task EnsureUserAsync_NormalizesBareLoginBeforeCallingEnsureUser()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => SharePointContractTestHelpers.JsonResponse("{\"Id\":15}"));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var result = await sut.EnsureUserAsync("jdoe");

        result.Should().Be(15);
        handler.Requests[1].Body.Should().Contain("i:0#.w|CONTOSO\\\\jdoe");
    }

    [Fact]
    public async Task GetGroupMembersAsync_ReturnsLoginNamesFromValueArray()
    {
        var handler = new QueueMessageHandler(
            _ => Match(42),
            _ => SharePointContractTestHelpers.JsonResponse("{\"value\":[{\"Id\":10,\"LoginName\":\"i:0#.w|CONTOSO\\\\jdoe\"},{\"Id\":11,\"LoginName\":\"i:0#.w|CONTOSO\\\\asmith\"}]}"));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var result = await sut.GetGroupMembersAsync("Team Readers");

        result.Should().BeEquivalentTo(["i:0#.w|CONTOSO\\jdoe", "i:0#.w|CONTOSO\\asmith"]);
        handler.Requests[1].Uri.Should().Contain("sitegroups/getbyid(42)/users?$select=Id,LoginName,PrincipalType");
    }

    [Fact]
    public async Task GetGroupMembersAsync_WhenGroupMissing_ReturnsEmpty()
    {
        var handler = new QueueMessageHandler(_ => NoMatch());
        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var result = await sut.GetGroupMembersAsync("Missing");

        result.Should().BeEmpty();
        handler.Requests.Should().ContainSingle();
    }

    [Fact]
    public async Task AddUsersToGroupAsync_NormalizesAndAddsEachMissingUser()
    {
        var handler = new QueueMessageHandler(
            _ => Match(42),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.Created),
            _ => new HttpResponseMessage(HttpStatusCode.Conflict));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.AddUsersToGroupAsync("Team Readers", ["jdoe", "jdoe", "CONTOSO\\asmith"]);

        var addRequests = handler.Requests.Where(r => r.Method == HttpMethod.Post && r.Uri.Contains("/users")).ToList();
        addRequests.Should().HaveCount(2);
        addRequests[0].Uri.Should().EndWith("sitegroups/getbyid(42)/users");
        addRequests[0].ContentHeaders["Content-Type"].Should().ContainSingle().Which.Should().Contain("odata=verbose");
        addRequests[0].Body.Should().Contain("\"__metadata\":{\"type\":\"SP.User\"}").And.Contain("i:0#.w|CONTOSO\\\\jdoe");
        addRequests[1].Body.Should().Contain("CONTOSO\\\\asmith");
    }

    [Fact]
    public async Task AddUsersToGroupAsync_WhenGroupMissing_ThrowsNotFound()
    {
        var handler = new QueueMessageHandler(_ => NoMatch());
        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var act = () => sut.AddUsersToGroupAsync("Missing", ["jdoe"]);

        await act.Should().ThrowAsync<SharePointNotFoundException>().WithMessage("*Missing*");
    }

    [Fact]
    public async Task RemoveUsersFromGroupAsync_EncodesNormalizedLoginNames()
    {
        var handler = new QueueMessageHandler(
            _ => Match(42),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.RemoveUsersFromGroupAsync("Team Readers", ["jdoe"]);

        handler.Requests[2].Uri.Should().Contain("sitegroups/getbyid(42)/users/removebyloginname(@v)");
        handler.Requests[2].Uri.Should().Contain("i%3A0%23.w%7CCONTOSO%5Cjdoe");
    }

    private const string TwoMembers =
        "{\"value\":[{\"Id\":10,\"LoginName\":\"i:0#.w|CONTOSO\\\\existing\",\"PrincipalType\":1},{\"Id\":11,\"LoginName\":\"i:0#.w|CONTOSO\\\\obsolete\",\"PrincipalType\":1}]}";

    private const string NewUser = "{\"Id\":12,\"LoginName\":\"i:0#.w|CONTOSO\\\\new-user\",\"PrincipalType\":1}";

    [Fact]
    public async Task SyncGroupMembershipAsync_AddsMissingAndRemovesExtraMembersById()
    {
        var handler = new QueueMessageHandler(
            _ => Match(42),
            _ => SharePointContractTestHelpers.JsonResponse(TwoMembers),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => SharePointContractTestHelpers.JsonResponse(NewUser),
            _ => new HttpResponseMessage(HttpStatusCode.Created),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var plan = await sut.SyncGroupMembershipAsync("Team Readers", ["existing", "new-user"]);

        handler.Requests.Should().HaveCount(6);
        handler.Requests[3].Uri.Should().EndWith("_api/web/ensureuser");
        handler.Requests[3].Body.Should().Contain("i:0#.w|CONTOSO\\\\new-user");
        handler.Requests[4].Uri.Should().EndWith("sitegroups/getbyid(42)/users");
        handler.Requests[4].Body.Should().Contain("i:0#.w|CONTOSO\\\\new-user");
        handler.Requests[5].Uri.Should().EndWith("sitegroups/getbyid(42)/users/removebyid(11)");

        plan.ToAdd.Should().ContainSingle().Which.Id.Should().Be(12);
        plan.ToRemove.Should().ContainSingle().Which.Id.Should().Be(11);
        plan.Unchanged.Should().ContainSingle().Which.Id.Should().Be(10);
    }

    [Fact]
    public async Task PlanGroupMembershipSyncAsync_ReportsChangesWithoutApplyingThem()
    {
        var handler = new QueueMessageHandler(
            _ => Match(42),
            _ => SharePointContractTestHelpers.JsonResponse(TwoMembers),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => SharePointContractTestHelpers.JsonResponse(NewUser));

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var plan = await sut.PlanGroupMembershipSyncAsync("Team Readers", ["existing", "new-user"]);

        plan.IsEmpty.Should().BeFalse();
        plan.ToAdd.Select(m => m.LoginName).Should().Equal("i:0#.w|CONTOSO\\new-user");
        plan.ToRemove.Select(m => m.LoginName).Should().Equal("i:0#.w|CONTOSO\\obsolete");
        handler.Requests.Should().HaveCount(4);
        handler.Requests.Should().NotContain(r => r.Uri.Contains("getbyid(42)/users") && r.Method == HttpMethod.Post);
    }

    [Fact]
    public async Task SyncGroupMembershipAsync_WhenDesiredLoginIsUpn_MatchesExistingMemberById()
    {
        var handler = new QueueMessageHandler(
            _ => Match(42),
            _ => SharePointContractTestHelpers.JsonResponse("{\"value\":[{\"Id\":10,\"LoginName\":\"i:0#.w|contoso\\\\jdoe\",\"PrincipalType\":1}]}"),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => SharePointContractTestHelpers.JsonResponse("{\"Id\":10,\"LoginName\":\"i:0#.w|contoso\\\\jdoe\",\"PrincipalType\":1}"));

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var plan = await sut.SyncGroupMembershipAsync("Team Readers", ["jdoe@contoso.com"]);

        plan.IsEmpty.Should().BeTrue("jdoe@contoso.com resolves to the member that is already in the group");
        handler.Requests.Should().HaveCount(4);
    }

    [Fact]
    public async Task SyncGroupMembershipAsync_WhenGroupMissing_ThrowsNotFound()
    {
        var handler = new QueueMessageHandler(_ => NoMatch());
        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var act = () => sut.SyncGroupMembershipAsync("Missing", ["jdoe"]);

        await act.Should().ThrowAsync<SharePointNotFoundException>();
    }

    [Fact]
    public async Task SyncGroupMembershipAsync_WhenDesiredLoginIsDomainQualified_KeepsExistingClaimsMember()
    {
        var handler = new QueueMessageHandler(
            _ => Match(42),
            _ => SharePointContractTestHelpers.JsonResponse("{\"value\":[{\"Id\":10,\"LoginName\":\"i:0#.w|contoso\\\\asmith\"}]}"));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var plan = await sut.SyncGroupMembershipAsync("Team Readers", ["CONTOSO\\asmith"]);

        plan.IsEmpty.Should().BeTrue();
        handler.Requests.Should().HaveCount(2, "a literal match needs no ensureuser and no writes");
    }

    [Fact]
    public async Task BindRoleToFolderAsync_WhenRoleIsNotBuiltIn_ResolvesRoleDefinitionByName()
    {
        var handler = new QueueMessageHandler(
            _ => Match(55),
            _ => Match(1073741930),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.BindRoleToFolderAsync("/sites/team/Attachments/2026", "Team Readers", "Approver's Read");

        handler.Requests[1].Uri.Should().Contain("roledefinitions?$filter=Name%20eq%20'Approver%27%27s%20Read'");
        handler.Requests[3].Uri.Should().Contain("addroleassignment(principalid=55,roledefid=1073741930)");
    }

    [Fact]
    public async Task BindRoleToFolderAsync_WhenRoleDefinitionMissing_ThrowsValidationException()
    {
        var handler = new QueueMessageHandler(
            _ => Match(55),
            _ => NoMatch());

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var act = () => sut.BindRoleToFolderAsync("/sites/team/Attachments/2026", "Team Readers", "No Such Role");

        await act.Should().ThrowAsync<SharePointValidationException>().WithMessage("*No Such Role*");
    }

    [Fact]
    public async Task BindRoleToFolderAsync_WhenBuiltInRoleLookupFailsWith500_ReportsServerError()
    {
        var handler = new QueueMessageHandler(
            _ => Match(55),
            _ => SharePointContractTestHelpers.JsonResponse(SharePointContractTestHelpers.ServerError, HttpStatusCode.InternalServerError));

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var act = () => sut.BindRoleToFolderAsync("/sites/team/Attachments/2026", "Team Readers", "Read");

        var thrown = await act.Should().ThrowAsync<SharePointException>();
        thrown.Which.Should().NotBeOfType<SharePointValidationException>("the role exists on every site; this is a server failure");
        thrown.Which.StatusCode.Should().Be(HttpStatusCode.InternalServerError);
    }

    [Fact]
    public async Task BreakInheritanceAsync_UsesFolderListItemEndpointWithDigest()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.BreakInheritanceAsync("/sites/team/Attachments/2026", copyRoleAssignments: true);

        handler.Requests[1].Uri.Should().Contain("breakroleinheritance(copyRoleAssignments=true,clearSubscopes=false)",
            "children with their own permissions keep them unless the caller asks otherwise");
        handler.Requests[1].Headers["X-RequestDigest"].Should().ContainSingle().Which.Should().Be("digest-1");
    }

    [Fact]
    public async Task BreakInheritanceAsync_WhenClearSubscopesRequested_SendsIt()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        await sut.BreakInheritanceAsync("/sites/team/Attachments/2026", copyRoleAssignments: false, clearSubscopes: true);

        handler.Requests[1].Uri.Should().Contain("breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)");
    }

    [Fact]
    public async Task ResetInheritanceAsync_UsesResetEndpoint()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.ResetInheritanceAsync("/sites/team/Attachments/2026");

        handler.Requests[1].Uri.Should().Contain("resetroleinheritance");
    }

    [Fact]
    public async Task BindRoleToFolderAsync_WhenGroupMissing_ThrowsWithoutCreatingIt()
    {
        var handler = new QueueMessageHandler(_ => NoMatch());

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        var act = () => sut.BindRoleToFolderAsync("/sites/team/Attachments/2026", "Team Readrs", "Read");

        await act.Should().ThrowAsync<SharePointNotFoundException>().WithMessage("*Team Readrs*EnsureGroupAsync*");
        handler.Requests.Should().ContainSingle("a typo must not create a group and grant it permissions");
    }

    [Fact]
    public async Task BindRoleToFolderAsync_WhenPrincipalIsUserLogin_ResolvesUserAndBindsAssignment()
    {
        var handler = new QueueMessageHandler(
            _ => NoMatch(),
            _ => Match(7),
            _ => SharePointContractTestHelpers.JsonResponse("{\"Id\":1073741826}"),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var sut = SharePointContractTestHelpers.CreateSecurityClient(SharePointContractTestHelpers.CreateHttpClient(handler));

        await sut.BindRoleToFolderAsync("/sites/team/Attachments/2026", "CONTOSO\\jdoe", "Read");

        handler.Requests.Should().HaveCount(5);
        handler.Requests[1].Uri.Should().Contain("siteusers?$filter=LoginName%20eq%20'i%3A0%23.w%7CCONTOSO%5Cjdoe'");
        handler.Requests[2].Uri.Should().Contain("roledefinitions/getbytype(2)");
        handler.Requests[4].Uri.Should().Contain("addroleassignment(principalid=7,roledefid=1073741826)");
    }

    [Fact]
    public async Task GetFolderRoleAssignmentsAsync_ReturnsPrincipalRoleMappings()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse("""
                {
                  "value": [
                    {
                      "PrincipalId": 55,
                      "Member": {
                        "Title": "Team Readers",
                        "LoginName": "Team Readers",
                        "PrincipalType": 8
                      },
                      "RoleDefinitionBindings": [
                        {
                          "Id": 1073741826,
                          "Name": "Read"
                        }
                      ]
                    }
                  ]
                }
                """));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var result = await sut.GetFolderRoleAssignmentsAsync("/sites/team/Attachments/2026");

        handler.Requests.Should().HaveCount(1);
        handler.Requests[0].Uri.Should().Contain("/RoleAssignments?");
        handler.Requests[0].Uri.Should().Contain("$expand=Member,RoleDefinitionBindings");

        result.Should().HaveCount(1);
        result[0].PrincipalId.Should().Be(55);
        result[0].PrincipalTitle.Should().Be("Team Readers");
        result[0].Roles.Should().ContainSingle();
        result[0].Roles[0].Name.Should().Be("Read");
    }

    [Fact]
    public async Task BindRoleToFileAsync_ResolvesPrincipalRoleAndBindsAssignment()
    {
        // Each SharePointSecurityClient instance has its own role definition cache, so no cross-test cleanup needed.

        var handler = new QueueMessageHandler(
            _ => Match(55),
            _ => SharePointContractTestHelpers.JsonResponse("{\"Id\":1073741826}"),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.BindRoleToFileAsync("/sites/team/Attachments/2026/file.txt", "Team Readers", "Read");

        handler.Requests.Should().HaveCount(4);
        handler.Requests[3].Uri.Should().Contain("GetFileByServerRelativeUrl('%2Fsites%2Fteam%2FAttachments%2F2026%2Ffile.txt')");
        handler.Requests[3].Uri.Should().Contain("addroleassignment(principalid=55,roledefid=1073741826)");
    }

    [Fact]
    public async Task RemoveRoleFromFileAsync_WhenPrincipalExists_SendsDeleteRoleAssignmentRequest()
    {
        var handler = new QueueMessageHandler(
            _ => Match(55),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.RemoveRoleFromFileAsync("/sites/team/Attachments/2026/file.txt", "Team Readers");

        handler.Requests[2].Uri.Should().Contain("GetFileByServerRelativeUrl('%2Fsites%2Fteam%2FAttachments%2F2026%2Ffile.txt')");
        handler.Requests[2].Uri.Should().Contain("roleassignments/getbyprincipalid(55)");
        handler.Requests[2].Headers["X-HTTP-Method"].Should().ContainSingle().Which.Should().Be("DELETE");
        handler.Requests[2].Headers["IF-MATCH"].Should().ContainSingle().Which.Should().Be("*");
    }

    [Fact]
    public async Task GetFileRoleAssignmentsAsync_ReturnsPrincipalRoleMappings()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse("""
                {
                  "value": [
                    {
                      "PrincipalId": 61,
                      "Member": {
                        "Title": "Team Owners",
                        "LoginName": "Team Owners",
                        "PrincipalType": 8
                      },
                      "RoleDefinitionBindings": [
                        {
                          "Id": 1073741827,
                          "Name": "Edit"
                        }
                      ]
                    }
                  ]
                }
                """));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        var result = await sut.GetFileRoleAssignmentsAsync("/sites/team/Attachments/2026/file.txt");

        handler.Requests.Should().HaveCount(1);
        handler.Requests[0].Uri.Should().Contain("GetFileByServerRelativeUrl('%2Fsites%2Fteam%2FAttachments%2F2026%2Ffile.txt')");
        handler.Requests[0].Uri.Should().Contain("/RoleAssignments?");
        handler.Requests[0].Uri.Should().Contain("$expand=Member,RoleDefinitionBindings");

        result.Should().HaveCount(1);
        result[0].PrincipalId.Should().Be(61);
        result[0].PrincipalTitle.Should().Be("Team Owners");
        result[0].Roles.Should().ContainSingle();
        result[0].Roles[0].Name.Should().Be("Edit");
    }

    [Fact]
    public async Task BreakFileInheritanceAsync_UsesFileListItemEndpointWithDigest()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.BreakFileInheritanceAsync("/sites/team/Attachments/2026/report.xlsx", copyRoleAssignments: false);

        handler.Requests[1].Uri.Should().Contain("GetFileByServerRelativeUrl('%2Fsites%2Fteam%2FAttachments%2F2026%2Freport.xlsx')");
        handler.Requests[1].Uri.Should().Contain("breakroleinheritance(copyRoleAssignments=false,clearSubscopes=false)");
        handler.Requests[1].Headers["X-RequestDigest"].Should().ContainSingle().Which.Should().Be("digest-1");
    }

    [Fact]
    public async Task ResetFileInheritanceAsync_UsesFileResetEndpoint()
    {
        var handler = new QueueMessageHandler(
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.ResetFileInheritanceAsync("/sites/team/Attachments/2026/report.xlsx");

        handler.Requests[1].Uri.Should().Contain("GetFileByServerRelativeUrl('%2Fsites%2Fteam%2FAttachments%2F2026%2Freport.xlsx')");
        handler.Requests[1].Uri.Should().Contain("resetroleinheritance");
        handler.Requests[1].Headers["X-RequestDigest"].Should().ContainSingle().Which.Should().Be("digest-1");
    }

    [Fact]
    public async Task RemoveRoleFromFolderAsync_WhenGroupDoesNotExist_DoesNothing()
    {
        var handler = new QueueMessageHandler(_ => NoMatch());

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.RemoveRoleFromFolderAsync("/sites/team/Attachments/2026", "Missing Group");

        handler.Requests.Should().HaveCount(1);
    }

    [Fact]
    public async Task RemoveRoleFromFolderAsync_WhenGroupExists_SendsDeleteRoleAssignmentRequest()
    {
        var handler = new QueueMessageHandler(
            _ => Match(55),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.RemoveRoleFromFolderAsync("/sites/team/Attachments/2026", "Team Readers");

        handler.Requests[2].Uri.Should().Contain("roleassignments/getbyprincipalid(55)");
        handler.Requests[2].Headers["X-HTTP-Method"].Should().ContainSingle().Which.Should().Be("DELETE");
        handler.Requests[2].Headers["IF-MATCH"].Should().ContainSingle().Which.Should().Be("*");
    }

    [Fact]
    public async Task DeleteGroupAsync_WhenGroupExists_UsesRemoveById()
    {
        var handler = new QueueMessageHandler(
            _ => Match(88),
            _ => SharePointContractTestHelpers.JsonResponse(Digest),
            _ => new HttpResponseMessage(HttpStatusCode.OK));

        var client = SharePointContractTestHelpers.CreateHttpClient(handler);
        var sut = SharePointContractTestHelpers.CreateSecurityClient(client);

        await sut.DeleteGroupAsync("Team Readers");

        handler.Requests[2].Uri.Should().Contain("sitegroups/removebyid(88)");
    }
}


