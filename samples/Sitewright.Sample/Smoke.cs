using System.Security.Cryptography;
using Microsoft.Extensions.DependencyInjection;
using Sitewright.Abstractions;

/// <summary>
/// Runs every client operation against a scratch folder and a scratch site group, then cleans up. Run it with
/// SP_RECORD_DIR set to capture what the farm returns, scrub the recordings, and attach them to an issue.
/// </summary>
/// <remarks>
/// Needs an account that can create folders and files in the library, and create site groups and manage permissions on
/// the site (Full Control, or a site owner). Everything it creates is recycled or deleted at the end; deleted files and
/// folders stay in the site recycle bin.
/// </remarks>
internal static class Smoke
{
    private static int _passed;
    private static readonly List<string> Failed = [];

    public static async Task<int> RunAsync(IServiceProvider provider, string library)
    {
        var site = provider.GetRequiredService<ISharePointSiteClient>();
        var folders = provider.GetRequiredService<ISharePointFolderClient>();
        var files = provider.GetRequiredService<ISharePointFileClient>();
        var security = provider.GetRequiredService<ISharePointSecurityClient>();

        var stamp = DateTime.UtcNow.ToString("yyyyMMddHHmmss");
        var root = $"{library.TrimEnd('/')}/sitewright-smoke-{stamp}";
        var sub = $"{root}/sub";
        var deeper = $"{sub}/deeper";
        var secured = $"{root}/secured";
        var group = $"sitewright-smoke-{stamp}";
        var file = $"{root}/hello.txt";
        var big = $"{root}/chunked.bin";
        var groupCreated = false;
        var me = "";

        Console.WriteLine($"Scratch folder: {root}");
        Console.WriteLine($"Scratch group:  {group}");
        Console.WriteLine();

        try
        {
            await Step("site: current user", async () =>
            {
                var user = await site.GetCurrentUserAsync();
                me = user.LoginName;
                Console.WriteLine($"        {user.LoginName}{(user.IsSiteAdmin ? ", site admin" : "")}");
            });
            await Step("site: web info and build", async () =>
            {
                var web = await site.GetWebInfoAsync();
                Console.WriteLine($"        {web.ProductName ?? "unknown product"}{(web.FeatureUpdate is { } update ? " " + update : "")} ({web.ServerVersion ?? "no version header"})");
            });

            // Folders
            await Step("folder: ensure a three-level path", () => folders.EnsureFolderPathAsync(deeper));
            await Step("folder: ensure the same path again", () => folders.EnsureFolderPathAsync(deeper));
            await Step("folder: exists", async () => Check(await folders.ExistsAsync(root), "root folder not found"));
            await Step("folder: missing folder does not exist", async () => Check(!await folders.ExistsAsync($"{root}/missing"), "missing folder reported as existing"));
            await Step("folder: create", () => folders.CreateAsync(secured));
            await Step("folder: create again (conflict tolerated)", () => folders.CreateAsync(secured));
            await Step("folder: list subfolders", async () =>
            {
                var names = (await folders.GetFoldersAsync(root)).Select(f => f.Name).ToList();
                Check(names.Contains("sub") && names.Contains("secured"), $"got [{string.Join(", ", names)}]");
            });

            // Files: simple upload, metadata, download
            var hello = "hello from sitewright smoke\n"u8.ToArray();
            await Step("file: upload", () => Upload(files, root, "hello.txt", hello, overwrite: true));
            await Step("file: upload over it with Overwrite=false fails", () => ExpectError<SharePointException>(
                () => Upload(files, root, "hello.txt", hello, overwrite: false)));
            await Step("file: exists", async () => Check(await files.ExistsAsync(file), "uploaded file not found"));
            await Step("file: missing file does not exist", async () => Check(!await files.ExistsAsync($"{root}/missing.txt"), "missing file reported as existing"));
            await Step("file: download matches", async () => Check(Hash(await Download(files, file)) == Hash(hello), "content differs"));
            await Step("file: download a missing file fails with not found", () => ExpectError<SharePointNotFoundException>(
                () => Download(files, $"{root}/missing.txt")));
            await Step("file: web URL", async () => Console.WriteLine($"        {await files.GetFileWebUrlAsync(file)}"));
            await Step("file: update Title", () => files.UpdateMetadataAsync(file, new Dictionary<string, object?> { ["Title"] = "Smoke title" }));
            await Step("file: read Title back", async () =>
            {
                var title = await files.GetMetadataValueAsync<string>(file, "Title");
                Check(title == "Smoke title", $"got '{title}'");
            });
            await Step("file: metadata of a missing file is null", async () =>
                Check(await files.TryGetMetadataAsync($"{root}/missing.txt", ["Title"]) is null, "expected null"));

            // Chunked uploads
            var first = RandomNumberGenerator.GetBytes(2_500_000);
            var second = RandomNumberGenerator.GetBytes(1_700_000);
            await Step("chunked: new file in 3 chunks", async () =>
            {
                await UploadChunked(files, root, "chunked.bin", first, overwrite: true);
                Check(Hash(await Download(files, big)) == Hash(first), "content differs");
            });
            await Step("chunked: overwrite existing file", async () =>
            {
                await UploadChunked(files, root, "chunked.bin", second, overwrite: true);
                Check(Hash(await Download(files, big)) == Hash(second), "content differs");
            });
            await Step("chunked: Overwrite=false on existing file fails and keeps it", async () =>
            {
                await ExpectError<SharePointException>(() => UploadChunked(files, root, "chunked.bin", first, overwrite: false));
                Check(Hash(await Download(files, big)) == Hash(second), "the existing file was changed");
            });

            // Versioning
            await Step("versions: check out", () => files.CheckOutAsync(file));
            await Step("versions: check in (major)", () => files.CheckInAsync(file, "smoke", SharePointCheckInType.MajorCheckIn));
            await Step("versions: list", async () =>
            {
                var versions = await files.GetVersionsAsync(file);
                Console.WriteLine($"        {versions.Count} earlier version(s)");
            });
            await Step("versions: check out and undo", async () =>
            {
                await files.CheckOutAsync(file);
                await files.UndoCheckOutAsync(file);
            });

            // Copy, move, rename
            await Step("file: copy", () => files.CopyAsync(file, sub, "copy.txt"));
            await Step("file: move", () => files.MoveAsync($"{sub}/copy.txt", deeper, "moved.txt"));
            await Step("file: rename", () => files.RenameAsync($"{deeper}/moved.txt", "renamed.txt"));
            await Step("file: list folder", async () =>
            {
                var names = (await folders.GetFilesAsync(deeper)).Select(f => f.Name).ToList();
                Check(names.SequenceEqual(["renamed.txt"]), $"got [{string.Join(", ", names)}]");
            });

            // Groups and users
            await Step("group: create", async () =>
            {
                await security.EnsureGroupAsync(group, "Created by the Sitewright smoke test. Safe to delete.");
                groupCreated = true;
            });
            await Step("group: ensure again returns the same id", async () =>
                Check(await security.EnsureGroupAsync(group) == await security.EnsureGroupAsync(group), "ids differ"));
            await Step("user: ensure current user", async () => Console.WriteLine($"        id {await security.EnsureUserAsync(me)}"));
            await Step("group: add current user", () => security.AddUsersToGroupAsync(group, [me]));
            await Step("group: members include current user", async () =>
            {
                var members = await security.GetGroupMembersAsync(group);
                Check(members.Contains(me, StringComparer.OrdinalIgnoreCase), $"got [{string.Join(", ", members)}]");
            });
            await Step("group: plan with the same members is empty", async () =>
                Check((await security.PlanGroupMembershipSyncAsync(group, [me])).IsEmpty, "plan is not empty"));
            await Step("group: plan with no members removes current user", async () =>
                Check((await security.PlanGroupMembershipSyncAsync(group, [])).ToRemove.Count == 1, "expected one removal"));
            await Step("group: remove current user", () => security.RemoveUsersFromGroupAsync(group, [me]));
            await Step("group: sync adds current user back", async () =>
                Check((await security.SyncGroupMembershipAsync(group, [me])).ToAdd.Count == 1, "expected one addition"));

            // Folder permissions
            await Step("perm: break folder inheritance", () => security.BreakInheritanceAsync(secured, copyRoleAssignments: true));
            await Step("perm: grant Read on folder", () => security.BindRoleToFolderAsync(secured, group, "Read"));
            await Step("perm: folder assignments include group", async () =>
                Check((await security.GetFolderRoleAssignmentsAsync(secured)).Any(a => a.PrincipalTitle == group || a.PrincipalLoginName == group), "group not found"));
            await Step("perm: remove role from folder", () => security.RemoveRoleFromFolderAsync(secured, group));
            await Step("perm: grant to a missing group fails with not found", () => ExpectError<SharePointNotFoundException>(
                () => security.BindRoleToFolderAsync(secured, group + "-missing", "Read")));
            await Step("perm: reset folder inheritance", () => security.ResetInheritanceAsync(secured));

            // File permissions
            await Step("perm: break file inheritance", () => security.BreakFileInheritanceAsync(file, copyRoleAssignments: true));
            await Step("perm: grant Read on file", () => security.BindRoleToFileAsync(file, group, "Read"));
            await Step("perm: file assignments include group", async () =>
                Check((await security.GetFileRoleAssignmentsAsync(file)).Any(a => a.PrincipalTitle == group || a.PrincipalLoginName == group), "group not found"));
            await Step("perm: remove role from file", () => security.RemoveRoleFromFileAsync(file, group));
            await Step("perm: reset file inheritance", () => security.ResetFileInheritanceAsync(file));

            // Delete to the recycle bin
            await Step("file: delete to recycle bin", async () => Console.WriteLine($"        recycle bin id {await files.DeleteAsync($"{deeper}/renamed.txt")}"));
            await Step("file: deleted file is gone", async () => Check(!await files.ExistsAsync($"{deeper}/renamed.txt"), "file still exists"));
        }
        finally
        {
            Console.WriteLine();
            await Step("cleanup: delete scratch folder to recycle bin", async () => Console.WriteLine($"        recycle bin id {await folders.DeleteAsync(root)}"));
            if (groupCreated)
                await Step("cleanup: delete scratch group", () => security.DeleteGroupAsync(group));
        }

        Console.WriteLine();
        Console.WriteLine($"{_passed} passed, {Failed.Count} failed.");
        foreach (var name in Failed)
            Console.WriteLine($"  failed: {name}");

        if (Environment.GetEnvironmentVariable("SP_RECORD_DIR") is not { Length: > 0 })
            Console.WriteLine("Set SP_RECORD_DIR to record this run, then run 'scrub' on the recordings before sharing them.");

        return Failed.Count == 0 ? 0 : 1;
    }

    private static async Task Step(string name, Func<Task> action)
    {
        Console.Write($"  {name} ... ");
        try
        {
            await action();
            _passed++;
            Console.WriteLine("ok");
        }
        catch (Exception ex)
        {
            Failed.Add(name);
            Console.WriteLine("FAILED");
            Console.WriteLine($"        {ex.GetType().Name}: {ex.Message}");
            if (ex is SharePointException { CorrelationId: { } correlation })
                Console.WriteLine($"        SPRequestGuid {correlation}");
        }
    }

    private static void Check(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException(message);
    }

    private static async Task ExpectError<TException>(Func<Task> action) where TException : Exception
    {
        try
        {
            await action();
        }
        catch (TException ex)
        {
            Console.Write($"({ex.GetType().Name}) ");
            return;
        }

        throw new InvalidOperationException($"expected {typeof(TException).Name}, but the call succeeded");
    }

    private static async Task Upload(ISharePointFileClient files, string folder, string name, byte[] content, bool overwrite)
    {
        using var stream = new MemoryStream(content);
        await files.UploadAsync(new UploadFileRequest(folder, name, stream, "text/plain", overwrite));
    }

    private static async Task UploadChunked(ISharePointFileClient files, string folder, string name, byte[] content, bool overwrite)
    {
        using var stream = new MemoryStream(content);
        await files.UploadChunkedAsync(new UploadFileRequest(folder, name, stream, Overwrite: overwrite), chunkSizeBytes: 1024 * 1024);
    }

    private static async Task<byte[]> Download(ISharePointFileClient files, string url)
    {
        await using var download = await files.DownloadAsync(url);
        using var buffer = new MemoryStream();
        await download.Content.CopyToAsync(buffer);
        return buffer.ToArray();
    }

    private static string Hash(byte[] content) => Convert.ToHexString(SHA256.HashData(content));
}
