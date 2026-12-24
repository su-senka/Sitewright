# Safe automation

SharePoint Server has no transactions. A script that stops halfway leaves half the changes in place, and some changes can't be undone at all. These rules keep mistakes recoverable.

## Plan first

- Run `PlanGroupMembershipSyncAsync` before `SyncGroupMembershipAsync`. It returns the same `ToAdd`, `ToRemove` and `Unchanged` lists without changing the group. Log the plan, or stop when `ToRemove` is larger than you expect.
- Sync compares members by user id, not by login text, so `jdoe@contoso.com` and `i:0#.w|contoso\jdoe` count as one person. It still removes everyone you don't list, including AD groups and `SHAREPOINT\system` if they are members. Read the plan.

## Prefer recoverable calls

- File and folder `DeleteAsync` move items to the site recycle bin and return the recycle bin id. There is no permanent delete in the library yet, on purpose.
- `BreakInheritanceAsync` leaves children's unique permissions alone unless you pass `clearSubscopes: true`. With `true`, child items lose their own permissions, and there is no undo.
- Granting a role never creates a group. A typo in a group name throws `SharePointNotFoundException` instead of creating a new group with that name.
- A chunked upload over an existing file keeps the old content until the upload finishes. With `Overwrite = false` it refuses to start when the file exists.

## Know which calls are safe to repeat

| Call | Safe to repeat? |
| --- | --- |
| Reads (`Get…`, `Exists…`, `Download…`) | Yes |
| `EnsureFolderPathAsync`, folder `CreateAsync`, `EnsureGroupAsync`, `EnsureUserAsync` | Yes: they tolerate "already exists" |
| `AddUsersToGroupAsync`, `RemoveUsersFromGroupAsync`, `DeleteGroupAsync`, folder `DeleteAsync` | Yes: they tolerate "already a member" or "already gone" |
| `SyncGroupMembershipAsync` | Yes: a second run finds nothing to change |
| `UpdateMetadataAsync`, `BreakInheritanceAsync`, `ResetInheritanceAsync` | Yes, with the same arguments. On a versioned library, each metadata update can add a version |
| `UploadAsync`, `UploadChunkedAsync` with `Overwrite = true` | Yes, but each run can create a new version |
| `BindRoleTo…Async` | Probably: binding the same role twice is expected to be harmless, but this hasn't been confirmed on a farm. Check the assignments afterwards |
| `CheckInAsync`, `CopyAsync`, `MoveAsync`, `RenameAsync`, file `DeleteAsync` | No: a repeat fails or changes something else |

The library retries only one thing by itself: a write rejected because the form digest went stale. If you add a resilience handler for other retries, limit it to the calls marked "Yes" above. Never retry streamed uploads; the stream is already consumed.

## Test against a scratch area

Run new automation against a scratch folder and a scratch group first. The sample's `smoke` command shows the pattern: create everything under one timestamped folder and one group, and delete both at the end.
