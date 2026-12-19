# Exchange 2016 Address Book Sync

A PowerShell script that builds one company address book from Active Directory (AD). It copies the contacts into Exchange 2016 mailboxes. The sync goes one way, from one source to many mailboxes.

> **Warning:** The script creates, changes and deletes contacts in many mailboxes. Always test with `-TestMode` first.

## Files

| File | Purpose |
|------|---------|
| `exchange2016_addressbook_sync.ps1` | The sync script (version 4) |
| `area_code_mapping.txt` | Maps phone area codes to short codes. Format: `areaCode=CODE`. |
| `sync_state.json` | Run state. The script creates it. It contains real data. Do not commit it. |
| `CHANGELOG.md` | List of changes |

## How it works

1. The script reads the members of the AD **source group**. It makes one contact for each member, with photo.
2. It writes the contacts to a master folder in a Public Folder.
3. It copies the contacts to the Contacts folder of each mailbox in the AD **target group**. It uses EWS (Exchange Web Services) with ApplicationImpersonation.
4. It saves the item IDs and fingerprints in `sync_state.json`. The next run uses them to find changes.

## Requirements

- A Windows host with the Exchange 2016 Management Shell.
- The Active Directory PowerShell module.
- `Microsoft.Exchange.WebServices.dll` (EWS Managed API).
- A service account that can read the AD groups, write to the Public Folder, and use **ApplicationImpersonation** on all target mailboxes.

## Configuration

Edit the block `CONFIGURATION` at the top of the script. Replace each `REPLACE_...` value before the first run:

| Placeholder | Meaning |
|-------------|---------|
| `REPLACE_CONTACT_SOURCE_AD_GROUP_DN` | DN of the AD group with the source users |
| `REPLACE_MAILBOX_TARGET_AD_GROUP_DN` | DN of the AD group whose mailboxes get the contacts |
| `REPLACE_TEST_AD_GROUP_DN` | DN of the AD group for tests |
| `REPLACE_PUBLIC_FOLDER_MAILBOX_NAME` | Name of the Public Folder mailbox |
| `REPLACE_EXCHANGE_INSTALL_PATH` | Exchange install path on the server |

You can also change the company subfolder name (`ExampleCorp`), the sort prefix, the log folder (`C:\temp`) and the EWS URL.

## Run

| Parameter | Effect |
|-----------|--------|
| *(none)* | **Incremental** sync. It handles only the changes since the last run. |
| `-SyncMode FullRefresh` | It rebuilds the master folder and all target mailboxes. |
| `-TestMode` | It writes only to the mailboxes of the test group. |

```powershell
.\exchange2016_addressbook_sync.ps1                         # daily run
.\exchange2016_addressbook_sync.ps1 -TestMode               # test group only
.\exchange2016_addressbook_sync.ps1 -SyncMode FullRefresh   # full rebuild
```

Run FullRefresh one time for the first setup. Then use Incremental mode in a daily scheduled task.

## Logs and state

- The script writes logs to `C:\temp\exchange_sync_YYYYMMDD_HHmmss.log`. The end of each log shows the EWS statistics.
- If `sync_state.json` is damaged, the script starts with an empty state. Then run a FullRefresh.

## Notes

- The target mailboxes must be on-premises Exchange 2016. Exchange Online mailboxes are not supported.
- This repository contains no company data. All real values are `REPLACE_...` placeholders.
- The folder `Old versions/` holds earlier versions and a longer guide. It is not part of this repository.
