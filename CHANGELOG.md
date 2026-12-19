# Changelog

## Unreleased

- Remove all company and infrastructure data from the scripts and docs. Real values are now `REPLACE_...` placeholders.
- Add `README.md`, `CHANGELOG.md` and `.gitignore`.
- Delete old logs and state files. Rewrite the git history of the old-version repos.

## v4

- Build the contacts once in a master Public Folder. Copy them to each mailbox with EWS `CreateItems`.
- Add the Incremental mode. It handles only the changed and deleted contacts, using `sync_state.json`.
- Add the FullRefresh mode.
- Add retry logic for EWS throttling.
- Delete removed contacts in the mailboxes without a full republish.

## v3

- Create every contact in the Public Folder and in each mailbox. Load is about M x N create requests.
- Sort contacts by surname, with a priority prefix first.

## v2

- Add improvements to v1. The old script is in `Old versions/…/old/`.

## v1

- First version. It syncs AD contacts to mailboxes.
