# macOS TCC recovery for Zotero -> Word automation

## Symptom

On macOS, Microsoft Word may show the Zotero ribbon while Refresh, Add/Edit Citation, or Add/Edit Bibliography has no effect. Zotero may show its native missing-permission warning. Full Disk Access for Word and Zotero does not grant the separate Apple Events permission.

## Evidence-first diagnosis

1. Test the real Zotero ribbon route on a disposable copy.
2. Inspect System Settings -> Privacy & Security -> Automation -> Zotero -> Microsoft Word.
3. Treat a Terminal-to-Word `osascript` `-1743` result as evidence about the Terminal sender only.
4. A valid route must produce genuine `ZOTERO_ITEM` and `ZOTERO_BIBL` fields; a visible ribbon or plain bibliography text is insufficient.

## Authorized application-order retry

Before database recovery, use the user's authorized application-order retry when the actual symptom is a Zotero→Word Automation denial. One coordinator handles the shared applications and preserves existing documents and in-flight operations before attempting a normal close:

1. Close Word and Zotero at their confirmed safe boundary.
2. Start Word first, then Zotero.
3. Invoke Zotero Add/Edit Citation from Word on the task's safe copy. If macOS presents the corresponding Automation authorization dialog, accept it through the authorized native automation route.
4. Verify the completed citation operation, save, close, reopen, and inspect real fields and displayed results.

This order is the user's supplied recovery procedure; the current maintenance run has not reproduced an Automation denial and has not verified this retry as a new successful recovery. Do not manufacture a denial, reset permissions for a test, or ask the user to repeat authorization already granted. A dialog granting Word access to a particular file is a different permission boundary. A missing profile, `-1712` timeout or macro return alone does not establish TCC failure.

## Last-resort per-user database recovery

If a targeted command such as `tccutil reset AppleEvents org.zotero.zotero` fails, the per-user TCC database may be stale, permission-corrupted, or inconsistent. Preserve a backup and record the operation before using the manual recovery documented by the user:

```text
~/Library/Application Support/com.apple.TCC/TCC.db
```

With Word and Zotero closed, move the user-level `TCC.db` to a dated backup/trash location, restart macOS, and re-authorize only required Automation entries. This is a last-resort local recovery, not an automatic pipeline step: it can clear unrelated privacy grants and must never be performed without a rollback copy. Re-test Zotero -> Word after restart.

A successful recovery proves that rebuilding TCC resolved the local failure; it does not by itself prove database corruption or establish a universal fix for every Mac.

## Fresh post-recovery evidence (2026-09-14)

After the user completed the per-user TCC rebuild and Word/Zotero controls were visible, a second agent-driven test used the R6 dissertation safe copy and the native Zotero ribbon. Selecting a manual parenthetical citation and invoking **Add/Edit Citation** produced Zotero's native "更新文件时遇到一个错误" dialog. The trial document was closed without saving; the on-disk copy remained `ZOTERO_ITEM=8`, `ZOTERO_BIBL=1`, with no `{Citation}` placeholder. This is a fresh Zotero-to-Word result, distinct from a Terminal `-1743` probe, and it keeps the real citation-conversion gate `INCOMPLETE` until a picker selection and saved field-count increase are independently verified.

### Live citation cleanup gate

A field-count pass is not sufficient for delivery. Audit `duplicate_uri_keys` and every live citation's `dontUpdate` property, then run the native Zotero refresh and inspect the saved/reopened visible result. If the instruction JSON is corrected but Word retains a stale visible citation, treat the native update as failed; do not replace cached `w:t` text or claim a text substitution is a live Zotero edit.

## Scriptable native route

Use Word AppleScript `find object of selection` to select an exact author-year string before invoking Zotero. The correct Word VBA launcher syntax is `run VB macro macro name "ZoteroAddEditCitation"`; the shorter `run VB macro "..."` form is invalid. A successful AppleScript return, or an HTTP 200 response from Zotero's integration endpoint, is only a trigger. Keep Word open, observe the native Zotero dialog, save, close, reopen, and count live fields from OOXML. Do not use OOXML field fabrication or plain-text replacement.

The 2026-09-14 R6 retry selected `Li et al., 2023` successfully and received `macro-ok`, but no completed Zotero picker/update was observed. The alternate native request produced Zotero's update-error dialog. The saved copy therefore remains incomplete (`ZOTERO_ITEM=11`, `ZOTERO_BIBL=1`, `ZOTERO_TEMP=0`, `{Citation}=0`).

## Verified bibliography creation after TCC rebuild (2026-09-14)

On the subsequent R7 safe copy, the script-driven Word route removed the two static bibliography blocks, retained the heading, and ran `ZoteroAddEditBibliography` followed by `ZoteroRefresh`. Word save/close/reopen preserved a genuine `ZOTERO_BIBL` field: `real ITEM=11`, `real BIBL=1`, `TEMP=0`, no fake bibliography text, and no manual numbered references. The final Word PDF showed one visible bibliography. This proves the native bibliography-creation route is usable after the local TCC rebuild; it does not prove that every existing citation display is clean or that PDF/NLM/A5 acceptance is complete. Always verify the saved/reopened DOCX with a real-field auditor and inspect the Word PDF.

## Table alignment authority

For the RUC doctoral profile, every table paragraph must have `firstLine=0` and `hanging=0`. Han or mixed text is left-aligned; content consisting only of Latin letters, digits, formulas, dates, or intervals is right-aligned, including headers. This explicit project rule supersedes historical opposite-direction reports.

## Distinguishing transient macOS EPERM and symlinked Documents paths from persistent TCC denial

Folder permissions (`System Settings -> Privacy & Security -> Files and Folders -> Documents Folder` and `Full Disk Access`) apply to the root GUI host application in the process chain (for example, `cmux.app` or `Terminal.app` hosting the CLI session) and cover every symlink target resolving inside `~/Documents`.

Before reporting a folder-permission (`TCC`) block to the user:

1. **Resolve symlinks first**: run `ls -ld` / `realpath` on failing paths (such as `~/.local/state/...` symlinks pointing into `~/Documents/...`) so a single transient error in one protected directory is not misdiagnosed as multi-subsystem permission loss.
2. **Check same-session read history and perform spaced read-only retries**: if the same host process chain already opened files under `~/Documents` earlier in the session, a single `Operation not permitted` (`EPERM`) is typically transient file contention (for example, background APFS transparent compression, Spotlight/FSEvents indexing, or atomic replacement), not an unchecked System Settings toggle. Perform 1–2 spaced read-only retries (`1–3 s` apart) on the sanctioned path without routing through another host application or touching TCC databases.
3. **Report only persistent denials**: continue normal execution when the retry succeeds. Report a macOS folder-permission block—naming the exact root host application—only when the host application has never opened the protected folder or 3 spaced read-only checks consistently return `EPERM`.

## Acceptance after recovery

On a safe copy, run Zotero Refresh and Add/Edit Bibliography, save, reopen, count live fields, export through Microsoft Word, and rerun content/NLM and RUC visual gates. Do not mark the thesis complete until post-insertion gates pass.
