# AVNI PAUSE — Research and Design v0.1

**Request:** REQ-PAUSE-03-12-2026-01 (provisional ID; enter it in the AVNI request ledger)
**Date:** 03-12-2026
**Owner:** Ravi (decisions) · Claude (engineering foreman)
**Status:** PROPOSED. Nothing is built, installed or tested yet. The earlier Hibernate version is SUPERSEDED.

---

## 0. CEO summary

1. **What AVNI PAUSE is.** A `.pau` file saves your working environment, the same way `.xlsx` saves a workbook. You click PAUSE and save `Ravi1.pau`. You shut down normally. Days later you double-click `Ravi1.pau` and your apps, files, tabs, chats and window layout come back. You can keep many pause files: `IIMK.pau`, `Sehgal.pau`, `AVNI.pau`, and so on. Each one opens on its own.
2. **What it is not.** It is not Hibernate. It does not switch off the PC. It needs no `hiberfil.sys` and reserves no disk space.
3. **The honest limit.** Windows has no public tool that freezes any running program into a file and brings it back after a normal shutdown. Hibernate does this only for the whole machine, into one file, and only until the next start. So AVNI PAUSE saves *what each app is doing*: which file, which sheet and cell, which tab, which chat, which folder, which job step. It does not save the raw memory of each program. This is how `.docx` works too: it stores the document, not Word's memory.
4. **Where we can be exact.** AVNI's own engines and jobs can be made to resume exactly at the last completed step, because we control their code. AI agent sessions can be reopened at the same conversation, and they will **never** re-run a job by themselves.
5. **One option for later.** Only a virtual machine (VM) can save the exact memory of every program into a file that survives shutdown. That is a much heavier route (many GB per pause). It is listed as a later research phase, not the main design.

---

## 1. Hibernate vs AVNI PAUSE

| | Windows Hibernate (the wrong build) | AVNI PAUSE (this design) |
|---|---|---|
| What is saved | All of RAM, the whole machine | Each app's working state, as data |
| Where | One fixed `C:\hiberfil.sys` (68 GB on this PC) | A small `.pau` file per pause point, plus an optional store for big items |
| How many | One. It is used up at the next start | As many as you like, kept for days or months |
| Normal shutdown allowed? | No. Shutdown throws the state away | Yes. That is the whole point |
| Open on demand | No, only at power-on | Yes. Double-click the `.pau` file |
| Disk reserved | Yes, always | None |
| Exactness | Exact, for one session only | Exact for documents, tabs, chats, layout and AVNI jobs. Partial for the in-memory state of other apps |

---

## 2. Research findings

| # | Area | Finding | What it means for AVNI PAUSE |
|---|---|---|---|
| R1 | Process checkpointing | Linux has CRIU, which can freeze a process to files. Windows has no public equivalent for normal desktop apps. | We cannot freeze arbitrary Windows programs. We capture their state through each app's own doors (files, automation, session data). |
| R2 | Hibernate | Saves all of RAM into one `hiberfil.sys`. It is read once, at the next power-on. | It cannot give multiple independent pause files. Not used. |
| R3 | Windows recovery APIs (Restart Manager, `RegisterApplicationRestart`, application recovery) | They only work when the app itself takes part. Office does; many apps do not. | Useful for Office. Not a general answer. |
| R4 | Window and layout APIs (`EnumWindows`, `GetWindowPlacement`, `SetWindowPlacement`, monitor list) | Documented and reliable for normal windows. Windows of admin-level apps cannot be read from a normal-level app. | Window position, size and state can be restored well for the apps we reopen. |
| R5 | Virtual desktops | `IVirtualDesktopManager` (documented) tells which desktop a window is on, and can move windows. Creating and naming desktops needs an undocumented interface that changes between Windows builds. | Reading: reliable. Recreating desktops: possible, but tested per Windows build. |
| R6 | Chrome / Edge | Since Chrome 136, the remote-debugging switch no longer works on your normal profile. It was blocked to stop cookie theft. Chrome keeps its own session files, in an undocumented format. | Best route: a small AVNI companion browser extension that uses Chrome's official tabs, windows and tab-group APIs. Fallback: read the session files. |
| R7 | Excel / Word / PowerPoint | Office can be driven by COM automation from outside. Excel and PowerPoint have `SaveCopyAs`, which writes a copy of an unsaved file without changing the open file or its unsaved flag. Word has no `SaveCopyAs`; it can export the document's content (`Range.ExportFragment`). | Open files, sheet, cell, cursor and scroll can be saved. Unsaved changes can be saved as a side copy. Undo history cannot. |
| R8 | File Explorer | `Shell.Application.Windows()` lists open folder windows with their paths. Whether each Windows 11 tab appears separately is NOT MEASURED. There is no documented way to open folders into tabs. | Folders: restorable. Tab grouping: expected partial, to be measured. |
| R9 | Terminals | No official API gives the current folder of another program's shell. PowerShell already keeps command history in a file. Windows Terminal can save its tab layout, and newer versions can restore screen text (opt-in). | Best route: a tiny opt-in AVNI prompt hook that records the current folder. A running command cannot be frozen. |
| R10 | Claude Code (CLI) | Each session is saved as a transcript in `%USERPROFILE%\.claude\projects\`. `claude --resume <session id>` continues it. | Conversation: restorable. A turn that was running is not re-run (see section 5). |
| R11 | Codex CLI | Sessions are saved as JSONL under `%USERPROFILE%\.codex\sessions`. `codex resume <id>` continues one. | Same as Claude Code. |
| R12 | Antigravity | Community reports say conversations live locally under `%USERPROFILE%\.gemini\antigravity` (or `antigravity-ide`, by version), as `.pb` or SQLite files, with the history list in the IDE's `state.vscdb`. Not documented by Google. Users report history lost after updates. | Workspace and editor tabs: restorable (VS Code family). Agent chat: reopen where the app shows it. AVNI PAUSE can keep a hashed backup of these folders. NOT MEASURED on your PC. |
| R13 | ChatGPT / Gemini / claude.ai | Conversations are stored on the service. Each has its own web address. | Reopening the address restores the chat. An answer that was being written, and unsent typed text, need the browser extension. |
| R14 | Python and long jobs | No Windows checkpoint for a running Python process. Jobs that save their own progress at safe points can resume. | AVNI jobs get a small checkpoint contract. Other running scripts are reported as "cannot be restored — finish or stop before pausing". |
| R15 | File transfers | `robocopy /Z` can restart a copy. Explorer's copy dialog cannot be saved. | AVNI-managed transfers resume from verified progress. Explorer copies get a warning. |
| R16 | Exact full-machine state | A Hyper-V VM can be saved to files and resumed after the host shuts down. | Possible "exact tier" for a dedicated AVNI work VM. Heavy. Later research only. |

Sources for the web-checked findings are listed in section 14.

---

## 3. Restoration classes

| Class | Meaning | Example |
|---|---|---|
| **FULL** | What you saw at pause is back, within a stated tolerance. | Excel file open at the same sheet and cell; Chrome tabs in the same groups. |
| **PARTIAL** | The app, file, tab or chat is back, but some in-memory detail is lost. AVNI PAUSE lists what is lost. | Word document back with your unsaved text, but no undo history. |
| **UNSUPPORTED** | Cannot be restored. AVNI PAUSE warns **before** saving, so you can finish or save it first. | A running Python script that does not use AVNI checkpoints; an Explorer copy in progress. |

Every class below is **proposed**. Each becomes **measured** only after the probe and the controlled test on SEHGAL-PC.

---

## 4. Classification of each component

| Component | How it is captured | How it is restored | Class (proposed) | What is lost |
|---|---|---|---|---|
| Window layout | `EnumWindows`, `GetWindowPlacement`, monitor list | Place each window after its app opens (`SetWindowPlacement`); re-map if monitors differ | FULL (same monitors) / PARTIAL (other monitors) | Exact position when monitors change |
| Virtual desktops | `IVirtualDesktopManager.GetWindowDesktopId`; desktop names from the registry | Recreate desktops and move windows (build-specific interface) | PARTIAL | May break after a Windows update until re-tested |
| Chrome / Edge | Companion extension: windows, tabs, order, pinned, tab groups (name, colour, collapsed), active tab, profile | Extension recreates them in the same profile | FULL for structure; PARTIAL for page details | Typed form text, scroll and video position (extension can save scroll and drafts where allowed). Incognito is never saved |
| Chrome / Edge (no extension) | Read Chrome's own session files | Open the same URLs per window | PARTIAL | Groups and order may be imperfect |
| Excel | COM: each open workbook, sheet, active cell, selection, scroll, zoom, window; unsaved ones via `SaveCopyAs` into the pause | Open the original if unchanged since pause; else open the saved copy beside it; select sheet, cell, scroll | FULL for files and position; unsaved changes kept as a copy | Undo history. A never-saved `Book1` comes back as a named file. A cell in edit mode blocks capture until Enter or Esc |
| Word | COM: each document, cursor, scroll; unsaved ones via content export | Open the original or the saved copy; place the cursor | FULL for saved files; PARTIAL for unsaved changes | Undo history; some layout details of unsaved content (to be measured) |
| PowerPoint | COM; `SaveCopyAs` | As Excel | FULL / copy for unsaved | Undo history |
| File Explorer | `Shell.Application.Windows()` paths | Open each folder; place the window | FULL for folders; PARTIAL for tabs | Tab grouping (to be measured) |
| PowerShell / CMD / Windows Terminal | Opt-in prompt hook records the current folder; PowerShell history file | New terminal tabs in the same folders | FULL for folders and PowerShell history (with hook); PARTIAL without | A command that was running; CMD history (memory only); screen text unless Terminal's own restore is on |
| Claude Code CLI | Session id, folder, run state from the transcript | Terminal in the same folder, `claude --resume <id>`. Never sends a message | FULL for the conversation | A turn that was running is shown as interrupted, not re-run |
| Claude desktop / claude.ai | Chat address, project | Reopen the address | FULL for the conversation | Unsent typed text (extension can save it) |
| Claude cloud sessions | Session address | Reopen the address | FULL for viewing | Cloud work keeps running while your PC is off; it is not paused |
| Codex CLI | Session id, folder | `codex resume <id>` in the same folder | FULL for the conversation | As Claude Code |
| Antigravity | Workspace folder, open editors (VS Code family state), agent conversation id; hashed backup of its local history folders | Reopen the workspace; open the conversation where the app allows | PARTIAL (NOT MEASURED) | Running agent task; depends on undocumented storage |
| ChatGPT / Gemini (web) | Conversation address | Reopen the address | FULL for the conversation | An answer being written; unsent text without the extension |
| ChatGPT desktop app | Window and app | Reopen | PARTIAL (NOT MEASURED) | Which chat was open, unless a deep link exists |
| Python | AVNI checkpoint contract for AVNI jobs | Restart with the last checkpoint | FULL for AVNI jobs | Any other running script: UNSUPPORTED (warned before saving) |
| Jupyter | Kernel variables via a session dump | Reload | PARTIAL (research) | Objects that cannot be saved |
| AVNI engines | AVNI PAUSE contract: queue, progress, last completed operation, resume token | Engine resumes only when you click Resume | FULL where the engine supports the contract | Engines without the contract: reopen only |
| File transfers | AVNI-managed: source, destination, file list with hashes, verified progress | Resume from the last verified file; re-check the last partial file | FULL (AVNI-managed) | Explorer or other tools' copies: UNSUPPORTED (warned) |
| Notepad (Windows 11) | File list; Notepad keeps unsaved tabs itself | Reopen | PARTIAL (NOT MEASURED) | — |
| VPN, portals, WhatsApp Web | Addresses | Reopen; you sign in again where needed | PARTIAL | Live connections |
| Admin-level windows | Not readable from a normal app | — | UNSUPPORTED unless PAUSE runs as admin (not recommended) | — |
| Clipboard (optional) | Text or image | Put back | FULL | — |
| Video calls, games, media playback | — | — | UNSUPPORTED | — |

---

## 5. AI agents: never run a job twice

This is a hard rule. The design:

1. **Capture records the run state** of each agent session: `IDLE` (waiting for you), `RUNNING` (a turn in progress), or `UNKNOWN`.
2. **Before saving**, AVNI PAUSE lists every `RUNNING` session. For each one, you choose: *Wait for it to finish* (default, with a visible timer) or *Save now and mark it interrupted*. AVNI PAUSE never stops or kills an agent.
3. **On restore**, sessions open in "read, then decide" mode. AVNI PAUSE restores the conversation but **sends nothing**. It shows: "This session was RUNNING at pause. Last completed step: … . It was not continued." You type "continue" yourself if you want.
4. **AVNI Runtime and Agents House jobs** use an idempotency ledger: every step has a key (`job id + step number`). A step marked `COMMITTED` is never executed again. A step marked `STARTED` but not `COMMITTED` is "uncertain": it needs your decision or a check-then-run step.
5. **Restoring the same pause twice** does not duplicate anything. Already-open files, tabs and sessions are detected and left alone.
6. **Cloud agents** (for example Claude Code cloud sessions) keep running while your PC is off. AVNI PAUSE only stores their addresses. It never re-submits a prompt.

---

## 6. The `.pau` file format (v0.1)

A `.docx` file is really a ZIP folder of XML parts. A `.pau` file follows the same idea: a ZIP container of small JSON parts.

```
Ravi1.pau  (ZIP container)
├─ mimetype                  "application/vnd.avni.pause+zip"  (first entry, not compressed, so tools can recognise the file)
├─ manifest.json             format version, pause id, created time, Windows build, AVNI PAUSE version,
│                            list of parts with SHA-256, encryption details, links to the store
├─ summary.json              counts and classes for "View Pause Contents"
├─ parts/windows.json        monitors, virtual desktops, window placements
├─ parts/browsers/<browser>-<profile>.json
├─ parts/office/excel.json, word.json, powerpoint.json
├─ parts/explorer.json
├─ parts/terminals.json
├─ parts/agents.json         Claude, Codex, Antigravity, ChatGPT, Gemini sessions with run state
├─ parts/avni-engines.json   queue, progress, last completed operation, resume tokens
├─ parts/transfers.json
├─ parts/refs.json           links to Toolbox / AllSee records by id and hash (no duplicate copies)
├─ blobs/<sha256>            small saved items, e.g. copies of unsaved documents
└─ signature.json            hash over all parts (optional signature later)
```

The manifest schema is in `pau-manifest.schema.json`.

**Rules of the format**

| Rule | How |
|---|---|
| Independent files | Every `.pau` holds all the state needed to rebuild the environment. Only large items may live in the shared store. "Export standalone" packs those in too. |
| No overwrite | Save refuses an existing name and suggests `Ravi1 (2).pau`. Writing goes to `Ravi1.pau.partial`, then one rename. Rename refuses a name that exists. |
| Deduplication | Large items are stored once, by SHA-256, in a content-addressed store. Ten pause files that share one big file keep one copy. |
| Incremental | A new pause adds only items the store does not have yet. |
| Missing store | If the external SSD is not plugged in, restore still brings back everything else and lists what is missing. |
| Encryption | Parts with private content are encrypted (AES-256-GCM). The key is protected by Windows DPAPI for your Windows account, and optionally by a passphrase for use on another PC. `mimetype` and the non-private part of `manifest.json` stay readable. |
| Never stored | Passwords, cookies, tokens, browser password stores. Logins stay inside the browser profile, as today. |
| Versioning | `format_version` "0.1". A reader refuses an unknown major version and ignores parts it does not know. |
| Size | Metadata-only pause: about 50 KB to 2 MB (estimate). Plus copies of unsaved documents, compressed. No reserved space. |
| Verify | Recompute every part hash, check store items exist and match, test that it can be decrypted. |
| Compare | Compare two manifests: apps, files, tabs and chats added, removed or changed. |

---

## 7. Engine design

**Parts:** `AVNI PAUSE.exe` (the window you use) · `pause-core` (capture and restore manager) · one capture adapter and one restore adapter per app family · companion browser extension with its native messaging host · optional terminal prompt hook · AVNI PAUSE contract for AVNI engines · store manager.

**Create Pause Point (target under 30 seconds for the metadata tier; to be measured):**
1. Pre-check. Warn about unsupported items: running Explorer copies, admin windows, an Excel cell in edit mode, running agent turns. You decide.
2. Quiet point. Ask AVNI engines and jobs to reach a checkpoint. Handle running agents as in section 5.
3. Capture. Adapters run side by side, each with a time limit.
4. Write. Assemble parts, hash, encrypt, write `.partial`, then rename.
5. Check. Read the file back and verify it. Show: "Saved Ravi1.pau — 1.2 MB — 38 items: 30 full, 6 partial, 2 unsupported". The PC stays on.

**Restore Pause Point (double-click):**
1. Restore plan opens first. Nothing happens until you click Restore.
2. Checks: same PC and Windows account? Same Windows build? Same monitors? Files changed since the pause? Items already open?
3. Restore in stages: virtual desktops → apps, opened a few at a time to avoid a CPU spike → windows placed → app state (tabs, cells, cursor) → agent sessions (no auto-continue) → AVNI engines (resume only on your click).
4. Self-check. AVNI PAUSE captures the restored environment and compares it with the pause file. The report shows each item as restored, partial or failed, with an accuracy score.

**A file changed after the pause?** AVNI PAUSE never overwrites the newer file. It opens the newer file and offers the pause copy beside it, named `<name> (PAUSE copy 03-12-2026)`.

---

## 8. Native app

| Item | Proposal |
|---|---|
| Stack | Use the native stack recorded for AVNI in the Master Books. If none is recorded, Claude recommends C# on .NET 10 LTS with WPF: native Windows UI, no WebView2, no localhost, square buttons by default, mature COM support for Office and Explorer. (.NET 8 support ended on 10-11-2026, so not .NET 8.) Alternative: WinUI 3 (needs restyling of rounded controls and the Windows App SDK runtime). |
| File type | Register `.pau` per user (`HKCU\Software\Classes`, no admin rights): type `AVNI.PausePoint.1`, AVNI icon, Open = Restore plan, plus right-click "Verify" and "View contents". |
| Screens | Home (pause points, latest first, dates as dd-mm-yyyy) · Create · Restore plan · Contents (tabs: Apps, Documents, Browsers, AI chats, Jobs, Windows) · Compare (side by side) · Verify report. |
| Functions | Create, Restore, View Contents, Rename, Delete (to Recycle Bin), Verify, Compare. |
| Look | Light by default, dark optional. Tables for dense lists. Clear tabs. Square buttons. Progress shown at once. No terminal windows. |
| Shortcuts | No Desktop or Start menu shortcut unless you approve one. |
| Release | A prototype until it passes the controlled test and you accept it. Only then registered in the AVNI Hub / Store as its release rules say. |

---

## 9. Storage

| Rule (your brief) | Design |
|---|---|
| No `hiberfil.sys`, no fixed reservation | None used. Space is used only by the pause files you save. |
| No unnecessary C: storage | Metadata pauses are small. Copies of unsaved documents are compressed and deduplicated. |
| External SSD for large data | **Needs your decision.** The governing storage rule allows only `E:\TEMP WORK FOR C` on E:, no new subfolders without your approval, and only data that is safe to lose if E: is unplugged. Claude recommends: keep unsaved-document copies **inside** the `.pau` (they are your work, so not on removable media). Put only bulky, re-creatable items on E:, in a store folder you approve. |
| Compression, deduplication, incremental | Yes (section 6). |
| Encryption | Yes, by default for private parts. |
| Multiple independent files | Yes. |
| Optional authorised cloud sync | Off by default. Encrypted `.pau` only, to the target you authorise (AVNI Cloud Mesh). |
| Never overwrite without permission | Yes (section 6). |
| Default save folder | **Needs your decision.** Claude has no approved folder for pause files yet. |

---

## 10. AVNI ecosystem integration (interfaces proposed, not yet matched to real code)

Claude could not see these systems from this cloud session. Each interface below must be checked against the real system before any code is written.

| System | Proposed role in AVNI PAUSE |
|---|---|
| AVNI Toolbox | Source of truth for the app list, launch paths and profiles. `refs.json` points to Toolbox records by id and hash. No duplicate copies. |
| AllSee | If it already inventories windows and processes, PAUSE reads that instead of scanning twice. |
| Runtime | Implements the PAUSE contract (prepare, snapshot, resume) and the idempotency ledger for jobs. |
| Agents House | Supplies agent session ids and run state; enforces "never run twice". |
| Research Engine | Implements the PAUSE contract for long research tasks. |
| AVNI Cloud Mesh | Optional encrypted sync of `.pau` files. |

**PAUSE contract for AVNI engines (draft):** a named pipe `\\.\pipe\avni-pause-<engine>` with three requests: `prepare` (finish the current atomic step, accept nothing new), `snapshot` (return queue, progress, last completed operation id, resume token), `resume <token>`.

---

## 11. Test plan (your section 7)

**Controlled workspace (proposed):**
- Chrome: 2 windows, 12 tabs, 2 tab groups, 1 pinned tab. Edge: 1 window.
- Excel: 1 saved and unchanged workbook; 1 with unsaved edits; 1 new `Book1`.
- Word: 1 document with unsaved edits.
- Explorer: 3 folders, 2 of them as tabs in one window.
- Windows Terminal: PowerShell in a project folder; CMD; a Python job using the AVNI checkpoint.
- AI: an idle Claude Code CLI session; a claude.ai chat; a ChatGPT chat with unsent typed text; a Gemini chat; an Antigravity workspace with an unsaved file and an agent conversation.
- 2 virtual desktops. 1 AVNI engine with a queue. 1 AVNI-managed transfer half done.

**Steps:**
1. Reference snapshot of the workspace (probe output).
2. Create `TEST1.pau`. Record capture time and file size.
3. Verify and View Contents.
4. Authorised normal shutdown (needs your approval at the time). After Hibernate is off, Fast Startup is also off, so this is a real cold start.
5. Start the PC normally. Double-click `TEST1.pau`. Record restore time.
6. Automatic post-restore snapshot and comparison.
7. Repeat after 3 or more days. Also create `IIMK.pau` and `AVNI.pau`, restore each one alone, delete one and check the others still open.

**Measures:** capture time, `.pau` size and store growth, restore time, accuracy per class, an item-by-item list of restored / partial / failed.
**Regression checks:** keyboard remap (AutoHotkey) unaffected; no `hiberfil.sys`; C: free space changed only by the pause file size.
**Success is not "apps reopened".** Success is item-by-item equality against the reference snapshot.

---

## 12. Phases

| Phase | Work | Needs |
|---|---|---|
| P0 | Undo the Hibernate version. This design for review. | Access to SEHGAL-PC (see the README) |
| P1 | Run the read-only probe on SEHGAL-PC. Turn proposed classes into measured ones. | Your approval to run the probe |
| P2 | Engine prototype: windows, Explorer, Office, browsers (session files), agents; `.pau` writer, reader, verify. | Stack decision; save folder decision |
| P3 | Native app, `.pau` registration, browser extension, terminal hook, AVNI PAUSE contract. | Toolbox / Runtime / Agents House interface details |
| P4 | Controlled test with real shutdown and restart. Your acceptance. | Your approval for the shutdown test |
| P5 | Research tier: VM-exact pauses, deeper app support. | Later decision |

**ETA: Unknown.** It depends on PC access, the stack decision and the AVNI system interfaces.

---

## 13. Risks you may not see

1. **"Exactly the same" is not possible for every app.** Documents, tabs, chats, layout and AVNI jobs can be exact. The inner memory of other companies' apps cannot. AVNI PAUSE will say so item by item, never hide it.
2. **Pause files will hold private content** (unsaved documents, chat addresses, window titles). So encryption is on by default and cloud sync is off by default.
3. **Old pauses and newer files.** Restoring an old pause must never overwrite newer work. The design opens copies beside the originals.
4. **Undocumented parts break after updates** (Chrome session files, virtual desktop interface, Antigravity storage). Each adapter carries the app version it was tested on and falls back to PARTIAL with a clear message.
5. **The browser extension** needs permission to read your tabs. It must be reviewed and installed with your approval.
6. **Fast Startup turns off with Hibernate.** That was already the state before the earlier chat. A normal shutdown becomes a full shutdown; start-up may take a few seconds longer.

---

## 14. Sources (web-checked on 03-12-2026)

- Chrome remote-debugging change (Chrome 136): https://developer.chrome.com/blog/remote-debugging-port
- Windows Terminal startup and session restore: https://learn.microsoft.com/windows/terminal/customize-settings/startup and https://devblogs.microsoft.com/commandline/windows-terminal-preview-1-21-release/
- `IVirtualDesktopManager::MoveWindowToDesktop`: https://learn.microsoft.com/en-us/windows/win32/api/shobjidl_core/nf-shobjidl_core-ivirtualdesktopmanager-movewindowtodesktop
- Codex CLI resume: https://developers.openai.com/codex/cli/reference
- Antigravity local conversation storage (community reports, not official): https://discuss.ai.google.dev/t/bug-ticket-antigravity-chat-history-not-loading-data-exists-locally/121789 and https://docs.rs/devboy-core/0.27.0/devboy_core/agents/antigravity/
- Explorer tab enumeration: no confirming source found; NOT MEASURED. The probe checks it on SEHGAL-PC.
