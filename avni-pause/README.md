# AVNI PAUSE — working folder

**Request:** REQ-PAUSE-03-12-2026-01 · **Opened:** 03-12-2026 · **Status:** design PROPOSED; nothing installed

> **Holding location — DO NOT MERGE into `main`.**
> This repository is the AVNI Phone download page. Its `main` branch is published by GitHub Pages, so a merge
> would put these files on that public page. These files live here only until Ravi names the canonical
> AVNI PAUSE repository.

## What is here

| File | What it is | Status |
|---|---|---|
| `DESIGN.md` | Research findings, the `.pau` file format, restoration classes per app, AI "never run twice" rule, storage, native app, test plan, phases, risks | PROPOSED — for Ravi and ChatGPT (Architect) review |
| `pau-manifest.schema.json` | Draft schema of `manifest.json` inside a `.pau` file | PROPOSED |
| `reversal/Undo-AvniPauseHibernate.ps1` | Undoes the wrong Hibernate build: Hibernate off, `hiberfil.sys` removed by Windows, AVNI PAUSE shortcuts moved (not deleted) to an archive, old logs kept, C: free space measured before and after | WRITTEN — NOT RUN |
| `probe/Invoke-PauseProbe.ps1` | Read-only research probe. Measures what AVNI PAUSE can capture on SEHGAL-PC | WRITTEN — NOT RUN |
| `AVNI-PAUSE-Tracker.xlsx` | Clause-by-clause tracker of Ravi's brief, plus the version ledger | Current as of 03-12-2026 |

Neither script could be run or syntax-checked in the cloud session (no Windows there).

## Step 1 — undo the Hibernate build (on SEHGAL-PC)

The cloud session cannot reach SEHGAL-PC. Two ways to run it:

**A. Ask the local Claude Code on SEHGAL-PC** (recommended). Paste this into it:

```
Request REQ-PAUSE-03-12-2026-01, step 1: undo the Hibernate-based AVNI PAUSE.
Get avni-pause/reversal/Undo-AvniPauseHibernate.ps1 from branch ccr-927822ed-i67q5f of avnione/avni.
Read it fully. Run it first WITHOUT -Apply (preview) and show me the output.
Then, with my approval, run it with -Apply in an administrator Windows PowerShell.
Do not shut down, sleep, hibernate or restart the PC. Do not touch AutoHotkey or copilotremap.ahk.
Report C: free space before and after, hiberfil.sys before and after, shortcuts moved, and the log folder.
Then mark the AVNI PAUSE.md note and its P: line in the AVNI.gs index as "Hibernate version SUPERSEDED 03-12-2026"
(keep CRLF line endings; back up the index to _versions first).
```

**B. Run it yourself:**
1. Start → type `PowerShell` → right-click **Windows PowerShell** → **Run as administrator** → Yes.
2. Go to the folder where you saved the script, e.g. `cd "C:\AVNI-LANES\_tools\avni-pause"`.
3. Preview (changes nothing): `powershell -NoProfile -ExecutionPolicy Bypass -File .\Undo-AvniPauseHibernate.ps1`
4. Apply: `powershell -NoProfile -ExecutionPolicy Bypass -File .\Undo-AvniPauseHibernate.ps1 -Apply`
5. You will see `Result : OK`, C: free space before and after (expect about 68 GB more), and the log folder.

**Shortest manual route** (no log, shortcuts stay): in an administrator window, `powercfg /hibernate off`.

## Step 2 — research probe (after Ravi approves)

In a normal (not admin) **Windows PowerShell**:
`powershell -NoProfile -ExecutionPolicy Bypass -File .\Invoke-PauseProbe.ps1`
It writes one JSON file into `C:\AVNI-LANES\_tools\avni-pause\research\probe\`. Keep that file on the PC.
