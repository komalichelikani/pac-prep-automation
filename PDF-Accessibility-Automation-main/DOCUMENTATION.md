# PDF Accessibility Automation Suite
### Technical Reference Manual — v2.0
> **Project Root:** `C:\Users\KUSUMA SRI CHELIKANI\Desktop\project\`
> **Last Updated:** May 2026 | **Platform:** Windows 10/11 | **Python:** 3.9+

---

## Table of Contents

| # | File / Item | Type | Role |
|---|-------------|------|------|
| 1 | [Project Overview](#1-project-overview) | — | Architecture & data flow |
| 2 | [.env](#2-env) | Config | All credentials & settings |
| 3 | [s3_server.py](#3-s3_serverpy) | Script | S3 downloader, batch sets |
| 4 | [pac.py](#4-pacpy) | Script | PAC GUI automation |
| 5 | [prep.py](#5-preppy) | Script | JAR API accessibility checker |
| 6 | [slack.py](#6-slackpy) | Script | 7 reports + Slack notification |
| 7 | [pipeline.py](#7-pipelinepy) | Script | Full end-to-end orchestrator |
| 8 | [pac_prep_slack.py](#8-pac_prep_slackpy) | Script | Local pipeline (no S3) |
| 9 | [prep_slack.py](#9-prep_slackpy) | Script | Resume pipeline (PREP+Slack) |
| 10 | [pdfremediation JAR](#10-pdfremediation-jar) | Binary | PREP API server |
| 11 | [Version Folders](#11-version-folders-v1-v2-v3-v4-kh) | Folders | Data folders |
| 12 | [Folder Structure](#12-complete-folder-structure) | Reference | Full tree |
| 13 | [Naming Conventions](#13-naming-conventions) | Reference | All filename patterns |
| 14 | [Quick Reference](#14-quick-reference) | Reference | Which script, which args |

---

## 1. Project Overview

### What This Suite Does
An end-to-end **PDF accessibility remediation automation suite** that:
1. Downloads `*_tagged.pdf` files from AWS S3 buckets into **batch sets of 100 files**
2. Runs each set through **PAC 2026** (PDF Accessibility Checker) via GUI automation
3. Runs each set through a **Java Spring Boot API (PREP)** for a second accessibility pass
4. Generates **7 Excel comparison reports** and sends a summary to a **Slack channel**

### Data Flow
```
AWS S3 Bucket(s)
      │
      ▼
s3_server.py  →  downloads _tagged.pdf files
                  batches into 100-file set-folders
                  {SERVER}_{DATE}_set_1 / _set_2 / _set_3 ...
                         │
              ┌──────────┘
              ▼
           pac.py        →  PAC_Final_Summary_{label}.xlsx
              │                  (in pac_results/)
              ▼
           prep.py       →  prep_final_summary_{label}.xlsx
              │                  (in prep_results/)
              ▼
           slack.py      →  7 Excel reports + Slack message
                             Final_Accessibility_Report_{label}.xlsx
```

### Pipeline Execution Order
```
SERVER_1 → set_1 → [PAC → PREP → Slack] → set_2 → [...] → set_N
SERVER_2 → set_1 → [PAC → PREP → Slack] → ...
```

### version_label — The Naming Key
All output filenames embed `version_label`:
```python
version_label = os.path.basename(version_arg)
# Input:  "29-04-2026\KH_29-04-2026_set_1"
# Output: "KH_29-04-2026_set_1"
```

---

## 2. `.env`

### Purpose
Stores all secrets and configuration. Must exist in the project root. Never commit to version control.

### Full Structure
```ini
# ── Slack ───────────────────────────────────────────
SLACK_TOKEN=xoxb-382508880215-9475680444245-xxxxxxxx
CHANNEL_ID=C09DZMCCUER

# ── Server 1 (KH Cloud) ─────────────────────────────
SERVER_1_NAME=KH
SERVER_1_AWS_ACCESS_KEY_ID=YOUR_AWS_ACCESS_KEY_ID
SERVER_1_AWS_SECRET_ACCESS_KEY=YOUR_AWS_SECRET_ACCESS_KEY
SERVER_1_AWS_REGION=us-east-1
SERVER_1_S3_BUCKET_NAME=ce-kdlhnt-atag

# ── Server 2 (add when needed) ──────────────────────
# SERVER_2_NAME=MY_SERVER
# SERVER_2_AWS_ACCESS_KEY_ID=...
# SERVER_2_AWS_SECRET_ACCESS_KEY=...
# SERVER_2_AWS_REGION=us-east-1
# SERVER_2_S3_BUCKET_NAME=...

# ── Server 3, 4 ... (unlimited) ─────────────────────
```

### Variable Reference
| Variable | Used By | Description |
|----------|---------|-------------|
| `SLACK_TOKEN` | slack.py | Slack Bot OAuth token (`xoxb-...`) |
| `CHANNEL_ID` | slack.py | Target Slack channel ID |
| `SERVER_N_NAME` | s3_server, slack | Label for server N (e.g. `KH`) |
| `SERVER_N_AWS_ACCESS_KEY_ID` | s3_server | AWS access key for server N |
| `SERVER_N_AWS_SECRET_ACCESS_KEY` | s3_server | AWS secret key for server N |
| `SERVER_N_AWS_REGION` | s3_server | AWS region (default `us-east-1`) |
| `SERVER_N_S3_BUCKET_NAME` | s3_server | S3 bucket name for server N |

> Replace `N` with `1`, `2`, `3` ... for multiple servers. Unlimited servers supported.

---

## 3. `s3_server.py`

### Purpose
Connects to AWS S3, scans for `*_tagged/` folders, downloads all `*_tagged.pdf` files, and groups them into **numbered set-folders of 100 files each** inside the base version folder.

### Command
```bash
python s3_server.py                   # base folder = today's date (DD-MM-YYYY)
python s3_server.py 29-04-2026        # base folder = specific date
python s3_server.py my_folder         # base folder = custom name
```

### Arguments
| Position | Argument | Required | Default | Description |
|----------|----------|----------|---------|-------------|
| `sys.argv[1]` | `base_version` | No | today `DD-MM-YYYY` | Name for the base folder |

### Conditions & When to Use Each
| Condition | Command | Result |
|-----------|---------|--------|
| Run today, auto date folder | `python s3_server.py` | Creates `29-04-2026/` |
| Run for a specific date folder | `python s3_server.py 29-04-2026` | Creates `29-04-2026/` |
| Custom folder name | `python s3_server.py my_run` | Creates `my_run/` |
| Resume (files already exist) | Same command again | Skips existing files |
| Multiple servers in `.env` | Same command | Downloads from ALL servers |

### What It Scans & Downloads
| Rule | Detail |
|------|--------|
| S3 prefix filter | Only folders whose key ends with `_tagged/` |
| File filter | Only files ending with `_tagged.pdf` |
| Skip existing | Files already present locally are skipped |
| Batch size | `BATCH_SIZE = 100` — every 100 files = 1 set-folder |
| Retry | 3 attempts per file with 2s backoff on network error |

### Output Folder Naming
```
{base_version}/
    {SERVER_NAME}_{DD-MM-YYYY}_set_1/    ← files 001–100
    {SERVER_NAME}_{DD-MM-YYYY}_set_2/    ← files 101–200
    {SERVER_NAME}_{DD-MM-YYYY}_set_3/    ← files 201–300
```
Example: `29-04-2026/KH_29-04-2026_set_1/`

### Functions Used by pipeline.py
| Function | Returns | Description |
|----------|---------|-------------|
| `get_s3_servers()` | list of dicts | Reads all `SERVER_N_*` env vars |
| `download_from_server(cfg, base_folder)` | list of abs paths | Downloads + returns set-folder paths |
| `get_set_folders_for_server(base, name, date)` | list of abs paths | Finds existing set-folders numerically sorted |

### Error Handling
| Error | Behaviour |
|-------|-----------|
| AWS credential error | Server skipped, error printed |
| Network timeout on file | 3 retries then counted as `failed` |
| No `_tagged/` folders in bucket | Warning printed, returns empty list |
| No `SERVER_N_*` in `.env` | Falls back to bare `AWS_*` defaults |

---

## 4. `pac.py`

### Purpose
Automates the **PAC 2026** desktop application via GUI (pywinauto). For every PDF in the set-folder it opens the file, waits for the accessibility analysis to complete, extracts the full results tree by keyboard/clipboard navigation, and writes structured Excel files.

### Command
```bash
python pac.py <version>
```

### Arguments
| Position | Argument | Required | Description |
|----------|----------|----------|-------------|
| `sys.argv[1]` | `version` | **Yes** | Relative path to the set-folder |

### All Argument Conditions
| Condition | Command | Folder Processed |
|-----------|---------|-----------------|
| Process a dated set-folder | `python pac.py 29-04-2026\KH_29-04-2026_set_1` | `project\29-04-2026\KH_29-04-2026_set_1\` |
| Process set 2 | `python pac.py 29-04-2026\KH_29-04-2026_set_2` | `project\29-04-2026\KH_29-04-2026_set_2\` |
| Process a named version folder | `python pac.py v1` | `project\v1\` |
| Process server sub-folder | `python pac.py v1\KH_Server` | `project\v1\KH_Server\` |
| No argument (error) | `python pac.py` | Defaults to `v1` — use explicit arg always |

### Key Constants (edit at top of pac.py)
| Constant | Value | Change When |
|----------|-------|-------------|
| `PAC_PATH` | `C:\Users\...\AppData\Local\PAC\PAC.exe` | PAC install path changes |
| `PAC_WINDOW_TITLE` | `PAC 2026` | PAC version upgrades |
| `MAX_LOAD_RETRIES` | `2` | You want more/fewer restart attempts |

### Input Resources
| Resource | Path |
|----------|------|
| PDFs to process | `<version>/*.pdf` |
| PAC application | `PAC_PATH` constant |

### Auto-Created Folders
| Folder | Purpose |
|--------|---------|
| `<version>/pac_results/` | All Excel outputs |
| `<version>/pac_processed/` | PDFs moved here after success |
| `<version>/pac_skipped/` | PDFs moved here on error |

### Output Files
| File | Location | Description |
|------|----------|-------------|
| `{pdf_stem}_RESULTS.xlsx` | `pac_results/` | Per-file checkpoint results |
| `PAC_Final_Summary_{version_label}.xlsx` | `pac_results/` | One summary row per PDF |

### Processing Stages Per PDF
```
STAGE 1 — LOAD (retries up to MAX_LOAD_RETRIES)
  ├── refocus_pac_window()           focus PAC or detect crash
  ├── open_pdf_in_pac()              Ctrl+O → paste path → Open
  ├── check_for_fatal_error()        detect "checking process" error
  └── on failure → restart_pac_fresh(current_app) → retry same PDF

STAGE 2 — ANALYSIS WAIT
  ├── wait_for_results_button()      poll up to 3600s for Results button
  └── check_for_error_dialog()       detect & auto-close PAC error dialogs

STAGE 3 — EXTRACT
  ├── results_btn.click_input()      open Results window
  ├── find_results_tree()            locate Tree control
  └── expand_and_collect_until_end_marker()
        RIGHT to expand, DOWN to move, Ctrl+C to read clipboard
        Skip: "Tagged content and artifacts" subtrees
        Stop: "P elements contain Note elements" end-marker
        Stuck: same text ×2 → escape_stuck_child_properly()

STAGE 4 — SAVE
  ├── get_excel_filename()           os.path.splitext (handles .PDF uppercase)
  ├── save_structured_results_to_excel()
  ├── extract_summary_from_raw()     map checkpoints → status
  ├── update_final_summary_sheet()   append row to PAC_Final_Summary
  ├── close_results_window()
  └── move_processed_file()          → pac_processed/
```

### Retry & Recovery Logic
| Scenario | Action |
|----------|--------|
| PAC window not found | Kill + restart PAC, retry same PDF |
| Fatal error on load | Copy to `pac_skipped/`, restart, next PDF |
| Permanent skip (skipped > `MAX_LOAD_RETRIES` times) | Skip forever this run |
| Excel save fails | `log_error_file()` — error row in summary |
| Empty extraction | `log_error_file()` — error row in summary |
| Ctrl+C (keyboard interrupt) | Clean shutdown |

### Extraction Limits
| Limit | Value |
|-------|-------|
| Max iterations per PDF | 300,000 |
| Per-PDF timeout | 60 minutes |
| PAC analysis wait | 3600 seconds |
| Consecutive identical text before escape | 2 |

---

## 5. `prep.py`

### Purpose
Starts a local **Java Spring Boot REST API server** (from the JAR file) on port `8181`, sends each PDF from `pac_processed/` as an HTTP POST, parses the JSON accessibility response, and writes a combined Excel summary.

### Command
```bash
python prep.py <version>
python prep.py <version> <jar_name>
```

### Arguments
| Position | Argument | Required | Default | Description |
|----------|----------|----------|---------|-------------|
| `sys.argv[1]` | `version` | **Yes** | — | Relative path to set-folder |
| `sys.argv[2]` | `jar_name` | No | auto-detected | JAR filename inside set-folder |

### All Argument Conditions
| Condition | Command | JAR Used |
|-----------|---------|----------|
| JAR is the default name in set-folder | `python prep.py 29-04-2026\KH_29-04-2026_set_1` | `pdfremediation-0.0.1-SNAPSHOT.jar` |
| JAR has a custom name | `python prep.py v1 my_custom.jar` | `v1/my_custom.jar` |
| JAR auto-detected (only 1 jar in folder) | `python prep.py v1` | whichever `.jar` exists in `v1/` |
| Two or more JARs in folder, no arg | `python prep.py v1` | **Error** — ambiguous, must specify |
| No JAR found anywhere | `python prep.py v1` | **Error** — exits with message |
| Process set 2 | `python prep.py 29-04-2026\KH_29-04-2026_set_2` | auto-detected |
| Named version folder | `python prep.py v1` | auto-detected |

### JAR Resolution Order
```
1. sys.argv[2] provided and file exists in <version>/ → use it
2. DEFAULT_JAR_NAME exists in <version>/             → use it
3. Exactly one .jar found in <version>/              → use it, warn if >1
4. No .jar found                                     → EXIT with error
```

### API Configuration (hardcoded in prep.py)
| Property | Value |
|----------|-------|
| Port | `8181` |
| Endpoint | `http://localhost:8181/pdfremediation/checker` |
| Auth Token | `8101d41ff43e329619f26ed53201ab9b7d0a123c` |
| Method | HTTP POST (JSON body) |
| Per-file timeout | 150 seconds |

### Input Resources
| Resource | Path |
|----------|------|
| PDFs to process | `<version>/pac_processed/` |
| JAR file | `<version>/<jar_name>` |

### Auto-Created Folders
| Folder | Purpose |
|--------|---------|
| `<version>/prep_results/` | JSON + Excel outputs |
| `<version>/prep_processed/` | PDFs copied here after success |
| `<version>/prep_skipped/` | PDFs copied here on failure |
| `<version>/working/` | Temp copy of current PDF (auto-deleted) |

### Output Files
| File | Location | Description |
|------|----------|-------------|
| `{pdf_stem}_{version_label}.json` | `prep_results/` | Raw JSON response per PDF |
| `prep_final_summary_{version_label}.xlsx` | `prep_results/` | All PDFs combined, one row each |

### Status Priority (highest wins per check)
| Priority | Status |
|----------|--------|
| 5 | Failed |
| 4 | Warning |
| 3 | Manual |
| 2 | Skipped |
| 1 | Passed |
| 0 | Info |

### atexit Safety Registrations
| Handler | Guarantees |
|---------|-----------|
| `stop_jar()` | Java process always killed, even on crash |
| `delete_working_folder()` | Temp folder always cleaned |

### Error Handling
| Error | Behaviour |
|-------|-----------|
| JAR not found | Exit with clear message |
| Port 8181 already in use | `wait_for_server()` times out → exit |
| API timeout (>150s) | Move PDF to `prep_skipped/`, restart JAR, continue |
| API returns error JSON | Move PDF to `prep_skipped/`, restart JAR, continue |
| File copy PermissionError | 5 retries × 2s; warning if all fail |
| `pac_processed/` is empty | Warning printed, 0 files processed |

---

## 6. `slack.py`

### Purpose
Reads the PAC and PREP summary Excels, builds **7 comparison/analysis reports**, combines them into one master workbook, and sends a formatted summary block to Slack.

### Command
```bash
python slack.py <version>
```

### Arguments
| Position | Argument | Required | Description |
|----------|----------|----------|-------------|
| `sys.argv[1]` | `version` | **Yes** | Relative path to the set-folder |

### All Argument Conditions
| Condition | Command |
|-----------|---------|
| Run for a dated set-folder | `python slack.py 29-04-2026\KH_29-04-2026_set_1` |
| Run for set 2 | `python slack.py 29-04-2026\KH_29-04-2026_set_2` |
| Run for a simple version folder | `python slack.py v1` |
| No argument given | Defaults to `v1` (always pass explicit arg) |

### Required Input Files
| File | Path |
|------|------|
| PAC Summary | `<version>/pac_results/PAC_Final_Summary_{version_label}.xlsx` |
| PREP Summary | `<version>/prep_results/prep_final_summary_{version_label}.xlsx` |

### 7 Output Files (all inside `<version>/`)
| # | File | Description |
|---|------|-------------|
| 1 | `PrepPac_Comparison_Report_{label}.xlsx` | Check-by-check PAC vs PREP |
| 2 | `PAC_PREP_Final_{label}.xlsx` | 9-combination color-coded (4 sheets) |
| 3 | `final_accessibility_status_only_{label}.xlsx` | Per-file True/False/NA status |
| 4 | `version_summary_report_{label}.xlsx` | Aggregate counts by version+date+server |
| 5 | `final_summary_{label}.xlsx` | Column-wise True/False/NA counts |
| 6 | `splitup_report_{label}.xlsx` | PAC vs PREP side-by-side check counts |
| 7 | `Final_Accessibility_Report_{label}.xlsx` | **Master — all 6 sheets merged** |

### The 9-Combination Matrix (Report #2)
| # | PREP Status | PAC Status | Excel Color |
|---|-------------|------------|-------------|
| 1 | Passed | Passed | Green |
| 2 | Passed | Failed | Yellow |
| 3 | Failed | Passed | Yellow |
| 4 | Skipped | Passed | Blue |
| 5 | Skipped | Failed | Orange |
| 6 | Passed | Skipped | Light Green |
| 7 | Failed | Skipped | Orange |
| 8 | Failed | Failed | Red |
| 9 | Skipped | Skipped | Grey |

### Slack Message Contains
- Version label, date, server name, total files count
- Agreement total (tools matched) and percentage
- Mismatch total and percentage
- Full 9-combination breakdown table in code block

### Server Name in Slack
Extracted automatically from `version_label.split("_")[0]`.
Example: `KH_29-04-2026_set_1` → server = `KH`

### Error Handling
| Error | Behaviour |
|-------|-----------|
| PAC summary missing | Exit with file path printed |
| PREP summary missing | Exit with file path printed |
| Slack token invalid | `SlackApiError` caught, printed |
| File locked on cleanup | 8 retries × 5s delay |

---

## 7. `pipeline.py`

### Purpose
**Master orchestrator.** Imports `s3_server.py` helpers directly, downloads from all configured S3 servers, then processes every set-folder in strict order: PAC → PREP → Slack. Handles multi-server, multi-set batching automatically.

### Command
```bash
python pipeline.py                    # base folder = today DD-MM-YYYY
python pipeline.py 29-04-2026         # base folder = specific date
python pipeline.py my_folder          # base folder = custom name
```

### Arguments
| Position | Argument | Required | Default | Description |
|----------|----------|----------|---------|-------------|
| `sys.argv[1]` | `base_version` | No | today `DD-MM-YYYY` | Name for the top-level date folder |

### All Argument Conditions
| Condition | Command | What Happens |
|-----------|---------|--------------|
| Full run today | `python pipeline.py` | Downloads to `29-04-2026/`, processes all sets |
| Full run specific date | `python pipeline.py 29-04-2026` | Uses/creates `29-04-2026/` folder |
| Custom folder name | `python pipeline.py my_batch` | Uses/creates `my_batch/` |
| Files already downloaded | `python pipeline.py 29-04-2026` | Skips download, processes existing sets |
| Only 1 server in `.env` | `python pipeline.py` | Downloads from that 1 server only |
| 2+ servers in `.env` | `python pipeline.py` | Downloads from ALL servers in order |

### Processing Order
```
Step 1 — Download
  For SERVER_1: download → creates set_1, set_2, set_3 ...
  For SERVER_2: download → creates set_1, set_2, ...

Step 2 — Process (server by server, set by set)
  SERVER_1 / set_1 → PAC → PREP → Slack
  SERVER_1 / set_2 → PAC → PREP → Slack
  ...
  SERVER_2 / set_1 → PAC → PREP → Slack
  ...
```

### JAR Auto-Resolution (for PREP stage)
```
1. Check <set-folder>/pdfremediation-0.0.1-SNAPSHOT.jar  → use if found
2. Check <project-root>/pdfremediation-0.0.1-SNAPSHOT.jar → copy + use
3. Not found anywhere                                      → EXIT with error
```

### Helper Functions
| Function | Purpose |
|----------|---------|
| `_version_label(arg)` | `os.path.basename(arg)` — mirrors all sub-scripts |
| `_set_version(abs)` | `os.path.relpath(abs, BASE_DIR)` — rel path for sub-scripts |
| `_ensure_input_pdfs(sv)` | Returns False + skips if no PDFs (not a fatal error) |
| `_ensure_prep_jar(sv)` | Auto-copies JAR from project root to set-folder |
| `_ensure_stage_outputs_for_slack(sv)` | Checks both summary files exist before Slack |
| `process_one_set(abs)` | Full PAC→PREP→Slack for one set-folder |
| `run_pipeline(base)` | Top-level: download all + iterate all servers/sets |

### Error Handling
| Error | Behaviour |
|-------|-----------|
| No server configs in `.env` | Exit |
| S3 download fails | Falls back to existing set-folders; if none, server skipped |
| Set-folder has no PDFs | Gracefully skipped, pipeline continues |
| PAC/PREP/Slack subprocess fails | `sys.exit(returncode)` — full pipeline stops |
| PAC or PREP summary missing | Slack stage skipped for that set only |
| JAR not found anywhere | Exit with clear message |

---

## 8. `pac_prep_slack.py`

### Purpose
**Local pipeline — no S3.** Runs PAC → PREP → Slack on PDFs already present in a version folder. Use when files are downloaded manually or transferred from another source.

### Command
```bash
python pac_prep_slack.py
python pac_prep_slack.py <version>
python pac_prep_slack.py <version> <jar_version>
```

### Arguments
| Position | Argument | Required | Default | Description |
|----------|----------|----------|---------|-------------|
| `sys.argv[1]` | `version` | No | today `DD-MM-YYYY` | Version or set folder name |
| `sys.argv[2]` | `jar_version` | No | stem of `DEFAULT_JAR_NAME` | JAR date suffix (e.g. `18_03_2026`) |

### All Argument Conditions
| Condition | Command | JAR Used |
|-----------|---------|----------|
| Auto date, auto JAR | `python pac_prep_slack.py` | fallback JAR stem |
| Specific folder, auto JAR | `python pac_prep_slack.py v1` | fallback JAR stem |
| Specific folder + JAR date | `python pac_prep_slack.py v1 18_03_2026` | `pdfremediation-0.0.1-SNAPSHOT_18_03_2026.jar` |
| Dated set folder | `python pac_prep_slack.py 29-04-2026\KH_29-04-2026_set_1` | fallback JAR |
| Version with server subfolders | `python pac_prep_slack.py v1` | Discovers subfolders auto |

### Subfolder Discovery Logic
```
Inside <version>/ folder:
  - Finds all sub-directories
  - Excludes: pac_results, pac_processed, pac_skipped,
              prep_results, prep_processed, prep_skipped, working
  - Excludes: folders starting with "." (hidden)
  - If no valid subfolders AND PDFs exist in root → processes root directly
  - If no subfolders AND no PDFs in root → exits with message
```

### Difference from `pipeline.py`
| Feature | `pipeline.py` | `pac_prep_slack.py` |
|---------|--------------|---------------------|
| S3 Download | Yes | No |
| Subfolder source | Created by s3_server | Discovered via os.listdir |
| JAR argument style | Auto-copied from root | Passed as date-string suffix |
| Import method | Imports s3_server module | All via subprocess |

### Error Handling
| Error | Behaviour |
|-------|-----------|
| Version folder not found | Exit with message |
| No PDFs in folder | Exit with message |
| Any subprocess non-zero exit | Pipeline stops immediately |
| PAC/PREP summary missing | Slack skipped, exit |

---

## 9. `prep_slack.py`

### Purpose
**Resume pipeline — skips PAC entirely.** Copies PAC results from a previous run into a new version folder, then runs PREP → Slack. Useful when PAC was already done and you need to re-run PREP (new JAR, API fix, or resumed after a crash).

### Command
```bash
python prep_slack.py <version>
python prep_slack.py <version> <jar_name>
python prep_slack.py <version> <pac_summary_source>
python prep_slack.py <version> <jar_name> <pac_summary_source>
python prep_slack.py <version> <pac_summary_source> <jar_name>
python prep_slack.py <version> na <pac_summary_source>
```

### Arguments
| Position | Argument | Required | Description |
|----------|----------|----------|-------------|
| `sys.argv[1]` | `version` | **Yes** | New version folder to create/process |
| `sys.argv[2]` | `jar_name` OR `pac_summary_source` | No | Auto-detected by type |
| `sys.argv[3]` | The other of the above | No | Auto-detected by type |

### Smart Auto-Detection Rules
| Value at position 2 or 3 | Interpreted As |
|--------------------------|----------------|
| Ends with `.jar` | `jar_name` |
| Does not end with `.jar` | `pac_summary_source` (file path) |
| `na`, `none`, `null`, `-`, `""` | "not provided" — use auto-detect |

### All Argument Conditions
| Condition | Command | PAC Source | JAR |
|-----------|---------|-----------|-----|
| Minimal — all auto | `python prep_slack.py v3` | `v1/pac_results/PAC_Final_Summary_v1.xlsx` | auto-detected in `v3/` |
| Explicit JAR only | `python prep_slack.py v3 my.jar` | `v1/pac_results/...` (default) | `v3/my.jar` |
| Explicit PAC source only | `python prep_slack.py v3 C:/project/v2/pac_results/PAC_Final_Summary_v2.xlsx` | given path | auto |
| Both explicit | `python prep_slack.py v3 my.jar C:/project/v2/pac_results/PAC_Final_Summary_v2.xlsx` | given path | `v3/my.jar` |
| PAC source first, then JAR | `python prep_slack.py v3 C:/project/v2/pac_results/PAC_Final_Summary_v2.xlsx my.jar` | given path | `v3/my.jar` |
| Skip JAR, give PAC source | `python prep_slack.py v3 na C:/project/v2/pac_results/PAC_Final_Summary_v2.xlsx` | given path | auto |
| Reuse v1 PAC for v3 | `python prep_slack.py v3` | defaults to `v1` | auto |

### Execution Steps
```
1. resolve_jar_name()           find/validate JAR in <version>/ folder
2. resolve_pac_source_paths()   locate source PAC summary file
3. copy_pac_folders()           copy pac_processed/ + pac_skipped/ from source
4. copy_pac_summary()           copy PAC_Final_Summary → <version>/pac_results/
5. run_prep()                   python prep.py <version> <jar_name>
6. ensure_prep_summary_exists() gate: stops if PREP produced no output
7. run_slack()                  python slack.py <version>
```

### JAR Resolution for prep_slack.py
```
1. Explicit jar_name given AND file exists in <version>/  → use it
2. No jar_name → scan <version>/ for .jar files:
     - Exactly 1 found  → use it
     - More than 1 found → print list, exit (ambiguous)
     - None found        → exit with error
```

### Error Handling
| Error | Behaviour |
|-------|-----------|
| `version` arg missing | Print usage guide, exit |
| PAC source path not found | Exit with instructions |
| `pac_processed/` missing in source | Exit with message |
| JAR not found or ambiguous | Exit with clear message |
| PREP subprocess fails | `CalledProcessError` caught → exit |
| PREP summary not produced | Exit before Slack |
| Unexpected exception | Caught at top-level → exit with message |

---

## 10. `pdfremediation-0.0.1-SNAPSHOT.jar`

### Purpose
The **PREP accessibility API server binary**. A Java Spring Boot application that exposes a REST endpoint for PDF accessibility checking. This file must be present in the project root; `pipeline.py` auto-copies it into each set-folder before running `prep.py`.

### Location
```
project/pdfremediation-0.0.1-SNAPSHOT.jar   ← master copy (DO NOT DELETE)
<version>/<set-folder>/pdfremediation-0.0.1-SNAPSHOT.jar   ← per-set copy (auto-created)
```

### Usage by Scripts
| Script | Action |
|--------|--------|
| `pipeline.py` | Auto-copies from root to each set-folder via `_ensure_prep_jar()` |
| `prep.py` | Starts as subprocess: `java -jar <jar_path> --server.port=8181` |
| `pac_prep_slack.py` | Passes jar version suffix to prep.py |
| `prep_slack.py` | Scans set-folder for it, then passes to prep.py |

### Requirements
- Java JDK/JRE **11 or higher** must be installed and on system PATH
- Only **one instance** can run at a time (port 8181)
- If a previous run crashed, kill the orphaned `java.exe` in Task Manager before re-running

---

## 11. Version Folders (`v1/`, `v2/`, `v3/`, `v4/`, `KH/`)

### Purpose
These are **data folders** — each contains one batch of processed PDFs and all results for that run. `v1`–`v4` are legacy named versions. `KH/` is a server-named folder used for manual runs.

### Folder Created By
| Folder | Created By | When |
|--------|-----------|------|
| `v1/`, `v2/` ... | User manually / `pac_prep_slack.py` | Local runs |
| `KH/` | User manually / `s3_server.py` | Manual or server-named run |
| `29-04-2026/` | `pipeline.py` or `s3_server.py` | Automated runs |

### Contents of Each Version Folder
```
<version>/
├── *.pdf                              Input PDFs (before PAC)
├── pac_results/
│   ├── {pdf}_RESULTS.xlsx             Per-file PAC checkpoint data
│   └── PAC_Final_Summary_{label}.xlsx Summary row per PDF  ← KEY
├── pac_processed/                     PDFs that PAC completed
├── pac_skipped/                       PDFs that PAC could not process
├── prep_results/
│   ├── {pdf}_{label}.json             Raw API JSON per PDF
│   └── prep_final_summary_{label}.xlsx Summary row per PDF  ← KEY
├── prep_processed/                    PDFs that PREP completed
├── prep_skipped/                      PDFs that PREP could not process
├── working/                           Temp (auto-deleted after PREP)
├── PrepPac_Comparison_Report_{label}.xlsx
├── PAC_PREP_Final_{label}.xlsx
├── final_accessibility_status_only_{label}.xlsx
├── version_summary_report_{label}.xlsx
├── final_summary_{label}.xlsx
├── splitup_report_{label}.xlsx
└── Final_Accessibility_Report_{label}.xlsx   ← FINAL COMBINED OUTPUT
```

---

## 12. Complete Folder Structure

```
project/
├── .env                                       Credentials & settings
├── DOCUMENTATION.md                           This file
├── pac.py                                     PAC GUI automation
├── prep.py                                    PREP JAR API runner
├── slack.py                                   Report generator + Slack
├── s3_server.py                               S3 downloader (batch sets)
├── pipeline.py                                Full end-to-end pipeline
├── pac_prep_slack.py                          Local pipeline (no S3)
├── prep_slack.py                              Resume pipeline
├── pdfremediation-0.0.1-SNAPSHOT.jar         PREP server JAR (master)
│
├── KH/                                        Manual/server version folder
│   └── <same structure as version folder>
│
├── v1/                                        Legacy version folder
│   └── <same structure as version folder>
├── v2/  v3/  v4/                             More legacy version folders
│
└── 29-04-2026/                               Pipeline date base folder
    ├── KH_29-04-2026_set_1/                 Set 1 (files 1–100)
    │   ├── *.pdf
    │   ├── pdfremediation-0.0.1-SNAPSHOT.jar  Auto-copied by pipeline
    │   ├── pac_results/
    │   │   ├── {pdf}_RESULTS.xlsx
    │   │   └── PAC_Final_Summary_KH_29-04-2026_set_1.xlsx
    │   ├── pac_processed/
    │   ├── pac_skipped/
    │   ├── prep_results/
    │   │   ├── {pdf}_KH_29-04-2026_set_1.json
    │   │   └── prep_final_summary_KH_29-04-2026_set_1.xlsx
    │   ├── prep_processed/
    │   ├── prep_skipped/
    │   ├── working/                           (auto-deleted)
    │   ├── PrepPac_Comparison_Report_KH_29-04-2026_set_1.xlsx
    │   ├── PAC_PREP_Final_KH_29-04-2026_set_1.xlsx
    │   ├── final_accessibility_status_only_KH_29-04-2026_set_1.xlsx
    │   ├── version_summary_report_KH_29-04-2026_set_1.xlsx
    │   ├── final_summary_KH_29-04-2026_set_1.xlsx
    │   ├── splitup_report_KH_29-04-2026_set_1.xlsx
    │   └── Final_Accessibility_Report_KH_29-04-2026_set_1.xlsx
    │
    ├── KH_29-04-2026_set_2/                 Set 2 (files 101–200)
    │   └── <identical structure>
    └── KH_29-04-2026_set_3/                 Set 3 (files 201–300)
```

---

## 13. Naming Conventions

### Set-Folder Pattern
```
{SERVER_NAME}_{DD-MM-YYYY}_set_{N}

Examples:
  KH_29-04-2026_set_1
  KH_29-04-2026_set_2
  MY_SERVER_01-05-2026_set_1
```

### version_label Derivation
```python
version_label = os.path.basename(sys.argv[1])
# "29-04-2026\KH_29-04-2026_set_1"  →  "KH_29-04-2026_set_1"
# "v1\KH_Server"                     →  "KH_Server"
# "v1"                               →  "v1"
```

### All Output Filename Patterns
| Script | File | Pattern |
|--------|------|---------|
| pac.py | Per-file results | `{pdf_stem}_RESULTS.xlsx` |
| pac.py | Summary (KEY) | `PAC_Final_Summary_{version_label}.xlsx` |
| prep.py | Per-file JSON | `{pdf_stem}_{version_label}.json` |
| prep.py | Summary (KEY) | `prep_final_summary_{version_label}.xlsx` |
| slack.py | Comparison | `PrepPac_Comparison_Report_{version_label}.xlsx` |
| slack.py | 9-combo | `PAC_PREP_Final_{version_label}.xlsx` |
| slack.py | Status | `final_accessibility_status_only_{version_label}.xlsx` |
| slack.py | Version summary | `version_summary_report_{version_label}.xlsx` |
| slack.py | Column counts | `final_summary_{version_label}.xlsx` |
| slack.py | Side-by-side | `splitup_report_{version_label}.xlsx` |
| slack.py | Master (FINAL) | `Final_Accessibility_Report_{version_label}.xlsx` |

### Cross-Script File Handoff
```
pac.py  WRITES  pac_results/PAC_Final_Summary_{label}.xlsx
                        ↓ read by
slack.py READS  pac_results/PAC_Final_Summary_{label}.xlsx       ✅

prep.py WRITES  prep_results/prep_final_summary_{label}.xlsx
                        ↓ read by
slack.py READS  prep_results/prep_final_summary_{label}.xlsx     ✅

pipeline.py pre-checks BOTH files exist before launching slack.py ✅
```

---

## 14. Quick Reference

### Which Script to Run?
| Scenario | Script | Example Command |
|----------|--------|-----------------|
| Full automation: S3 → PAC → PREP → Slack | `pipeline.py` | `python pipeline.py` |
| PDFs already downloaded, run everything | `pac_prep_slack.py` | `python pac_prep_slack.py v1` |
| PAC already done, re-run PREP + Slack | `prep_slack.py` | `python prep_slack.py v3` |
| Download from S3 only | `s3_server.py` | `python s3_server.py` |
| Run PAC only on one set | `pac.py` | `python pac.py 29-04-2026\KH_29-04-2026_set_1` |
| Run PREP only on one set | `prep.py` | `python prep.py 29-04-2026\KH_29-04-2026_set_1` |
| Generate reports + send Slack only | `slack.py` | `python slack.py 29-04-2026\KH_29-04-2026_set_1` |

### All Arguments At a Glance
| Script | Syntax | Required Args |
|--------|--------|---------------|
| `pipeline.py` | `[base_date]` | None |
| `s3_server.py` | `[base_date]` | None |
| `pac.py` | `<version\set>` | version |
| `prep.py` | `<version\set> [jar_name]` | version |
| `slack.py` | `<version\set>` | version |
| `pac_prep_slack.py` | `[version] [jar_version_suffix]` | None |
| `prep_slack.py` | `<version> [jar_name] [pac_source]` | version |

### Common Troubleshooting
| Problem | Solution |
|---------|---------|
| PAC window not found | Verify `PAC_PATH` in pac.py; ensure PAC 2026 is installed |
| PREP JAR won't start | Verify Java 11+ is installed: `java -version` |
| Port 8181 already in use | Kill `java.exe` in Task Manager |
| Slack message not sent | Check `SLACK_TOKEN` and `CHANNEL_ID` in `.env` |
| S3 download fails | Check `SERVER_1_AWS_*` values in `.env` |
| Summary files missing | Ensure scripts ran in order: pac → prep → slack |
| Set folders not found | Verify date format matches today's `DD-MM-YYYY` |
| Wrong server name in Slack | `version_label` must start with server name: `KH_29-04-2026_set_1` |

### Dependencies Install
```bash
pip install pywinauto pyperclip pandas openpyxl slack_sdk python-dotenv boto3 requests
```

### System Requirements
| Requirement | Minimum |
|-------------|---------|
| OS | Windows 10/11 (64-bit) — GUI automation requires Windows |
| Python | 3.9+ |
| Java | JDK/JRE 11+ (for PREP JAR) |
| PAC | PAC 2026 installed at `C:\Users\...\AppData\Local\PAC\PAC.exe` |
| Screen | Must be unlocked + visible during pac.py execution |
| RAM | 4 GB+ recommended for large PDF batches |

---

*End of Documentation — PDF Accessibility Automation Suite v2.0*

