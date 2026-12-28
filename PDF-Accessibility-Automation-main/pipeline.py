"""
pipeline.py
===========
Orchestrates the full accessibility-remediation pipeline:

  1. Run s3_server download logic → partitions files into set-folders:
        <base_folder>/<server_name>_<date>_set_1/
        <base_folder>/<server_name>_<date>_set_2/  …

  2. For each server (in order), and for each set-folder of that server
     (set_1 → set_2 → …):
       a. PAC   – GUI-based PDF accessibility check
       b. PREP  – JAR-based accessibility check
       c. Slack – comparison report + Slack notification

Naming convention guaranteed end-to-end
----------------------------------------
  set folder:   {server_name}_{date}_set_{N}
  version_label (leaf name passed to every sub-script): {server_name}_{date}_set_{N}

  pac.py  produces:  pac_results/PAC_Final_Summary_{version_label}.xlsx
  prep.py produces:  prep_results/prep_final_summary_{version_label}.xlsx
  slack.py reads:    pac_results/PAC_Final_Summary_{version_label}.xlsx
                     prep_results/prep_final_summary_{version_label}.xlsx

  All scripts use  version_label = os.path.basename(version)  so as long as
  the relative path passed to each sub-script is correct, all filenames agree.

Standalone usage
----------------
    python pipeline.py                    # base folder = today's date
    python pipeline.py 29-04-2026         # base folder = specific date
"""

import subprocess
import sys
import os
import time
import shutil
from datetime import datetime

# ---------------------------------------------------------------------------
# Import helpers from s3_server so we re-use the same folder-name logic
# without duplicating it.
# ---------------------------------------------------------------------------
try:
    from s3_server import (
        get_s3_servers,
        download_from_server,
        get_set_folders_for_server,
        BATCH_SIZE,
    )
except ImportError as exc:
    print(f"❌  Could not import s3_server: {exc}")
    print("    Make sure s3_server.py is in the same directory as pipeline.py.")
    sys.exit(1)


DEFAULT_JAR_NAME = "pdfremediation-0.0.1-SNAPSHOT.jar"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))


# ===========================================================================
# Helper: derive version_label exactly as every sub-script does it
# ===========================================================================

def _version_label(version_arg: str) -> str:
    """
    Mirror of  version_label = os.path.basename(version)  used in every script.
    Given the relative or absolute path to a set-folder, returns only the leaf name.

    Example:
        "29-04-2026\\KH_29-04-2026_set_1"  →  "KH_29-04-2026_set_1"
        "29-04-2026/KH_29-04-2026_set_1"   →  "KH_29-04-2026_set_1"
    """
    return os.path.basename(version_arg)


# ===========================================================================
# Helper: relative path to pass to sub-scripts (always use forward slash
# separators as a safe string; os.path.relpath keeps OS-specific separators
# but that is fine because sub-scripts do os.path.join(BASE_DIR, version)
# which works on both separators on Windows).
# ===========================================================================

def _set_version(set_folder_abs: str) -> str:
    """
    Return the relative path string from BASE_DIR to the set-folder.
    This is the value passed as  sys.argv[1]  to pac.py / prep.py / slack.py.
    """
    return os.path.relpath(set_folder_abs, BASE_DIR)


# ===========================================================================
# Sub-script runners
# ===========================================================================

def _run(script: str, args: list, label: str):
    """
    Run a Python sub-script and abort the pipeline on failure.
    All sub-scripts live in BASE_DIR; we run them with cwd=BASE_DIR.
    """
    cmd = [sys.executable, os.path.join(BASE_DIR, script)] + [str(a) for a in args]
    print(f"  ▶  {label}")
    result = subprocess.run(cmd, cwd=BASE_DIR)
    if result.returncode != 0:
        print(f"  ❌  '{label}' failed (exit {result.returncode}). Stopping pipeline.")
        sys.exit(result.returncode)
    print(f"  ✅  '{label}' completed.\n")


def run_pac(set_version_arg: str):
    label = f"PAC  → {_version_label(set_version_arg)}"
    _run("pac.py", [set_version_arg], label)


def run_prep(set_version_arg: str, jar_name: str):
    label = f"PREP → {_version_label(set_version_arg)}"
    _run("prep.py", [set_version_arg, jar_name], label)


def run_slack(set_version_arg: str):
    label = f"Slack → {_version_label(set_version_arg)}"
    _run("slack.py", [set_version_arg], label)


# ===========================================================================
# Pre-flight checks
# ===========================================================================

def _ensure_input_pdfs(set_version_arg: str) -> bool:
    """
    Return True if the set-folder contains at least one PDF, False otherwise.
    A False result causes the caller to skip this set gracefully.
    """
    folder = os.path.join(BASE_DIR, set_version_arg)
    if not os.path.isdir(folder):
        print(f"  ❌  Set folder not found: {folder}")
        sys.exit(1)

    pdfs = [f for f in os.listdir(folder) if f.lower().endswith(".pdf")]
    if not pdfs:
        print(f"  ⚠️  No PDF files found in: {folder}")
        print("     Skipping this set.\n")
        return False
    return True


def _ensure_prep_jar(set_version_arg: str) -> str:
    """
    Copy the JAR from the project root into the set-folder if needed.
    Returns the JAR filename to pass to prep.py.
    Exits with an error message if the JAR can't be found.
    """
    set_folder  = os.path.join(BASE_DIR, set_version_arg)
    jar_root    = os.path.join(BASE_DIR, DEFAULT_JAR_NAME)
    jar_dest    = os.path.join(set_folder, DEFAULT_JAR_NAME)

    if not os.path.exists(jar_dest):
        if os.path.exists(jar_root):
            print(f"  📦  Auto-copying JAR → '{_version_label(set_version_arg)}'")
            shutil.copy2(jar_root, jar_dest)
        else:
            print(f"  ⚠️  Master JAR '{DEFAULT_JAR_NAME}' not found in project root.")
            print("     Please place it there and re-run.")
            sys.exit(1)

    print(f"  🧩  Using JAR: {DEFAULT_JAR_NAME}")
    return DEFAULT_JAR_NAME


def _ensure_stage_outputs_for_slack(set_version_arg: str) -> bool:
    """
    Verify that PAC and PREP output summary files exist before running Slack.

    File names use  version_label = os.path.basename(set_version_arg)
    which exactly mirrors what pac.py and prep.py produce.

    Returns True if both files exist, False otherwise.
    """
    label       = _version_label(set_version_arg)   # == os.path.basename(version) inside sub-scripts
    set_folder  = os.path.join(BASE_DIR, set_version_arg)

    # pac.py  → pac_results/PAC_Final_Summary_{label}.xlsx
    pac_summary  = os.path.join(set_folder, "pac_results",  f"PAC_Final_Summary_{label}.xlsx")
    # prep.py → prep_results/prep_final_summary_{label}.xlsx
    prep_summary = os.path.join(set_folder, "prep_results", f"prep_final_summary_{label}.xlsx")

    missing = [p for p in (pac_summary, prep_summary) if not os.path.exists(p)]
    if missing:
        print("  ⚠️  Required summary files are missing for Slack stage:")
        for p in missing:
            print(f"      - {p}")
        return False
    return True


# ===========================================================================
# Single-set pipeline
# ===========================================================================

def process_one_set(set_folder_abs: str):
    """
    Run the full PAC → PREP → Slack pipeline for a single set-folder.

    Parameters
    ----------
    set_folder_abs : str
        Absolute path to the set-folder, e.g.
        C:\\...\\project\\29-04-2026\\KH_29-04-2026_set_1
    """
    sv  = _set_version(set_folder_abs)    # relative path  e.g. 29-04-2026\\KH_29-04-2026_set_1
    lbl = _version_label(sv)              # leaf name      e.g. KH_29-04-2026_set_1

    print(f"\n{'='*65}")
    print(f"🔄  PROCESSING SET : {lbl}")
    print(f"    Folder         : {set_folder_abs}")
    print(f"    version arg    : {sv}")
    print(f"    version_label  : {lbl}")
    print(f"{'='*65}\n")

    # ── Guard: PDFs must exist ───────────────────────────────────────────────
    if not _ensure_input_pdfs(sv):
        return   # gracefully skip empty set

    # ── Stage 1: PAC ─────────────────────────────────────────────────────────
    print(f"{'─'*50}")
    print(f"  STAGE 1: PAC  |  {lbl}")
    print(f"{'─'*50}")
    run_pac(sv)
    print("  ⏳  Waiting 5 s for PAC to release file locks …")
    time.sleep(5)

    # ── Stage 2: PREP ────────────────────────────────────────────────────────
    print(f"{'─'*50}")
    print(f"  STAGE 2: PREP  |  {lbl}")
    print(f"{'─'*50}")
    jar_name = _ensure_prep_jar(sv)
    run_prep(sv, jar_name)

    # ── Stage 3: Slack ───────────────────────────────────────────────────────
    print(f"{'─'*50}")
    print(f"  STAGE 3: Slack  |  {lbl}")
    print(f"{'─'*50}")
    if _ensure_stage_outputs_for_slack(sv):
        run_slack(sv)
    else:
        print(f"  ⚠️  Skipping Slack stage for set '{lbl}' (one or more outputs missing).\n")

    print(f"\n  🎉  Set '{lbl}' completed successfully.\n")


# ===========================================================================
# Main pipeline
# ===========================================================================

def run_pipeline(base_version: str):
    """
    Full pipeline for all servers and all their set-folders.

    Steps
    -----
    1. Download from every S3 server → creates set-folders in base_folder.
    2. For each server, iterate its sets in numeric order:
         set_1 → PAC/PREP/Slack → set_2 → PAC/PREP/Slack → …
    3. After all sets of server 1 are done, move to server 2, etc.

    Parameters
    ----------
    base_version : str
        The top-level date folder name, e.g. "29-04-2026".
    """
    print(f"\n{'#'*65}")
    print(f"🚀  PIPELINE START")
    print(f"    Base folder  : {base_version}")
    print(f"    Started at   : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"{'#'*65}\n")

    base_folder = os.path.join(BASE_DIR, base_version)
    date_str    = datetime.now().strftime("%d-%m-%Y")

    # ── Step 1: Download from all S3 servers ─────────────────────────────────
    print("─"*65)
    print("STEP 1 / 2  —  S3 Download")
    print("─"*65)

    servers = get_s3_servers()
    if not servers:
        print("❌  No S3 server configurations found. Exiting.")
        sys.exit(1)

    os.makedirs(base_folder, exist_ok=True)

    # server_name → [absolute set-folder paths, …]
    server_sets: dict = {}

    for server_config in servers:
        srv_name = server_config["name"]
        print(f"\n📡  Downloading from server: {srv_name}")
        set_folders = download_from_server(server_config, base_folder)

        if not set_folders:
            # Downloads failed or bucket was empty; look for existing folders
            print(f"  ℹ️  No new downloads for '{srv_name}'. Checking for existing set-folders …")
            set_folders = get_set_folders_for_server(base_folder, srv_name, date_str)
            if set_folders:
                print(f"  ✅  Found {len(set_folders)} existing set-folder(s) for '{srv_name}'.")
            else:
                print(f"  ⚠️  No set-folders found for '{srv_name}'. This server will be skipped.")

        server_sets[srv_name] = set_folders

    # ── Step 2: Process each server's sets in order ───────────────────────────
    print("\n" + "─"*65)
    print("STEP 2 / 2  —  PAC → PREP → Slack  (per set, per server)")
    print("─"*65)

    total_sets_processed = 0

    for server_config in servers:
        srv_name    = server_config["name"]
        set_folders = server_sets.get(srv_name, [])

        if not set_folders:
            print(f"\n⚠️  No set-folders to process for server '{srv_name}'. Skipping.\n")
            continue

        print(f"\n{'━'*65}")
        print(f"🖥️   SERVER : {srv_name}")
        print(f"    Sets    : {len(set_folders)}")
        print(f"    Order   : {', '.join(os.path.basename(f) for f in set_folders)}")
        print(f"{'━'*65}")

        for idx, set_folder_abs in enumerate(set_folders, start=1):
            lbl = os.path.basename(set_folder_abs)
            print(f"\n  [{idx}/{len(set_folders)}]  Starting set: {lbl}")
            process_one_set(set_folder_abs)
            total_sets_processed += 1

        print(f"\n✅  All sets for server '{srv_name}' completed.")

    # ── Done ─────────────────────────────────────────────────────────────────
    print(f"\n{'#'*65}")
    print(f"🎉  PIPELINE COMPLETE")
    print(f"    Sets processed : {total_sets_processed}")
    print(f"    Finished at    : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"    Base folder    : {base_folder}")
    print(f"{'#'*65}\n")


# ===========================================================================
# Standalone entry point
# ===========================================================================

if __name__ == "__main__":
    if len(sys.argv) > 1:
        version = sys.argv[1]
    else:
        version = datetime.now().strftime("%d-%m-%Y")

    run_pipeline(version)