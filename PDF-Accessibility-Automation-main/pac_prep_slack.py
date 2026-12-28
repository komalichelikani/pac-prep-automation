import subprocess
import sys
import os
import time
from datetime import datetime


# =====================================
# DEFAULT JAR NAME (fallback)
# =====================================
DEFAULT_JAR_NAME = "pdfremediation-0.0.1-SNAPSHOT.jar"


# =====================================
# RUN PAC SCRIPT
# =====================================
def run_pac(version):
    print("🔹 Running PAC script...")

    result = subprocess.run(["python", "pac.py", version])

    if result.returncode != 0:
        print("❌ PAC script failed. Stopping pipeline.")
        sys.exit(1)

    print("✅ PAC script completed.\n")


# =====================================
# RUN PREP SCRIPT
# =====================================
def run_prep(version, jar_version):
    print("🔹 Running PREP script...")

    result = subprocess.run(["python", "prep.py", version, jar_version])

    if result.returncode != 0:
        print("❌ PREP script failed. Stopping pipeline.")
        sys.exit(1)

    print("✅ PREP script completed.\n")


# =====================================
# RUN SLACK SCRIPT
# =====================================
def run_slack(version):
    print("🔹 Running SLACK + COMPARISON script...")

    result = subprocess.run(["python", "slack.py", version])

    if result.returncode != 0:
        print("❌ Slack script failed.")
        sys.exit(1)

    print("✅ Slack script completed.\n")


# =====================================
# CHECKS
# =====================================
def _ensure_input_pdfs(version):
    base_dir = os.path.dirname(os.path.abspath(__file__))
    version_dir = os.path.join(base_dir, version)

    if not os.path.isdir(version_dir):
        print(f"❌ Version folder not found: {version_dir}")
        print("Add input PDF files to process in this folder and run again.")
        sys.exit(0)

    pdfs = [f for f in os.listdir(version_dir) if f.lower().endswith(".pdf")]
    if not pdfs:
        print(f"⚠️  No input PDF files found in: {version_dir}")
        print("Add input PDF files to process in this folder and run again.")
        sys.exit(0)


def _ensure_stage_outputs_for_slack(version):
    base_dir = os.path.dirname(os.path.abspath(__file__))
    version_label = os.path.basename(version)
    pac_summary  = os.path.join(base_dir, version, "pac_results",  f"PAC_Final_Summary_{version_label}.xlsx")
    prep_summary = os.path.join(base_dir, version, "prep_results", f"prep_final_summary_{version_label}.xlsx")

    missing = []
    if not os.path.exists(pac_summary):
        missing.append(pac_summary)
    if not os.path.exists(prep_summary):
        missing.append(prep_summary)

    if missing:
        print("⚠️  Required summary files are missing. Skipping Slack/comparison stage.")
        for path in missing:
            print(f"   - Missing: {path}")
        sys.exit(0)


def _resolve_jar_version(jar_version_arg):
    """
    Resolve the jar version to use.
    - If a jar_version was passed (e.g. '18_03_2026'), use it directly.
    - Otherwise fall back to the DEFAULT_JAR_NAME stem.
    """
    if jar_version_arg:
        return jar_version_arg

    # Fallback: strip the extension and known prefix
    stem = DEFAULT_JAR_NAME.replace("pdfremediation-0.0.1-SNAPSHOT_", "").replace(".jar", "")
    print(f"⚠️  No jar_version provided, using fallback: {stem}")
    return stem


# =====================================
# MAIN PIPELINE FUNCTION
# =====================================
def run_pipeline(version, jar_version):

    print(f"\n🚀 Starting Local Pipeline (PAC → PREP → SLACK)")
    print(f"   Version    : {version}")
    print(f"   JAR version: {jar_version}\n")

    base_dir = os.path.dirname(os.path.abspath(__file__))
    version_dir = os.path.join(base_dir, version)

    if not os.path.isdir(version_dir):
        print(f"❌ Version folder not found: {version_dir}")
        sys.exit(1)

    # Discover sub-server folders (same pattern as the S3 pipeline)
    server_subfolders = [
        f for f in os.listdir(version_dir)
        if os.path.isdir(os.path.join(version_dir, f))
        and not f.startswith(".")           # ignore hidden
        and f not in ("pac_results", "pac_processed", "pac_skipped",
                      "prep_results", "prep_processed", "prep_skipped", "working")
    ]

    # If no subfolders, process the root version folder directly
    pdfs_in_root = [f for f in os.listdir(version_dir) if f.lower().endswith(".pdf")]
    if not server_subfolders and pdfs_in_root:
        server_subfolders = ["."]

    if not server_subfolders:
        print(f"⚠️  No server sub-folders or PDF files found in: {version_dir}")
        sys.exit(0)

    for subfolder in server_subfolders:
        sub_version = version if subfolder == "." else os.path.normpath(os.path.join(version, subfolder))

        print(f"\n{'='*60}")
        print(f"🔄  EXECUTING PIPELINE FOR: {sub_version}")
        print(f"{'='*60}\n")

        # ── Step 1: PAC ──────────────────────────────────────────
        _ensure_input_pdfs(sub_version)
        run_pac(sub_version)

        print("⏳ Waiting for PAC to release file locks...")
        time.sleep(5)

        # ── Step 2: PREP ─────────────────────────────────────────
        run_prep(sub_version, jar_version)

        # ── Step 3: SLACK ────────────────────────────────────────
        _ensure_stage_outputs_for_slack(sub_version)
        run_slack(sub_version)

    print("\n🎉 ALL PIPELINE TASKS COMPLETED SUCCESSFULLY!")


# =====================================
# ENTRY POINT
# =====================================
if __name__ == "__main__":

    # Usage:
    #   python pipeline_local.py <version> [jar_version]
    #
    # Examples:
    #   python pipeline_local.py v1 18_03_2026
    #   python pipeline_local.py v1               ← uses fallback JAR

    if len(sys.argv) > 1:
        version = sys.argv[1]
    else:
        version = datetime.now().strftime("%d-%m-%Y")

    jar_version_arg = sys.argv[2] if len(sys.argv) > 2 else ""
    jar_version = _resolve_jar_version(jar_version_arg)

    run_pipeline(version, jar_version)
