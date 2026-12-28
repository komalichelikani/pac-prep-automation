import os
import sys
import boto3
from datetime import datetime
from dotenv import load_dotenv

# ---------------------------------------------------------------------------
# Load .env file (if present)
# ---------------------------------------------------------------------------
load_dotenv()

# ---------------------------------------------------------------------------
# Fallback / default credentials (used when no SERVER_N_* env vars exist)
# ---------------------------------------------------------------------------
DEFAULT_AWS_ACCESS_KEY_ID     = os.getenv("AWS_ACCESS_KEY_ID",     "YOUR_AWS_ACCESS_KEY_ID")
DEFAULT_AWS_SECRET_ACCESS_KEY = os.getenv("AWS_SECRET_ACCESS_KEY", "YOUR_AWS_SECRET_ACCESS_KEY")
DEFAULT_AWS_REGION            = os.getenv("AWS_REGION",            "us-east-1")
DEFAULT_S3_BUCKET_NAME        = os.getenv("S3_BUCKET_NAME",        "ce-kdlhnt-atag")

# ---------------------------------------------------------------------------
# How many PDFs go into each set-folder
# ---------------------------------------------------------------------------
BATCH_SIZE = 100


# ---------------------------------------------------------------------------
# Server discovery
# ---------------------------------------------------------------------------

def get_s3_servers():
    """
    Return a list of server-config dicts.

    Reads SERVER_1_*, SERVER_2_*, … from env vars.
    Falls back to the hard-coded defaults when none are found.
    """
    servers = []

    i = 1
    while True:
        ak  = os.getenv(f"SERVER_{i}_AWS_ACCESS_KEY_ID")
        sk  = os.getenv(f"SERVER_{i}_AWS_SECRET_ACCESS_KEY")
        reg = os.getenv(f"SERVER_{i}_AWS_REGION")
        bkt = os.getenv(f"SERVER_{i}_S3_BUCKET_NAME")

        if ak and sk and bkt:
            server_name = os.getenv(f"SERVER_{i}_NAME", f"Server{i}")
            servers.append({
                "access_key": ak,
                "secret_key": sk,
                "region":     reg or "us-east-1",
                "bucket":     bkt,
                "name":       server_name,
            })
            i += 1
        else:
            break

    if not servers:
        servers.append({
            "access_key": DEFAULT_AWS_ACCESS_KEY_ID,
            "secret_key": DEFAULT_AWS_SECRET_ACCESS_KEY,
            "region":     DEFAULT_AWS_REGION,
            "bucket":     DEFAULT_S3_BUCKET_NAME,
            "name":       "Default",
        })

    return servers


# ---------------------------------------------------------------------------
# S3 client factory
# ---------------------------------------------------------------------------

def get_s3_client(server_config):
    return boto3.client(
        "s3",
        region_name=          server_config["region"],
        aws_access_key_id=    server_config["access_key"],
        aws_secret_access_key=server_config["secret_key"],
    )


# ---------------------------------------------------------------------------
# Core download + batching logic
# ---------------------------------------------------------------------------

def download_from_server(server_config, base_folder):
    """
    Download all *_tagged.pdf files from a single S3 bucket.

    Files are placed into numbered set-folders inside *base_folder*:
        <base_folder>/<server_name>_<date>_set_1/
        <base_folder>/<server_name>_<date>_set_2/
        …

    Returns
    -------
    list[str]
        Absolute paths to every set-folder that was created (in order).
        Empty list when nothing was downloaded.
    """
    s3          = get_s3_client(server_config)
    bucket_name = server_config["bucket"]
    server_name = server_config["name"]
    date_str    = datetime.now().strftime("%d-%m-%Y")
    paginator   = s3.get_paginator("list_objects_v2")

    print(f"\n{'='*55}")
    print(f"📡  Connecting to [{server_name}]  |  Bucket: {bucket_name}")
    print(f"{'='*55}")
    print("🔍  Scanning bucket for *_tagged/ folders …\n")

    # ── Step 1: collect *_tagged/ prefixes ──────────────────────────────────
    tagged_folders = set()
    try:
        for page in paginator.paginate(Bucket=bucket_name):
            for obj in page.get("Contents", []):
                key = obj["Key"]
                if "/" in key:
                    folder = key.split("/")[0] + "/"
                    if folder.endswith("_tagged/"):
                        tagged_folders.add(folder)
    except Exception as exc:
        print(f"❌  Failed to list objects in bucket '{bucket_name}': {exc}")
        return []

    if not tagged_folders:
        print("⚠️  No *_tagged/ folders found in this bucket.")
        return []

    print(f"📂  Found tagged folders: {sorted(tagged_folders)}\n")

    # ── Step 2: collect the full list of *_tagged.pdf keys to download ──────
    keys_to_download = []
    for prefix in sorted(tagged_folders):
        print(f"📁  Scanning: {prefix}")
        try:
            for page in paginator.paginate(Bucket=bucket_name, Prefix=prefix):
                for obj in page.get("Contents", []):
                    key = obj["Key"]
                    if key.endswith("/"):
                        continue
                    file_name = os.path.basename(key)
                    if file_name.lower().endswith("_tagged.pdf"):
                        keys_to_download.append((key, file_name))
        except Exception as exc:
            print(f"  ❌  Failed to scan prefix '{prefix}': {exc}")

    total = len(keys_to_download)
    if total == 0:
        print("\n⚠️  No *_tagged.pdf files found across all tagged folders.")
        return []

    print(f"\n📄  Total files to download: {total}")
    print(f"📦  Batch size             : {BATCH_SIZE}")
    num_sets = (total + BATCH_SIZE - 1) // BATCH_SIZE
    print(f"🗂️   Number of sets         : {num_sets}\n")

    # ── Step 3: download in batches of BATCH_SIZE ────────────────────────────
    created_set_folders = []
    downloaded_total, skipped_total, failed_total = 0, 0, 0

    for set_index, batch_start in enumerate(range(0, total, BATCH_SIZE), start=1):
        batch = keys_to_download[batch_start : batch_start + BATCH_SIZE]

        # Folder name: {server_name}_{date}_set_N
        set_folder_name = f"{server_name}_{date_str}_set_{set_index}"
        set_folder_path = os.path.join(base_folder, set_folder_name)
        os.makedirs(set_folder_path, exist_ok=True)
        created_set_folders.append(set_folder_path)

        print(f"  ┌─ Set {set_index}/{num_sets}: '{set_folder_name}'  ({len(batch)} files)")

        downloaded, skipped, failed = 0, 0, 0

        for key, file_name in batch:
            local_path = os.path.join(set_folder_path, file_name)

            if os.path.exists(local_path):
                print(f"  │  ⏩  Exists  : {file_name}")
                skipped += 1
                continue

            # BUG FIX: retry up to 2 times on transient network errors so a
            # single timeout doesn't permanently mark the file as failed.
            _download_ok = False
            for _attempt in range(3):
                try:
                    s3.download_file(bucket_name, key, local_path)
                    _download_ok = True
                    break
                except Exception as exc:
                    print(f"  │  ⚠️  Attempt {_attempt + 1}/3 failed: {file_name} → {exc}")
                    if _attempt < 2:
                        import time as _t; _t.sleep(2)

            if _download_ok:
                print(f"  │  ✅  Downloaded: {file_name}")
                downloaded += 1
            else:
                print(f"  │  ❌  Gave up   : {file_name}")
                failed += 1

        downloaded_total += downloaded
        skipped_total    += skipped
        failed_total     += failed

        print(f"  └─ Set {set_index} summary  |  ✅ {downloaded}  ⏩ {skipped}  ❌ {failed}\n")

    # ── Overall summary ──────────────────────────────────────────────────────
    print(f"{'─'*55}")
    print(f"📊  [{server_name}] Overall download summary")
    print(f"    ✅  Downloaded : {downloaded_total}")
    print(f"    ⏩  Skipped    : {skipped_total}")
    print(f"    ❌  Failed     : {failed_total}")
    print(f"    🗂️   Sets created: {len(created_set_folders)}")
    print(f"{'─'*55}\n")

    return created_set_folders


# ---------------------------------------------------------------------------
# Public helper – used by pipeline.py to discover existing set-folders
# ---------------------------------------------------------------------------

def get_set_folders_for_server(base_folder, server_name, date_str=None):
    """
    Scan *base_folder* and return sorted list of paths that match the
    pattern  <server_name>_<date_str>_set_<N>.

    If *date_str* is None the current date is used.
    """
    if date_str is None:
        date_str = datetime.now().strftime("%d-%m-%Y")

    prefix = f"{server_name}_{date_str}_set_"
    matches = []

    if not os.path.isdir(base_folder):
        return matches

    for entry in os.listdir(base_folder):
        if entry.startswith(prefix) and os.path.isdir(os.path.join(base_folder, entry)):
            # Extract the set number for proper numeric sort
            try:
                set_num = int(entry[len(prefix):])
                matches.append((set_num, os.path.join(base_folder, entry)))
            except ValueError:
                pass

    return [path for _, path in sorted(matches)]


# ---------------------------------------------------------------------------
# Main – can be run standalone:
#   python s3_server.py [output_dir_name]
# ---------------------------------------------------------------------------

def main():
    """
    Standalone entry point.

    Usage:
        python s3_server.py              # base folder = today's date
        python s3_server.py 29-04-2026   # base folder = given name
    """
    if len(sys.argv) > 1:
        output_dir_name = sys.argv[1]
    else:
        output_dir_name = datetime.now().strftime("%d-%m-%Y")

    base_dir    = os.path.dirname(os.path.abspath(__file__))
    base_folder = os.path.join(base_dir, output_dir_name)
    os.makedirs(base_folder, exist_ok=True)

    servers = get_s3_servers()
    if not servers:
        print("❌  No S3 server configurations found. Exiting.")
        return

    all_created = {}   # server_name -> [set_folder, …]

    for server_config in servers:
        folders = download_from_server(server_config, base_folder)
        all_created[server_config["name"]] = folders

    # Print final manifest
    print("\n" + "="*55)
    print("📋  DOWNLOAD MANIFEST")
    print("="*55)
    for srv_name, folders in all_created.items():
        print(f"\n  Server: {srv_name}  ({len(folders)} sets)")
        for f in folders:
            print(f"    → {os.path.basename(f)}")

    print("\n✅  All downloads complete.")


if __name__ == "__main__":
    main()