"""
Extract all attachments from .msg files in a folder into a single output folder.

Requirements:
    pip install extract-msg

Usage:
    python extract_attachments.py
    - Edit INPUT_DIR and OUTPUT_DIR below before running.
"""

import os
import sys
import extract_msg

# ── Configure these two paths ─────────────────────────────────────────────────
INPUT_DIR = r"C:\Users\DimitriHatzi_v3iy4ep\Metform Group Pty Ltd\07 - PROJECTS - Documents\01_PROJECTS\0212_FREMANTLE_ADCO\09_PRODUCTION\ISSUE #11"
OUTPUT_DIR = r"C:\Users\DimitriHatzi_v3iy4ep\Metform Group Pty Ltd\07 - PROJECTS - Documents\01_PROJECTS\0212_FREMANTLE_ADCO\09_PRODUCTION\ISSUE #11\attachments"
# ─────────────────────────────────────────────────────────────────────────────

RECURSIVE = True  # Set to False to only scan the top-level folder


def safe_filename(dest_dir, filename):
    """Return a unique path in dest_dir, appending (1), (2), … if needed."""
    base, ext = os.path.splitext(filename)
    candidate = os.path.join(dest_dir, filename)
    counter = 1
    while os.path.exists(candidate):
        candidate = os.path.join(dest_dir, f"{base} ({counter}){ext}")
        counter += 1
    return candidate


def collect_msg_files(root, recursive):
    if recursive:
        for dirpath, _, files in os.walk(root):
            for f in files:
                if f.lower().endswith(".msg"):
                    yield os.path.join(dirpath, f)
    else:
        for f in os.listdir(root):
            if f.lower().endswith(".msg"):
                yield os.path.join(root, f)


def main():
    if not os.path.isdir(INPUT_DIR):
        print(f"ERROR: Input directory not found:\n  {INPUT_DIR}")
        sys.exit(1)

    os.makedirs(OUTPUT_DIR, exist_ok=True)

    msg_files = list(collect_msg_files(INPUT_DIR, RECURSIVE))
    if not msg_files:
        print("No .msg files found in the input directory.")
        sys.exit(0)

    print(f"Found {len(msg_files)} .msg file(s). Extracting attachments...\n")

    total_attachments = 0
    errors = []

    for msg_path in msg_files:
        rel = os.path.relpath(msg_path, INPUT_DIR)
        try:
            with extract_msg.openMsg(msg_path) as msg:
                attachments = msg.attachments
                if not attachments:
                    print(f"  [no attachments]  {rel}")
                    continue
                for att in attachments:
                    name = att.longFilename or att.shortFilename or "unnamed_attachment"
                    dest = safe_filename(OUTPUT_DIR, name)
                    att.save(customPath=OUTPUT_DIR, customFilename=os.path.basename(dest))
                    total_attachments += 1
                print(f"  [{len(attachments):>3} attachment(s)]  {rel}")
        except Exception as exc:
            errors.append((rel, str(exc)))
            print(f"  [ERROR]           {rel}  →  {exc}")

    print(f"\nDone. {total_attachments} attachment(s) saved to:\n  {OUTPUT_DIR}")
    if errors:
        print(f"\n{len(errors)} file(s) had errors (listed above).")


if __name__ == "__main__":
    main()
