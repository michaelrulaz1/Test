"""
Microsoft Teams Local Chat Extractor
=====================================
Extracts locally cached chat messages from Microsoft Teams' IndexedDB/LevelDB storage.
Works with Classic Teams (1.x) on Windows. Run this on the offline laptop.

Requirements:
    pip install plyvel

Usage:
    python extract_teams_chat.py
    python extract_teams_chat.py --output ./teams_export
    python extract_teams_chat.py --path "C:\\custom\\path\\to\\leveldb"
"""

import os
import sys
import re
import json
import argparse
import platform
from pathlib import Path
from datetime import datetime, timezone


# ---------------------------------------------------------------------------
# LevelDB candidate paths
# ---------------------------------------------------------------------------

def find_teams_leveldb_paths():
    """Return all plausible Teams IndexedDB LevelDB directories."""
    candidates = []

    if platform.system() == "Windows":
        app_data = os.environ.get("APPDATA", "")
        local_app_data = os.environ.get("LOCALAPPDATA", "")

        # Classic Teams (Electron / Teams 1.x)
        classic_roots = [
            os.path.join(app_data, "Microsoft", "Teams"),
        ]
        for root in classic_roots:
            idb_root = os.path.join(root, "IndexedDB")
            if os.path.isdir(idb_root):
                for entry in os.listdir(idb_root):
                    full = os.path.join(idb_root, entry)
                    if os.path.isdir(full) and entry.endswith(".leveldb"):
                        candidates.append(full)

        # New Teams (Teams 2.x / MSIX package)
        msix_base = os.path.join(
            local_app_data, "Packages", "MSTeams_8wekyb3d8bbwe",
            "LocalCache", "Microsoft", "MSTeams"
        )
        if os.path.isdir(msix_base):
            for dirpath, dirnames, _ in os.walk(msix_base):
                for d in dirnames:
                    if d.endswith(".leveldb") or d == "leveldb":
                        candidates.append(os.path.join(dirpath, d))

    elif platform.system() == "Darwin":
        home = Path.home()
        idb_root = home / "Library" / "Application Support" / "Microsoft Teams" / "IndexedDB"
        if idb_root.is_dir():
            for entry in idb_root.iterdir():
                if entry.is_dir() and entry.name.endswith(".leveldb"):
                    candidates.append(str(entry))

    elif platform.system() == "Linux":
        home = Path.home()
        idb_root = home / ".config" / "Microsoft" / "Microsoft Teams" / "IndexedDB"
        if idb_root.is_dir():
            for entry in idb_root.iterdir():
                if entry.is_dir() and entry.name.endswith(".leveldb"):
                    candidates.append(str(entry))

    return candidates


# ---------------------------------------------------------------------------
# LevelDB reader (requires plyvel)
# ---------------------------------------------------------------------------

def read_leveldb(db_path):
    """Yield (key_bytes, value_bytes) from a LevelDB directory."""
    try:
        import plyvel
    except ImportError:
        print("[ERROR] 'plyvel' is not installed. Run:  pip install plyvel")
        sys.exit(1)

    try:
        db = plyvel.DB(db_path, create_if_missing=False)
    except Exception as exc:
        print(f"[WARN] Could not open {db_path}: {exc}")
        return

    try:
        for key, value in db:
            yield key, value
    finally:
        db.close()


# ---------------------------------------------------------------------------
# Fallback: raw binary scan (no plyvel, works on .ldb / .log files)
# ---------------------------------------------------------------------------

_JSON_RE = re.compile(rb'\{[^\x00]{20,}\}')

def raw_scan_leveldb(db_path):
    """
    Poor-man's extraction: scan .ldb and .log files for JSON blobs.
    Less accurate than plyvel but requires no native dependency.
    """
    blobs = []
    path = Path(db_path)
    for ext in ("*.ldb", "*.log"):
        for fpath in path.glob(ext):
            try:
                data = fpath.read_bytes()
                for m in _JSON_RE.finditer(data):
                    blob = m.group(0)
                    try:
                        obj = json.loads(blob.decode("utf-8", errors="replace"))
                        blobs.append(obj)
                    except json.JSONDecodeError:
                        pass
            except OSError:
                pass
    return blobs


# ---------------------------------------------------------------------------
# Message parsing helpers
# ---------------------------------------------------------------------------

def _ts_to_str(ts):
    """Convert a millisecond or second epoch timestamp to ISO string."""
    if ts is None:
        return ""
    try:
        ts = int(ts)
        # Teams uses milliseconds
        if ts > 1e12:
            ts //= 1000
        return datetime.fromtimestamp(ts, tz=timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    except (ValueError, OSError):
        return str(ts)


def _extract_text(content):
    """Strip simple HTML tags that Teams embeds in message bodies."""
    if not content:
        return ""
    text = re.sub(r'<[^>]+>', '', str(content))
    return text.strip()


def looks_like_message(obj):
    """Return True if the dict looks like a Teams chat message."""
    if not isinstance(obj, dict):
        return False
    # Must have some body / content
    has_body = any(k in obj for k in ("content", "body", "text", "messageText"))
    # Must have a sender or conversation hint
    has_sender = any(k in obj for k in (
        "from", "sender", "creator", "createdBy",
        "imdisplayname", "displayName",
    ))
    has_time = any(k in obj for k in (
        "originalarrivaltime", "composetime", "createdDateTime",
        "timestamp", "time",
    ))
    return has_body and (has_sender or has_time)


def parse_message(obj):
    """Normalise a raw dict into a simple message record."""
    def get(*keys):
        for k in keys:
            v = obj.get(k)
            if v is not None:
                return v
            # case-insensitive fallback
            for ok, ov in obj.items():
                if ok.lower() == k.lower() and ov is not None:
                    return ov
        return None

    # Sender name
    sender = (
        get("imdisplayname", "displayName")
        or _nested(obj, "from", "user", "displayName")
        or _nested(obj, "sender", "user", "displayName")
        or _nested(obj, "createdBy", "user", "displayName")
        or get("from", "sender", "creator")
        or "Unknown"
    )

    # Timestamp
    raw_ts = get(
        "originalarrivaltime", "composetime",
        "createdDateTime", "timestamp", "time"
    )
    timestamp = _ts_to_str(raw_ts)

    # Body
    body_raw = get("content", "body", "text", "messageText")
    if isinstance(body_raw, dict):
        body_raw = body_raw.get("content") or body_raw.get("text") or str(body_raw)
    body = _extract_text(body_raw)

    # Thread / conversation ID
    thread_id = get(
        "conversationid", "conversationId",
        "threadid", "threadId",
        "chatId",
    ) or "unknown_thread"

    return {
        "thread_id": str(thread_id),
        "timestamp": timestamp,
        "sender": str(sender),
        "body": body,
        "_raw": obj,
    }


def _nested(d, *keys):
    """Safe nested dict access."""
    for k in keys:
        if not isinstance(d, dict):
            return None
        d = d.get(k)
    return d


# ---------------------------------------------------------------------------
# Main extraction logic
# ---------------------------------------------------------------------------

def extract_from_leveldb(db_path, use_raw_fallback=False):
    messages = []

    if use_raw_fallback:
        print(f"  [raw scan] {db_path}")
        blobs = raw_scan_leveldb(db_path)
        for obj in blobs:
            if looks_like_message(obj):
                messages.append(parse_message(obj))
        return messages

    print(f"  [plyvel]   {db_path}")
    for _key, value in read_leveldb(db_path):
        # Values are often length-prefixed or have a 1-byte type tag.
        # Try decoding the value directly, and also skip the first byte.
        for attempt in (value, value[1:] if len(value) > 1 else b""):
            try:
                text = attempt.decode("utf-8", errors="strict")
                obj = json.loads(text)
                if isinstance(obj, list):
                    for item in obj:
                        if looks_like_message(item):
                            messages.append(parse_message(item))
                elif looks_like_message(obj):
                    messages.append(parse_message(obj))
                break
            except (UnicodeDecodeError, json.JSONDecodeError):
                pass

    return messages


# ---------------------------------------------------------------------------
# Output writers
# ---------------------------------------------------------------------------

def write_json(messages, output_dir):
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)

    # Group by thread
    threads = {}
    for m in messages:
        threads.setdefault(m["thread_id"], []).append(m)

    written = []
    for thread_id, msgs in threads.items():
        msgs.sort(key=lambda x: x["timestamp"])
        safe_name = re.sub(r'[^\w\-]', '_', thread_id)[:80]
        fpath = out / f"{safe_name}.json"
        payload = [
            {"timestamp": m["timestamp"], "sender": m["sender"], "body": m["body"]}
            for m in msgs
        ]
        fpath.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        written.append(str(fpath))

    return written


def write_text(messages, output_dir):
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)

    threads = {}
    for m in messages:
        threads.setdefault(m["thread_id"], []).append(m)

    written = []
    for thread_id, msgs in threads.items():
        msgs.sort(key=lambda x: x["timestamp"])
        safe_name = re.sub(r'[^\w\-]', '_', thread_id)[:80]
        fpath = out / f"{safe_name}.txt"
        lines = [f"Thread: {thread_id}", "=" * 60, ""]
        for m in msgs:
            lines.append(f"[{m['timestamp']}] {m['sender']}")
            lines.append(m["body"])
            lines.append("")
        fpath.write_text("\n".join(lines), encoding="utf-8")
        written.append(str(fpath))

    return written


def write_html(messages, output_dir):
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)

    threads = {}
    for m in messages:
        threads.setdefault(m["thread_id"], []).append(m)

    index_links = []
    for thread_id, msgs in threads.items():
        msgs.sort(key=lambda x: x["timestamp"])
        safe_name = re.sub(r'[^\w\-]', '_', thread_id)[:80]
        fname = f"{safe_name}.html"
        fpath = out / fname

        rows = ""
        for m in msgs:
            body_escaped = (m["body"]
                            .replace("&", "&amp;")
                            .replace("<", "&lt;")
                            .replace(">", "&gt;"))
            rows += (
                f'<div class="msg">'
                f'<span class="meta">[{m["timestamp"]}] <b>{m["sender"]}</b></span>'
                f'<p>{body_escaped}</p>'
                f'</div>\n'
            )

        html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<title>Thread: {thread_id}</title>
<style>
  body {{ font-family: sans-serif; max-width: 860px; margin: 2em auto; }}
  .msg {{ border-bottom: 1px solid #eee; padding: .5em 0; }}
  .meta {{ color: #666; font-size: .85em; }}
  p {{ margin: .3em 0 0; white-space: pre-wrap; }}
</style></head><body>
<h2>Thread: {thread_id}</h2>
{rows}
</body></html>"""
        fpath.write_text(html, encoding="utf-8")
        index_links.append((thread_id, fname, len(msgs)))

    # Write index
    index_rows = "\n".join(
        f'<li><a href="{fn}">{tid}</a> ({n} messages)</li>'
        for tid, fn, n in index_links
    )
    index_html = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>Teams Chat Export</title>
<style>body{{font-family:sans-serif;max-width:860px;margin:2em auto;}}</style>
</head><body>
<h1>Teams Chat Export</h1>
<p>Exported {len(messages)} messages across {len(threads)} threads.</p>
<ul>{index_rows}</ul>
</body></html>"""
    (out / "index.html").write_text(index_html, encoding="utf-8")

    return [str(out / "index.html")]


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Extract locally cached Microsoft Teams chat data."
    )
    parser.add_argument(
        "--output", "-o",
        default="teams_export",
        help="Output directory (default: ./teams_export)",
    )
    parser.add_argument(
        "--path", "-p",
        default=None,
        help="Explicit path to a Teams LevelDB directory (auto-detected if omitted).",
    )
    parser.add_argument(
        "--format", "-f",
        choices=["json", "text", "html", "all"],
        default="all",
        help="Output format (default: all)",
    )
    parser.add_argument(
        "--raw",
        action="store_true",
        help="Use raw binary scan instead of plyvel (slower, no native dep needed).",
    )
    args = parser.parse_args()

    # Locate LevelDB paths
    if args.path:
        db_paths = [args.path]
    else:
        db_paths = find_teams_leveldb_paths()

    if not db_paths:
        print(
            "[ERROR] No Teams LevelDB directories found automatically.\n"
            "Try running with --path pointing to your Teams IndexedDB .leveldb folder.\n\n"
            "Common locations on Windows:\n"
            "  %APPDATA%\\Microsoft\\Teams\\IndexedDB\\https_teams.microsoft.com_0.indexeddb.leveldb\n"
            "  %LOCALAPPDATA%\\Packages\\MSTeams_8wekyb3d8bbwe\\LocalCache\\Microsoft\\MSTeams\\...\n"
        )
        sys.exit(1)

    print(f"Found {len(db_paths)} LevelDB path(s):")
    for p in db_paths:
        print(f"  {p}")
    print()

    # Extract
    all_messages = []
    for db_path in db_paths:
        try:
            import plyvel  # noqa: F401
            use_raw = args.raw
        except ImportError:
            print("[WARN] plyvel not available; falling back to raw binary scan.")
            use_raw = True

        msgs = extract_from_leveldb(db_path, use_raw_fallback=use_raw)
        print(f"  -> {len(msgs)} messages found")
        all_messages.extend(msgs)

    # Deduplicate by (thread_id, timestamp, sender, body)
    seen = set()
    unique = []
    for m in all_messages:
        key = (m["thread_id"], m["timestamp"], m["sender"], m["body"][:100])
        if key not in seen:
            seen.add(key)
            unique.append(m)

    print(f"\nTotal unique messages: {len(unique)}")

    if not unique:
        print(
            "\n[INFO] No messages extracted. Possible reasons:\n"
            "  1. Teams has not cached messages locally (check if you opened Teams while offline).\n"
            "  2. The LevelDB path is incorrect.\n"
            "  3. The data format differs from what this script expects.\n"
            "\nTip: Try --raw to use the fallback binary scanner, which is less strict."
        )
        sys.exit(0)

    # Write output
    output_dir = Path(args.output)
    fmt = args.format

    if fmt in ("json", "all"):
        files = write_json(unique, output_dir / "json" if fmt == "all" else output_dir)
        print(f"\n[JSON]  wrote {len(files)} file(s) to {output_dir / 'json' if fmt == 'all' else output_dir}")

    if fmt in ("text", "all"):
        files = write_text(unique, output_dir / "text" if fmt == "all" else output_dir)
        print(f"[TEXT]  wrote {len(files)} file(s) to {output_dir / 'text' if fmt == 'all' else output_dir}")

    if fmt in ("html", "all"):
        files = write_html(unique, output_dir / "html" if fmt == "all" else output_dir)
        print(f"[HTML]  wrote {len(files)} file(s) to {output_dir / 'html' if fmt == 'all' else output_dir}")
        print(f"        Open: {files[0]}")

    print("\nDone.")


if __name__ == "__main__":
    main()
