#!/usr/bin/env python3
"""
IMAP Upload Script
Uploads .eml files to an IMAP server (e.g., cPanel email account).

Features:
  - Throttled uploads (configurable delay between messages)
  - Checkpoint / resume: saves progress to a JSON file so you can stop
    and restart without re-uploading everything
  - Deduplication via Message-ID: skips emails whose Message-ID was
    already uploaded in a previous run
  - Automatic IMAP reconnection with exponential back-off
  - Progress bar with ETA
  - Optional batch size limit (upload N emails then stop)
"""

import os
import sys
import json
import time
import hashlib
import imaplib
import email
import email.policy
import socket
from pathlib import Path
from datetime import datetime, timezone
import argparse
import getpass


# ---------------------------------------------------------------------------
# Checkpoint helpers
# ---------------------------------------------------------------------------

def load_checkpoint(path):
    """Load checkpoint from disk, or return a blank one."""
    path = Path(path)
    if path.exists():
        try:
            with open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            # Normalise legacy formats
            data.setdefault('uploaded_message_ids', [])
            data.setdefault('uploaded_files', [])
            data.setdefault('total_uploaded', len(data['uploaded_files']))
            data.setdefault('total_failed', 0)
            data.setdefault('total_skipped_dedup', 0)
            # Convert list to set for fast lookups
            data['_msg_id_set'] = set(data['uploaded_message_ids'])
            data['_file_set'] = set(data['uploaded_files'])
            return data
        except (json.JSONDecodeError, KeyError) as exc:
            print(f"Warning: could not parse checkpoint file ({exc}). Starting fresh.")
    return _blank_checkpoint()


def _blank_checkpoint():
    return {
        'uploaded_message_ids': [],
        'uploaded_files': [],
        'total_uploaded': 0,
        'total_failed': 0,
        'total_skipped_dedup': 0,
        'last_uploaded_file': None,
        'started_at': datetime.now(timezone.utc).isoformat(),
        'last_activity': None,
        '_msg_id_set': set(),
        '_file_set': set(),
    }


def save_checkpoint(ckpt, path):
    """Persist checkpoint to disk (sets are converted to lists)."""
    path = Path(path)
    serialisable = {k: v for k, v in ckpt.items() if not k.startswith('_')}
    serialisable['last_activity'] = datetime.now(timezone.utc).isoformat()
    tmp = path.with_suffix('.tmp')
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(serialisable, f, indent=2)
    tmp.replace(path)


# ---------------------------------------------------------------------------
# EML helpers
# ---------------------------------------------------------------------------

def extract_message_id(eml_path):
    """Return the Message-ID header from an .eml file, or None."""
    try:
        with open(eml_path, 'rb') as f:
            # Only parse headers to save memory on large attachments
            raw = f.read(65536)
        msg = email.message_from_bytes(raw, policy=email.policy.default)
        mid = msg.get('Message-ID', '').strip()
        return mid if mid else None
    except Exception:
        return None


def content_hash(eml_path):
    """SHA-256 of the full file — fallback dedup key when Message-ID is absent."""
    h = hashlib.sha256()
    with open(eml_path, 'rb') as f:
        for chunk in iter(lambda: f.read(131072), b''):
            h.update(chunk)
    return f"sha256:{h.hexdigest()}"


def dedup_key(eml_path):
    """Return a dedup key: Message-ID if available, otherwise content hash."""
    mid = extract_message_id(eml_path)
    return mid if mid else content_hash(eml_path)


# ---------------------------------------------------------------------------
# IMAP connection manager
# ---------------------------------------------------------------------------

class IMAPConnection:
    """Thin wrapper around imaplib with auto-reconnect."""

    MAX_RETRIES = 5
    BASE_BACKOFF = 2  # seconds

    def __init__(self, server, username, password, mailbox, use_ssl):
        self.server = server
        self.username = username
        self.password = password
        self.mailbox = mailbox
        self.use_ssl = use_ssl
        self._conn = None

    def connect(self):
        if self._conn is not None:
            return
        if self.use_ssl:
            self._conn = imaplib.IMAP4_SSL(self.server)
        else:
            self._conn = imaplib.IMAP4(self.server)
        self._conn.login(self.username, self.password)
        self._conn.select(self.mailbox)

    def disconnect(self):
        if self._conn is None:
            return
        try:
            self._conn.logout()
        except Exception:
            pass
        self._conn = None

    def append(self, eml_bytes):
        """
        APPEND one message, retrying on transient errors.
        Returns True on success, raises on permanent failure.
        """
        last_exc = None
        for attempt in range(1, self.MAX_RETRIES + 1):
            try:
                self.connect()
                result = self._conn.append(self.mailbox, None, None, eml_bytes)
                if result[0] == 'OK':
                    return True
                raise imaplib.IMAP4.error(f"APPEND returned {result}")
            except (imaplib.IMAP4.error, imaplib.IMAP4.abort,
                    socket.error, OSError, BrokenPipeError,
                    ConnectionResetError) as exc:
                last_exc = exc
                self.disconnect()
                if attempt < self.MAX_RETRIES:
                    wait = self.BASE_BACKOFF * (2 ** (attempt - 1))
                    print(f"  Connection error ({exc}). Retrying in {wait}s "
                          f"(attempt {attempt}/{self.MAX_RETRIES})...")
                    time.sleep(wait)
        raise last_exc  # type: ignore[misc]

    def close(self):
        self.disconnect()


# ---------------------------------------------------------------------------
# Progress display
# ---------------------------------------------------------------------------

def fmt_duration(seconds):
    if seconds < 60:
        return f"{int(seconds)}s"
    if seconds < 3600:
        return f"{int(seconds // 60)}m {int(seconds % 60)}s"
    h = int(seconds // 3600)
    m = int((seconds % 3600) // 60)
    return f"{h}h {m}m"


def print_progress(current, total, filename, started, uploaded_count, failed, skipped):
    elapsed = time.time() - started
    rate = uploaded_count / elapsed if elapsed > 0 else 0
    remaining = total - current
    eta = remaining / rate if rate > 0 else 0
    pct = current / total * 100 if total else 0
    bar_width = 30
    filled = int(bar_width * current / total) if total else 0
    bar = '█' * filled + '░' * (bar_width - filled)
    trunc = (filename[:40] + '…') if len(filename) > 40 else filename
    line = (f"\r  {bar} {pct:5.1f}% [{current}/{total}] "
            f"| {trunc:<42s} "
            f"| {rate:.1f}/s | ETA {fmt_duration(eta)}")
    sys.stdout.write(line)
    sys.stdout.flush()


# ---------------------------------------------------------------------------
# Main upload logic
# ---------------------------------------------------------------------------

def upload_directory(
    directory,
    imap_server,
    username,
    password,
    mailbox='INBOX',
    use_ssl=True,
    delay_ms=100,
    checkpoint_path=None,
    batch_size=0,
    dry_run=False,
):
    directory = Path(directory)
    if not directory.exists():
        raise FileNotFoundError(f"Directory not found: {directory}")

    eml_files = sorted(directory.glob('*.eml'))
    if not eml_files:
        print(f"No .eml files found in {directory}")
        return

    total = len(eml_files)
    print(f"Found {total:,} .eml files in {directory}")

    # Checkpoint
    ckpt = load_checkpoint(checkpoint_path) if checkpoint_path else _blank_checkpoint()
    already_done = ckpt['_file_set']
    already_ids = ckpt['_msg_id_set']

    # IMAP connection
    conn = IMAPConnection(imap_server, username, password, mailbox, use_ssl)

    if not dry_run:
        print(f"Connecting to {imap_server} as {username} → {mailbox}")
        conn.connect()
        print("Connected.\n")
    else:
        print("[DRY RUN] No emails will actually be uploaded.\n")

    uploaded = 0
    failed = 0
    skipped = 0
    batch_uploaded = 0
    started = time.time()
    checkpoint_interval = 10  # save every N successful uploads

    try:
        for idx, eml_file in enumerate(eml_files, 1):
            fname = eml_file.name

            # --- already uploaded (file-level) ---
            if fname in already_done:
                skipped += 1
                continue

            # --- dedup by Message-ID / hash ---
            dk = dedup_key(eml_file)
            if dk in already_ids:
                skipped += 1
                ckpt['total_skipped_dedup'] += 1
                # Record the file so we don't re-hash next time
                ckpt['uploaded_files'].append(fname)
                ckpt['_file_set'].add(fname)
                if checkpoint_path and skipped % checkpoint_interval == 0:
                    save_checkpoint(ckpt, checkpoint_path)
                continue

            # --- batch limit ---
            if batch_size > 0 and batch_uploaded >= batch_size:
                print(f"\n\nBatch limit reached ({batch_size}). Stopping.")
                break

            # --- upload ---
            print_progress(idx, total, fname, started, uploaded + 1, failed, skipped)

            if not dry_run:
                try:
                    with open(eml_file, 'rb') as f:
                        eml_bytes = f.read()
                    conn.append(eml_bytes)
                    uploaded += 1
                    batch_uploaded += 1
                except Exception as exc:
                    failed += 1
                    sys.stdout.write(f"\n  ✗ FAILED: {fname} — {exc}\n")
                    # Record so we don't block the loop, but don't mark as uploaded
                    continue
            else:
                uploaded += 1
                batch_uploaded += 1

            # Record success
            ckpt['uploaded_files'].append(fname)
            ckpt['_file_set'].add(fname)
            if dk:
                ckpt['uploaded_message_ids'].append(dk)
                ckpt['_msg_id_set'].add(dk)
            ckpt['total_uploaded'] = ckpt.get('total_uploaded', 0) + 1
            ckpt['last_uploaded_file'] = fname

            # Periodic checkpoint save
            if checkpoint_path and uploaded % checkpoint_interval == 0:
                save_checkpoint(ckpt, checkpoint_path)

            # Throttle
            if delay_ms > 0:
                time.sleep(delay_ms / 1000.0)

    except KeyboardInterrupt:
        print("\n\nInterrupted by user.")
    finally:
        conn.close()
        ckpt['total_failed'] = ckpt.get('total_failed', 0) + failed
        if checkpoint_path:
            save_checkpoint(ckpt, checkpoint_path)
            print(f"Checkpoint saved to {checkpoint_path}")

    # Summary
    elapsed = time.time() - started
    print(f"\n{'─' * 60}")
    print(f"  Upload complete in {fmt_duration(elapsed)}")
    print(f"  Uploaded : {uploaded:,}")
    print(f"  Skipped  : {skipped:,} (already uploaded / duplicate)")
    print(f"  Failed   : {failed:,}")
    print(f"  Total    : {total:,} .eml files in directory")
    if checkpoint_path:
        cum = len(ckpt['uploaded_files'])
        print(f"  Lifetime : {cum:,} uploaded across all runs (checkpoint)")
    print(f"{'─' * 60}")


def upload_single(eml_file, imap_server, username, password,
                  mailbox='INBOX', use_ssl=True):
    """Upload a single .eml file (simple mode, no checkpoint)."""
    eml_file = Path(eml_file)
    if not eml_file.exists():
        raise FileNotFoundError(f"EML file not found: {eml_file}")

    with open(eml_file, 'rb') as f:
        eml_bytes = f.read()

    conn = IMAPConnection(imap_server, username, password, mailbox, use_ssl)
    try:
        conn.connect()
        conn.append(eml_bytes)
        print(f"✓ Uploaded: {eml_file.name}")
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description='Upload .eml files to IMAP server (cPanel email)',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:

  # Upload all .eml files with default 100ms throttle and checkpoint
  python upload_to_imap.py ./eml_output \\
    -s mail.yourdomain.com \\
    -u you@yourdomain.com \\
    --checkpoint ./checkpoint.json

  # Resume after a crash (just re-run the same command)
  python upload_to_imap.py ./eml_output \\
    -s mail.yourdomain.com \\
    -u you@yourdomain.com \\
    --checkpoint ./checkpoint.json

  # Upload 5000 emails per run (e.g. via cron)
  python upload_to_imap.py ./eml_output \\
    -s mail.yourdomain.com \\
    -u you@yourdomain.com \\
    --checkpoint ./checkpoint.json \\
    --batch-size 5000

  # Dry run: see what would be uploaded
  python upload_to_imap.py ./eml_output \\
    -s mail.yourdomain.com \\
    -u you@yourdomain.com \\
    --checkpoint ./checkpoint.json \\
    --dry-run
""",
    )
    parser.add_argument('eml_path',
                        help='Path to .eml file or directory containing .eml files')
    parser.add_argument('-s', '--server', required=True,
                        help='IMAP server address (e.g., mail.yourdomain.com)')
    parser.add_argument('-u', '--username', required=True,
                        help='Email username (full email address)')
    parser.add_argument('-p', '--password',
                        help='Email password (will prompt if not provided)')
    parser.add_argument('-m', '--mailbox', default='INBOX',
                        help='Mailbox name (default: INBOX)')
    parser.add_argument('--no-ssl', action='store_true',
                        help='Disable SSL/TLS (not recommended)')
    parser.add_argument('--port', type=int,
                        help='IMAP port (default: 993 for SSL, 143 for non-SSL)')

    # New flags
    parser.add_argument('--delay', type=int, default=100,
                        help='Delay between uploads in milliseconds (default: 100)')
    parser.add_argument('--checkpoint',
                        help='Path to checkpoint JSON file for resume support')
    parser.add_argument('--batch-size', type=int, default=0,
                        help='Stop after uploading N emails (0 = no limit)')
    parser.add_argument('--dry-run', action='store_true',
                        help='Show what would be uploaded without actually uploading')

    args = parser.parse_args()

    password = args.password
    if not password and not args.dry_run:
        password = getpass.getpass(f"Password for {args.username}: ")

    use_ssl = not args.no_ssl
    imap_server = args.server
    if args.port:
        imap_server = f"{args.server}:{args.port}"

    eml_path = Path(args.eml_path)

    try:
        if eml_path.is_file():
            upload_single(eml_path, imap_server, args.username, password,
                          args.mailbox, use_ssl)
        elif eml_path.is_dir():
            upload_directory(
                eml_path,
                imap_server,
                args.username,
                password or '',
                mailbox=args.mailbox,
                use_ssl=use_ssl,
                delay_ms=args.delay,
                checkpoint_path=args.checkpoint,
                batch_size=args.batch_size,
                dry_run=args.dry_run,
            )
        else:
            print(f"Error: {eml_path} is not a valid file or directory")
            sys.exit(1)
    except KeyboardInterrupt:
        print("\nAborted.")
        sys.exit(130)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
