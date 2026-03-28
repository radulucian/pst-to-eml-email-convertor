# Python Scripts — Email Archive Converter & IMAP Uploader

Command-line tools for converting `.pst` / `.olm` email archives to `.eml` files and uploading them to an IMAP server. These scripts offer full control over the conversion and upload process.

## Scripts

| Script | Description |
|--------|-------------|
| `email_archive_converter.py` | Unified converter — handles both `.pst` and `.olm` files (recommended) |
| `pst_to_mime_converter_readpst.py` | PST-only converter using `readpst` (simpler install) |
| `pst_to_mime_converter.py` | PST-only converter using `pypff` (must be built from source) |
| `upload_to_imap.py` | Uploads `.eml` files to an IMAP server with throttling, resume, and deduplication |

## Prerequisites

- Python 3.6+
- `readpst` (for PST conversion)

### Install readpst

**macOS:**
```bash
brew install libpst
```

**Ubuntu/Debian:**
```bash
sudo apt-get install libpst-dev pst-utils
```

**CentOS/RHEL:**
```bash
sudo yum install libpst-devel
```

## Converting Emails

### Unified Converter (recommended)

Automatically detects `.pst` or `.olm` file type:

```bash
python scripts/email_archive_converter.py your_archive.pst -o ./eml_output
python scripts/email_archive_converter.py your_archive.olm -o ./eml_output
```

Force a specific file type:
```bash
python scripts/email_archive_converter.py your_archive -o ./eml_output --type pst
python scripts/email_archive_converter.py your_archive -o ./eml_output --type olm
```

Test with the included sample:
```bash
python scripts/email_archive_converter.py samples/sample.pst -o ./eml_output
```

### PST-Specific Converters

Using readpst (easier to install):
```bash
python scripts/pst_to_mime_converter_readpst.py your_archive.pst -o ./eml_output
```

Using pypff (advanced — requires building from source):
```bash
python scripts/pst_to_mime_converter.py your_archive.pst -o ./eml_output -f "Inbox"
```

### Output

- One `.eml` file per email in the output directory
- Files named `{number}_{timestamp}_{subject}.eml`
- Attachments are embedded in the MIME message

## Uploading to IMAP

```bash
# Basic upload
python scripts/upload_to_imap.py ./eml_output \
  -s mail.yourdomain.com \
  -u your-email@yourdomain.com

# With checkpoint for resume support (recommended)
python scripts/upload_to_imap.py ./eml_output \
  -s mail.yourdomain.com \
  -u your-email@yourdomain.com \
  --checkpoint ./checkpoint.json

# Upload in batches of 5000
python scripts/upload_to_imap.py ./eml_output \
  -s mail.yourdomain.com \
  -u your-email@yourdomain.com \
  --checkpoint ./checkpoint.json \
  --batch-size 5000

# Dry run
python scripts/upload_to_imap.py ./eml_output \
  -s mail.yourdomain.com \
  -u your-email@yourdomain.com \
  --dry-run
```

### Upload Options

| Flag | Default | Description |
|------|---------|-------------|
| `--delay` | `100` | Delay between uploads in milliseconds |
| `--checkpoint` | *(none)* | Path to JSON checkpoint file for resume support |
| `--batch-size` | `0` | Stop after N uploads (0 = no limit) |
| `--dry-run` | *(off)* | Show what would happen without uploading |
| `-m` / `--mailbox` | `INBOX` | Target mailbox name |
| `--no-ssl` | *(off)* | Disable SSL/TLS |
| `--port` | `993`/`143` | Custom IMAP port |

### Upload Features

- **Throttling** — configurable delay prevents overwhelming the mail server
- **Checkpoint/Resume** — progress saved to JSON; re-run to skip already-uploaded emails
- **Deduplication** — emails fingerprinted by Message-ID (SHA-256 fallback); no duplicates
- **Auto-reconnect** — exponential back-off with up to 5 retries on transient errors
- **Progress bar** — real-time progress with upload rate and ETA

## Installing pypff (optional)

Only needed for `pst_to_mime_converter.py`. The other scripts do not require it.

```bash
# macOS:
brew install libpff

# Ubuntu/Debian:
sudo apt-get install libpff-dev

# Build from source
git clone https://github.com/libyal/libpff.git
cd libpff/
./synclibs.sh
./autogen.sh
./configure --enable-python
make
sudo make install
cd pypff
python setup.py build
sudo python setup.py install
```

## Supported File Formats

- **.pst** — Microsoft Outlook binary archives. A sample is included at `samples/sample.pst`.
- **.olm** — Apple Mail zip archives containing mbox files.

### Exporting Your Own .pst Files

1. Open Outlook
2. Go to File > Open & Export > Import/Export
3. Select "Export to a file" > "Outlook Data File (.pst)"
4. Choose the folders to export and save

## Troubleshooting

- **"readpst command not found"** — Install libpst (see Prerequisites above).
- **"pypff library not found"** — Build pypff from source, or use the readpst-based converter instead.
- **"PST file not found"** — Check the file path and ensure it has a `.pst` extension.
- **Some emails not converting** — Corrupted emails are skipped; the script continues processing.
