# Email Migration Wizard

Migrate your Outlook emails (.pst) to a new email account. Works on macOS and Windows — no technical knowledge required.

The wizard walks you through everything step by step: installing dependencies, finding your .pst file, converting emails, and uploading them to your new IMAP server.

## How to Use

### macOS

1. Place `migrate_emails_macos.command` in the same folder as your `.pst` file
2. Double-click `migrate_emails_macos.command`
3. Follow the on-screen instructions

### Windows

1. Place `migrate_emails_windows.bat` and `migrate_emails_windows.ps1` in the same folder as your `.pst` file
2. Double-click `migrate_emails_windows.bat`
3. Follow the on-screen instructions

## What the Wizard Does

1. Installs required software automatically (Python, readpst, etc.)
2. Finds your `.pst` email archive in the current folder
3. Converts it to individual `.eml` email files
4. Connects to your destination IMAP email server
5. Uploads all emails with progress tracking and resume support

You can stop at any time with Ctrl+C. If you restart, it picks up where it left off.

## What You'll Need

- Your `.pst` file (exported from Outlook / Office 365)
- Your new email account credentials (IMAP server, email, password)

## Project Structure

```
├── README.md                            # This file
├── migrate_emails_macos.command         # macOS wizard (double-click to run)
├── migrate_emails_windows.bat           # Windows wizard (double-click to run)
├── migrate_emails_windows.ps1           # Windows PowerShell wizard (used by .bat)
├── scripts/                             # Advanced Python scripts (see scripts/README.md)
└── samples/
    └── sample.pst                       # Sample PST file (~10,000 emails) for testing
```

## Advanced Usage

For command-line usage, multiple converter options, and detailed upload configuration, see [scripts/README.md](scripts/README.md).

## Troubleshooting

- **No .pst files found** — Make sure your `.pst` file is in the same folder as the wizard script.
- **Connection failed** — Double-check your IMAP server address, email, and password.
- **Upload interrupted** — Just run the wizard again. It will resume from where it stopped.

## License

This tool is provided as-is for converting PST files and migrating emails.
