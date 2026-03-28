# ──────────────────────────────────────────────────────────────────────────────
#  Email Migration Wizard v1.0 (Windows)
#  Converts a .pst file to individual emails and uploads them via IMAP.
#
#  How to use:
#    1. Place migrate_emails_windows.bat and migrate_emails_windows.ps1 in the same folder
#       as your .pst file
#    2. Double-click migrate_emails_windows.bat
#    3. Follow the on-screen instructions
# ──────────────────────────────────────────────────────────────────────────────
$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
if (-not $ScriptDir) { $ScriptDir = (Get-Location).Path }
Set-Location $ScriptDir

$TOTAL_STEPS = 5

# ── Helper Functions ─────────────────────────────────────────────────────────

function Show-Banner {
    Clear-Host
    Write-Host ""
    Write-Host "  +===============================================+" -ForegroundColor Blue
    Write-Host "  |       Email Migration Wizard  v1.0            |" -ForegroundColor Blue
    Write-Host "  +===============================================+" -ForegroundColor Blue
    Write-Host ""
    Write-Host "  Migrate your Outlook emails (.pst) to your" -ForegroundColor DarkGray
    Write-Host "  new email account - step by step." -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "  -----------------------------------------------" -ForegroundColor DarkGray
    Write-Host ""
}

function Show-StepHeader($Num, $Total, $Title) {
    Write-Host ""
    Write-Host "  ================================================" -ForegroundColor Magenta
    Write-Host "  Step $Num of ${Total}: " -NoNewline -ForegroundColor White
    Write-Host "$Title" -ForegroundColor Yellow
    Write-Host "  ================================================" -ForegroundColor Magenta
    Write-Host ""
}

function Show-Info($Msg)    { Write-Host "  * $Msg" -ForegroundColor DarkGray }
function Show-Success($Msg) { Write-Host "  [OK] $Msg" -ForegroundColor Green }
function Show-Warn($Msg)    { Write-Host "  [!] $Msg" -ForegroundColor Yellow }
function Show-Fail($Msg)    { Write-Host "  [X] $Msg" -ForegroundColor Red }

function Wait-ForEnter {
    Write-Host ""
    Write-Host "  Press Enter to continue..." -ForegroundColor DarkGray -NoNewline
    [void](Read-Host)
}

function Read-Input($Msg, $Default) {
    Write-Host "  -> " -NoNewline -ForegroundColor Cyan
    if ($Default) {
        Write-Host "$Msg " -NoNewline
        Write-Host "[$Default]" -NoNewline -ForegroundColor DarkGray
        Write-Host ": " -NoNewline
    } else {
        Write-Host "${Msg}: " -NoNewline
    }
    $val = Read-Host
    if ([string]::IsNullOrWhiteSpace($val) -and $Default) { return $Default }
    return $val
}

function Read-YesNo($Msg, $Default = "y") {
    $hint = if ($Default -eq "y") { "[Y/n]" } else { "[y/N]" }
    Write-Host "  -> " -NoNewline -ForegroundColor Cyan
    Write-Host "$Msg " -NoNewline
    Write-Host "$hint " -NoNewline -ForegroundColor DarkGray
    $answer = Read-Host
    if ([string]::IsNullOrWhiteSpace($answer)) { $answer = $Default }
    return ($answer -eq "y" -or $answer -eq "Y")
}

function Read-Password($Msg) {
    Write-Host "  -> " -NoNewline -ForegroundColor Cyan
    Write-Host "${Msg}: " -NoNewline
    $secure = Read-Host -AsSecureString
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure)
    return [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr)
}

function Format-FileSize($Bytes) {
    if ($Bytes -ge 1073741824) { return "{0:N1} GB" -f ($Bytes / 1073741824) }
    if ($Bytes -ge 1048576)    { return "{0:N1} MB" -f ($Bytes / 1048576) }
    if ($Bytes -ge 1024)       { return "{0:N0} KB" -f ($Bytes / 1024) }
    return "$Bytes bytes"
}

function Stop-Wizard($Msg) {
    Write-Host ""
    Show-Fail $Msg
    Write-Host ""
    Write-Host "  The wizard has stopped. You can run it again at any time." -ForegroundColor DarkGray
    Write-Host ""
    Read-Host "  Press Enter to exit"
    exit 1
}

# ══════════════════════════════════════════════════════════════════════════════
#  WELCOME
# ══════════════════════════════════════════════════════════════════════════════

Show-Banner

Write-Host "  What this tool does:" -ForegroundColor White
Write-Host ""
Write-Host "  1" -NoNewline -ForegroundColor Green; Write-Host "  Installs Python if needed"
Write-Host "  2" -NoNewline -ForegroundColor Green; Write-Host "  Finds your .pst email archive"
Write-Host "  3" -NoNewline -ForegroundColor Green; Write-Host "  Converts it to individual email files"
Write-Host "  4" -NoNewline -ForegroundColor Green; Write-Host "  Connects to your new email server"
Write-Host "  5" -NoNewline -ForegroundColor Green; Write-Host "  Uploads all emails (with resume support)"
Write-Host ""
Write-Host "  You can stop at any time with Ctrl+C." -ForegroundColor DarkGray
Write-Host "  If you restart, it will pick up where it left off." -ForegroundColor DarkGray

Wait-ForEnter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 1: CHECK & INSTALL DEPENDENCIES
# ══════════════════════════════════════════════════════════════════════════════

Show-StepHeader 1 $TOTAL_STEPS "Checking Requirements"

Show-Success "Windows detected ($([System.Environment]::OSVersion.VersionString))"

# -- Python 3 --
$PythonCmd = $null
foreach ($p in @("python", "python3", "py")) {
    try {
        $ver = & $p --version 2>&1
        if ("$ver" -match "Python 3") {
            $PythonCmd = $p
            Show-Success "Python found: $ver"
            break
        }
    } catch {}
}

if (-not $PythonCmd) {
    Show-Info "Python 3 is not installed."
    Write-Host ""
    Write-Host "  Python is required. Would you like to install it now?" -ForegroundColor White
    Write-Host ""
    Write-Host "  This will download the Python installer from python.org" -ForegroundColor DarkGray
    Write-Host "  and run it with default settings." -ForegroundColor DarkGray
    Write-Host ""

    if (Read-YesNo "Install Python automatically?") {
        Show-Info "Downloading Python installer..."
        $installerUrl = "https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe"
        $installerPath = Join-Path $env:TEMP "python-installer.exe"
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            Invoke-WebRequest -Uri $installerUrl -OutFile $installerPath -UseBasicParsing
            Show-Success "Downloaded Python installer"
        } catch {
            Stop-Wizard "Failed to download Python. Please install manually from https://www.python.org/downloads/"
        }

        Show-Info "Running installer (this may take a minute)..."
        Start-Process -FilePath $installerPath -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_test=0" -Wait

        # Refresh PATH
        $env:Path = [System.Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path", "User")

        $PythonCmd = $null
        foreach ($p in @("python", "python3", "py")) {
            try {
                $ver = & $p --version 2>&1
                if ("$ver" -match "Python 3") {
                    $PythonCmd = $p
                    Show-Success "Python installed: $ver"
                    break
                }
            } catch {}
        }

        if (-not $PythonCmd) {
            Stop-Wizard "Python installation completed but 'python' is not in PATH. Please restart this script or add Python to PATH manually."
        }
    } else {
        Stop-Wizard "Python 3 is required. Install from https://www.python.org/downloads/ and run this wizard again."
    }
}

# -- Virtual environment & packages --
$VenvDir = Join-Path $ScriptDir ".venv_win"
$VenvPython = Join-Path $VenvDir "Scripts\python.exe"
$VenvPip = Join-Path $VenvDir "Scripts\pip.exe"

if (Test-Path $VenvPython) {
    Show-Success "Virtual environment already exists"
} else {
    Show-Info "Creating virtual environment..."
    & $PythonCmd -m venv $VenvDir
    if (Test-Path $VenvPython) {
        Show-Success "Virtual environment created"
    } else {
        Stop-Wizard "Failed to create virtual environment."
    }
}

Show-Info "Installing required Python packages..."
& $VenvPip install --quiet --upgrade pip 2>$null
& $VenvPip install --quiet pypff 2>&1 | Out-Null

$HasPypff = $false
try {
    $testResult = & $VenvPython -c "import pypff; print('ok')" 2>&1
    if ("$testResult" -match "ok") { $HasPypff = $true }
} catch {}

if ($HasPypff) {
    Show-Success "pypff (PST reader) installed"
} else {
    Show-Warn "pypff not available on this system, will use win32 COM Outlook automation"
    Show-Info "This requires Microsoft Outlook to be installed."
}

Show-Success "All requirements are met!"
Wait-ForEnter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 2: FIND PST FILE
# ══════════════════════════════════════════════════════════════════════════════

Show-StepHeader 2 $TOTAL_STEPS "Finding Your Email Archive"

$PstFiles = @(Get-ChildItem -Path $ScriptDir -Filter "*.pst" -File | Sort-Object Name)

if ($PstFiles.Count -eq 0) {
    Show-Fail "No .pst files found in this folder."
    Write-Host ""
    Write-Host "  Please place your .pst file in the same folder" -ForegroundColor DarkGray
    Write-Host "  as this script and run it again." -ForegroundColor DarkGray
    Write-Host ""
    Write-Host "  Current folder: $ScriptDir" -ForegroundColor DarkGray
    Stop-Wizard "No .pst file found."
}

$PstFile = $null
if ($PstFiles.Count -eq 1) {
    $PstFile = $PstFiles[0]
    $PstHuman = Format-FileSize $PstFile.Length
    Write-Host "  Found: " -NoNewline -ForegroundColor White
    Write-Host "$($PstFile.Name)" -NoNewline -ForegroundColor Cyan
    Write-Host " ($PstHuman)"
    Write-Host ""
    if (-not (Read-YesNo "Use this file?")) { Stop-Wizard "No file selected." }
} else {
    Write-Host "  Multiple .pst files found:" -ForegroundColor White
    Write-Host ""
    for ($i = 0; $i -lt $PstFiles.Count; $i++) {
        $sz = Format-FileSize $PstFiles[$i].Length
        Write-Host "    $($i+1)" -NoNewline -ForegroundColor Green
        Write-Host "  $($PstFiles[$i].Name) ($sz)"
    }
    Write-Host ""
    $choice = Read-Input "Enter number [1-$($PstFiles.Count)]"
    $idx = [int]$choice - 1
    if ($idx -lt 0 -or $idx -ge $PstFiles.Count) { Stop-Wizard "Invalid selection." }
    $PstFile = $PstFiles[$idx]
    $PstHuman = Format-FileSize $PstFile.Length
    Show-Success "Selected: $($PstFile.Name) ($PstHuman)"
}

$PstBaseName = [System.IO.Path]::GetFileNameWithoutExtension($PstFile.Name)
$EmlDir = Join-Path $ScriptDir "${PstBaseName}_emails"
$CheckpointFile = Join-Path $ScriptDir "${PstBaseName}_checkpoint.json"

Wait-ForEnter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 3: CONVERT PST -> EML
# ══════════════════════════════════════════════════════════════════════════════

Show-StepHeader 3 $TOTAL_STEPS "Converting Emails"

$SkipConversion = $false

if (Test-Path $EmlDir) {
    $existingEmls = @(Get-ChildItem -Path $EmlDir -Filter "*.eml" -File).Count
    if ($existingEmls -gt 0) {
        Show-Success "Found $existingEmls previously converted emails"
        Write-Host ""
        Write-Host "  It looks like you've already converted this file before." -ForegroundColor DarkGray
        Write-Host ""
        Write-Host "    1" -NoNewline -ForegroundColor Green; Write-Host "  Skip conversion - use the existing $existingEmls emails"
        Write-Host "    2" -NoNewline -ForegroundColor Green; Write-Host "  Re-convert - delete and start fresh"
        Write-Host ""
        $convChoice = Read-Input "Enter choice" "1"
        if ($convChoice -eq "1") {
            $SkipConversion = $true
            Show-Success "Using existing converted emails"
        } else {
            Show-Info "Removing old converted emails..."
            Remove-Item -Recurse -Force $EmlDir
        }
    }
}

if (-not $SkipConversion) {
    New-Item -ItemType Directory -Path $EmlDir -Force | Out-Null

    Write-Host "  Converting $($PstFile.Name) ($PstHuman)..." -ForegroundColor DarkGray
    Write-Host "  This may take a while for large files." -ForegroundColor DarkGray
    Write-Host ""

    # Write the PST-to-EML converter Python script
    $ConverterScript = Join-Path $env:TEMP "scp_pst_converter.py"

    if ($HasPypff) {
        # Use pypff library for PST reading
        $pyCode = @'
import sys, os

eml_dir = sys.argv[1]
pst_path = sys.argv[2]
count = 0

def safe_filename(name, maxlen=180):
    keep = set('abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_-. ')
    cleaned = ''.join(c if c in keep else '_' for c in name)
    if len(cleaned) > maxlen:
        cleaned = cleaned[:maxlen]
    return cleaned.strip()

try:
    import pypff
    pst = pypff.file()
    pst.open(pst_path)
    root = pst.get_root_folder()

    def process_folder(folder):
        global count
        for i in range(folder.number_of_sub_messages):
            try:
                msg = folder.get_sub_message(i)
                headers = msg.transport_headers or ""
                subject = msg.subject or "no_subject"
                body = msg.plain_text_body or msg.html_body or b""
                if isinstance(body, bytes):
                    body = body.decode("utf-8", errors="replace")

                count += 1
                fname = safe_filename(f"{count:06d}_{subject}")
                if not fname.endswith(".eml"):
                    fname += ".eml"

                if headers:
                    eml_content = headers
                    if not eml_content.endswith("\n\n"):
                        eml_content += "\n\n"
                    eml_content += body
                else:
                    eml_content = f"Subject: {subject}\n"
                    eml_content += f"Date: {msg.delivery_time or ''}\n"
                    sender = msg.sender_name or ""
                    if sender:
                        eml_content += f"From: {sender}\n"
                    eml_content += f"\n{body}"

                out_path = os.path.join(eml_dir, fname)
                with open(out_path, "w", encoding="utf-8", errors="replace") as f:
                    f.write(eml_content)

                if count % 500 == 0:
                    print(f"    Processed {count} emails...", flush=True)
            except Exception as e:
                count += 1
                print(f"    Warning: Could not process message {count}: {e}", flush=True)

        for j in range(folder.number_of_sub_folders):
            sub = folder.get_sub_folder(j)
            process_folder(sub)

    process_folder(root)
    pst.close()
    print(f"TOTAL:{count}")

except Exception as e:
    print(f"ERROR:{e}", file=sys.stderr)
    sys.exit(1)
'@
    } else {
        # Fallback: use win32com (Outlook COM) to read PST
        $pyCode = @'
import sys, os, time

eml_dir = sys.argv[1]
pst_path = sys.argv[2]
pst_path = os.path.abspath(pst_path)
count = 0

def safe_filename(name, maxlen=180):
    keep = set('abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_-. ')
    cleaned = ''.join(c if c in keep else '_' for c in name)
    if len(cleaned) > maxlen:
        cleaned = cleaned[:maxlen]
    return cleaned.strip()

try:
    import win32com.client
except ImportError:
    print("Installing pywin32...", flush=True)
    import subprocess
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--quiet", "pywin32"])
    import win32com.client

try:
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    outlook.AddStore(pst_path)
    time.sleep(2)

    pst_folder = None
    for folder in outlook.Folders:
        try:
            store_path = folder.StoreID
            if store_path and pst_path.lower().replace("/", "\\") in str(folder.Name).lower() + str(store_path).lower():
                pst_folder = folder
                break
        except:
            pass

    if not pst_folder:
        pst_folder = outlook.Folders[outlook.Folders.Count]

    def process_folder(folder):
        global count
        try:
            items = folder.Items
            for i in range(1, items.Count + 1):
                try:
                    item = items.Item(i)
                    count += 1
                    subject = getattr(item, 'Subject', 'no_subject') or 'no_subject'
                    fname = safe_filename(f"{count:06d}_{subject}")
                    if not fname.endswith(".eml"):
                        fname += ".eml"
                    out_path = os.path.join(eml_dir, fname)
                    item.SaveAs(out_path, 0)  # olTXT = 0, olMSG = 3

                    if count % 500 == 0:
                        print(f"    Processed {count} emails...", flush=True)
                except Exception as e:
                    count += 1
                    print(f"    Warning: Could not process message {count}: {e}", flush=True)
        except Exception as e:
            print(f"    Warning: Could not access folder items: {e}", flush=True)

        try:
            for j in range(1, folder.Folders.Count + 1):
                sub = folder.Folders.Item(j)
                process_folder(sub)
        except:
            pass

    process_folder(pst_folder)

    outlook.RemoveStore(pst_folder)

    print(f"TOTAL:{count}")

except Exception as e:
    print(f"ERROR:{e}", file=sys.stderr)
    sys.exit(1)
'@
    }

    Set-Content -Path $ConverterScript -Value $pyCode -Encoding UTF8

    Show-Info "Running PST converter..."
    Write-Host ""

    $output = & $VenvPython $ConverterScript $EmlDir $PstFile.FullName 2>&1
    $emlCount = 0
    foreach ($line in $output) {
        $lineStr = "$line"
        if ($lineStr -match "^TOTAL:(\d+)$") {
            $emlCount = [int]$Matches[1]
        } else {
            Write-Host "  $lineStr" -ForegroundColor DarkGray
        }
    }

    Remove-Item -Force $ConverterScript -ErrorAction SilentlyContinue

    if ($emlCount -eq 0) {
        $emlCount = @(Get-ChildItem -Path $EmlDir -Filter "*.eml" -File).Count
    }

    if ($emlCount -eq 0) {
        Stop-Wizard "No emails were extracted from the PST file. The file may be empty or corrupted."
    }

    Write-Host ""
    Write-Host "  +===============================================+" -ForegroundColor Green
    Write-Host "  |  Converted $emlCount emails successfully!           |" -ForegroundColor Green
    Write-Host "  +===============================================+" -ForegroundColor Green
    Write-Host ""
    Write-Host "  Saved to: $EmlDir" -ForegroundColor DarkGray
}

$TotalEmails = @(Get-ChildItem -Path $EmlDir -Filter "*.eml" -File).Count
Show-Success "$TotalEmails emails ready for upload"

Wait-ForEnter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 4: EMAIL SERVER SETUP
# ══════════════════════════════════════════════════════════════════════════════

Show-StepHeader 4 $TOTAL_STEPS "Email Server Setup"

Write-Host "  Enter the details for your destination email account." -ForegroundColor DarkGray
Write-Host "  This is where the emails will be uploaded to." -ForegroundColor DarkGray
Write-Host ""

$ImapServer = Read-Input "IMAP server (e.g. mail.yourdomain.com)"
if ([string]::IsNullOrWhiteSpace($ImapServer)) { Stop-Wizard "IMAP server is required." }

Write-Host ""
$ImapUser = Read-Input "Email address (e.g. you@yourdomain.com)"
if ([string]::IsNullOrWhiteSpace($ImapUser)) { Stop-Wizard "Email address is required." }

Write-Host ""
$ImapPass = Read-Password "Password (hidden)"
if ([string]::IsNullOrWhiteSpace($ImapPass)) { Stop-Wizard "Password is required." }

Write-Host ""
$UseSsl = Read-YesNo "Use SSL/TLS? (recommended)" "y"
$UseSslStr = if ($UseSsl) { "true" } else { "false" }

# List IMAP folders
Write-Host ""
Write-Host "  Connecting to list available mailbox folders..." -ForegroundColor DarkGray

$FolderScript = Join-Path $env:TEMP "scp_list_folders.py"
$folderPyCode = @"
import sys, imaplib
server, user, pw, use_ssl = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4] == "true"
try:
    c = (imaplib.IMAP4_SSL if use_ssl else imaplib.IMAP4)(server)
    c.login(user, pw)
    ok, data = c.list()
    if ok == 'OK':
        for item in data:
            if item is None: continue
            line = item.decode('utf-8', errors='replace') if isinstance(item, bytes) else str(item)
            parts = line.rsplit('"', 2)
            if len(parts) >= 2:
                folder = parts[-1].strip().strip('"')
            else:
                folder = line.split()[-1].strip('"')
            if folder: print(folder)
    c.logout()
except Exception as e:
    print("ERROR:" + str(e), file=sys.stderr)
    sys.exit(1)
"@
Set-Content -Path $FolderScript -Value $folderPyCode -Encoding UTF8

$ImapMailbox = "INBOX"
$folderListSuccess = $false
try {
    $folders = @(& $VenvPython $FolderScript $ImapServer $ImapUser $ImapPass $UseSslStr 2>$null)
    if ($LASTEXITCODE -eq 0 -and $folders.Count -gt 0 -and $folders[0]) {
        $folderListSuccess = $true
        Write-Host ""
        Write-Host "  Available mailbox folders:" -ForegroundColor White
        Write-Host ""
        for ($fi = 0; $fi -lt $folders.Count; $fi++) {
            $fIdx = $fi + 1
            if ($folders[$fi] -eq "INBOX") {
                Write-Host "    $fIdx" -NoNewline -ForegroundColor Green
                Write-Host "  $($folders[$fi]) " -NoNewline
                Write-Host "(default)" -ForegroundColor DarkGray
            } else {
                Write-Host "    $fIdx" -NoNewline -ForegroundColor Green
                Write-Host "  $($folders[$fi])"
            }
        }
        Write-Host ""
        $mailboxChoice = Read-Input "Enter folder number or type a name" "1"
        if ($mailboxChoice -match '^\d+$') {
            $mIdx = [int]$mailboxChoice - 1
            if ($mIdx -ge 0 -and $mIdx -lt $folders.Count) {
                $ImapMailbox = $folders[$mIdx]
            }
        } else {
            $ImapMailbox = $mailboxChoice
        }
        Show-Success "Selected folder: $ImapMailbox"
    }
} catch {}

if (-not $folderListSuccess) {
    Show-Warn "Could not list folders (connection will be retried during upload)"
    $ImapMailbox = Read-Input "Mailbox" "INBOX"
}
Remove-Item -Force $FolderScript -ErrorAction SilentlyContinue

Write-Host ""
$UploadDelay = Read-Input "Delay between uploads in ms" "100"

Write-Host ""
Write-Host "  Configuration summary:" -ForegroundColor White
Write-Host ""
Write-Host "    Server   : " -NoNewline; Write-Host "$ImapServer" -ForegroundColor Cyan
Write-Host "    Email    : " -NoNewline; Write-Host "$ImapUser" -ForegroundColor Cyan
Write-Host "    Password : " -NoNewline; Write-Host "(hidden)" -ForegroundColor DarkGray
Write-Host "    Mailbox  : " -NoNewline; Write-Host "$ImapMailbox" -ForegroundColor Cyan
Write-Host "    SSL/TLS  : " -NoNewline; Write-Host "$UseSslStr" -ForegroundColor Cyan
Write-Host "    Delay    : " -NoNewline; Write-Host "${UploadDelay}ms" -ForegroundColor Cyan
Write-Host "    Emails   : " -NoNewline; Write-Host "$TotalEmails" -ForegroundColor Cyan
Write-Host ""

if (-not (Read-YesNo "Start uploading?")) {
    Write-Host ""
    Write-Host "  Your converted emails are saved in: $EmlDir" -ForegroundColor DarkGray
    Write-Host "  You can run this wizard again to upload them later." -ForegroundColor DarkGray
    exit 0
}

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 5: UPLOAD
# ══════════════════════════════════════════════════════════════════════════════

Show-StepHeader 5 $TOTAL_STEPS "Uploading Emails"

if (Test-Path $CheckpointFile) {
    try {
        $ckptData = Get-Content $CheckpointFile -Raw | ConvertFrom-Json
        $prevUploaded = @($ckptData.uploaded_files).Count
        if ($prevUploaded -gt 0) {
            Show-Success "Found checkpoint: $prevUploaded emails already uploaded"
            Show-Info "Will resume from where it left off."
            Write-Host ""
        }
    } catch {}
}

Write-Host "  Uploading $TotalEmails emails to $ImapServer..." -ForegroundColor DarkGray
Write-Host "  Press Ctrl+C to pause - you can resume any time." -ForegroundColor DarkGray
Write-Host ""

$UploadScript = Join-Path $env:TEMP "scp_email_uploader.py"
$uploadPyCode = @'
import os, sys, json, time, hashlib, imaplib, email, email.policy, socket
from pathlib import Path
from datetime import datetime, timezone

def load_checkpoint(path):
    p = Path(path)
    if p.exists():
        try:
            d = json.load(open(p, 'r', encoding='utf-8'))
            d.setdefault('uploaded_message_ids', [])
            d.setdefault('uploaded_files', [])
            d.setdefault('total_uploaded', len(d['uploaded_files']))
            d.setdefault('total_failed', 0)
            d.setdefault('total_skipped_dedup', 0)
            d['_msg_id_set'] = set(d['uploaded_message_ids'])
            d['_file_set'] = set(d['uploaded_files'])
            return d
        except Exception:
            pass
    return {
        'uploaded_message_ids': [], 'uploaded_files': [],
        'total_uploaded': 0, 'total_failed': 0, 'total_skipped_dedup': 0,
        'last_uploaded_file': None,
        'started_at': datetime.now(timezone.utc).isoformat(), 'last_activity': None,
        '_msg_id_set': set(), '_file_set': set(),
    }

def save_checkpoint(ckpt, path):
    s = {k: v for k, v in ckpt.items() if not k.startswith('_')}
    s['last_activity'] = datetime.now(timezone.utc).isoformat()
    tmp = Path(path).with_suffix('.tmp')
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(s, f, indent=2)
    tmp.replace(path)

def dedup_key(eml_path):
    try:
        with open(eml_path, 'rb') as f:
            raw = f.read(65536)
        msg = email.message_from_bytes(raw, policy=email.policy.default)
        mid = msg.get('Message-ID', '').strip()
        if mid:
            return mid
    except Exception:
        pass
    h = hashlib.sha256()
    with open(eml_path, 'rb') as f:
        for chunk in iter(lambda: f.read(131072), b''):
            h.update(chunk)
    return f"sha256:{h.hexdigest()}"

class IMAPConn:
    MAX_RETRIES = 5
    def __init__(self, server, user, pw, mailbox, ssl):
        self.server, self.user, self.pw = server, user, pw
        self.mailbox, self.ssl = mailbox, ssl
        self._c = None
    def connect(self):
        if self._c: return
        self._c = (imaplib.IMAP4_SSL if self.ssl else imaplib.IMAP4)(self.server)
        self._c.login(self.user, self.pw)
        self._c.select(self.mailbox)
    def disconnect(self):
        if not self._c: return
        try: self._c.logout()
        except: pass
        self._c = None
    def append(self, data):
        last = None
        for attempt in range(1, self.MAX_RETRIES + 1):
            try:
                self.connect()
                r = self._c.append(self.mailbox, None, None, data)
                if r[0] == 'OK': return True
                raise imaplib.IMAP4.error(f"APPEND: {r}")
            except (imaplib.IMAP4.error, imaplib.IMAP4.abort,
                    socket.error, OSError, BrokenPipeError, ConnectionResetError) as e:
                last = e; self.disconnect()
                if attempt < self.MAX_RETRIES:
                    w = 2 * (2 ** (attempt - 1))
                    sys.stdout.write(f"\n  [!] Connection error. Retrying in {w}s "
                                     f"(attempt {attempt}/{self.MAX_RETRIES})...\n")
                    sys.stdout.flush()
                    time.sleep(w)
        raise last
    def close(self): self.disconnect()

def fmt_dur(s):
    if s < 60: return f"{int(s)}s"
    if s < 3600: return f"{int(s//60)}m {int(s%60)}s"
    return f"{int(s//3600)}h {int((s%3600)//60)}m"

def main():
    eml_dir      = sys.argv[1]
    server       = sys.argv[2]
    user         = sys.argv[3]
    pw           = sys.argv[4]
    mailbox      = sys.argv[5]
    use_ssl      = sys.argv[6] == "true"
    delay_ms     = int(sys.argv[7])
    ckpt_path    = sys.argv[8]

    files = sorted(Path(eml_dir).glob('*.eml'))
    total = len(files)
    if not total:
        print("  [X] No .eml files found.")
        sys.exit(1)

    ckpt = load_checkpoint(ckpt_path)
    done_files = ckpt['_file_set']
    done_ids   = ckpt['_msg_id_set']

    conn = IMAPConn(server, user, pw, mailbox, use_ssl)
    sys.stdout.write(f"  Connecting to {server}...")
    sys.stdout.flush()
    try:
        conn.connect()
    except Exception as e:
        print(f"\n\n  [X] Connection failed: {e}")
        print(f"\n  Please check your server, email, and password.\n")
        sys.exit(1)
    print(f" [OK] Connected!\n")

    uploaded = 0; failed = 0; skipped = 0
    t0 = time.time()

    try:
        for idx, f in enumerate(files, 1):
            name = f.name
            if name in done_files:
                skipped += 1; continue
            dk = dedup_key(f)
            if dk in done_ids:
                skipped += 1
                ckpt['uploaded_files'].append(name)
                ckpt['_file_set'].add(name)
                if skipped % 50 == 0: save_checkpoint(ckpt, ckpt_path)
                continue

            actual = uploaded + skipped
            pct = actual / total * 100 if total else 0
            elapsed = time.time() - t0
            rate = uploaded / elapsed if elapsed > 0 and uploaded > 0 else 0
            remaining = total - actual
            eta = remaining / rate if rate > 0 else 0
            bw = 35
            filled = int(bw * actual / total) if total else 0
            bar = '#' * filled + '-' * (bw - filled)
            line = (f"\r  [{bar}] {pct:5.1f}% "
                    f"[{actual:,}/{total:,}] "
                    f"| {rate:.1f}/s | ETA {fmt_dur(eta)}  ")
            sys.stdout.write(line)
            sys.stdout.flush()

            try:
                with open(f, 'rb') as fh:
                    conn.append(fh.read())
                uploaded += 1
            except Exception as e:
                failed += 1
                sys.stdout.write(f"\n  [X] {name}: {e}\n")
                continue

            ckpt['uploaded_files'].append(name)
            ckpt['_file_set'].add(name)
            ckpt['uploaded_message_ids'].append(dk)
            ckpt['_msg_id_set'].add(dk)
            ckpt['total_uploaded'] = ckpt.get('total_uploaded', 0) + 1
            ckpt['last_uploaded_file'] = name
            if uploaded % 10 == 0:
                save_checkpoint(ckpt, ckpt_path)
            if delay_ms > 0:
                time.sleep(delay_ms / 1000.0)

    except KeyboardInterrupt:
        print(f"\n\n  [!] Paused by user.")
        print(f"  Run the wizard again to resume.")
    finally:
        conn.close()
        ckpt['total_failed'] = ckpt.get('total_failed', 0) + failed
        save_checkpoint(ckpt, ckpt_path)

    elapsed = time.time() - t0
    print(f"\n")
    print(f"  ===================================================")
    print(f"              Upload Complete!")
    print(f"  ===================================================")
    print()
    print(f"  [OK] Uploaded  : {uploaded:,}")
    print(f"  [OK] Skipped   : {skipped:,} (already uploaded)")
    if failed:
        print(f"  [X]  Failed    : {failed:,}")
    print(f"       Total     : {total:,} emails")
    print(f"       Time      : {fmt_dur(elapsed)}")
    cum = len(ckpt['uploaded_files'])
    print(f"       Lifetime  : {cum:,} across all runs")
    print()

if __name__ == '__main__':
    main()
'@
Set-Content -Path $UploadScript -Value $uploadPyCode -Encoding UTF8

& $VenvPython $UploadScript $EmlDir $ImapServer $ImapUser $ImapPass $ImapMailbox $UseSslStr $UploadDelay $CheckpointFile

Remove-Item -Force $UploadScript -ErrorAction SilentlyContinue

Write-Host ""
Write-Host "  Checkpoint saved to: $CheckpointFile" -ForegroundColor DarkGray
Write-Host "  Converted emails in: $EmlDir" -ForegroundColor DarkGray
Write-Host ""
Write-Host "  -----------------------------------------------" -ForegroundColor DarkGray
Write-Host "  Thank you for using Email Migration Wizard" -ForegroundColor DarkGray
Write-Host ""
