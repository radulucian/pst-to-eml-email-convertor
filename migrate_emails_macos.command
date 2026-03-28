#!/usr/bin/env bash
# ──────────────────────────────────────────────────────────────────────────────
#  Email Migration Wizard
#  Converts a .pst file to individual emails and uploads them via IMAP.
#
#  How to use:
#    1. Place this file in the same folder as your .pst file
#    2. Double-click it (macOS) or run: bash migrate_emails.command
#    3. Follow the on-screen instructions
# ──────────────────────────────────────────────────────────────────────────────
set -euo pipefail

# cd into the folder where this script lives
cd "$(dirname "$0")"

# ── Colors & Symbols ─────────────────────────────────────────────────────────
BOLD="\033[1m"
DIM="\033[2m"
RESET="\033[0m"
RED="\033[1;31m"
GREEN="\033[1;32m"
YELLOW="\033[1;33m"
BLUE="\033[1;34m"
MAGENTA="\033[1;35m"
CYAN="\033[1;36m"
WHITE="\033[1;37m"
BG_BLUE="\033[44m"
BG_GREEN="\033[42m"
BG_RED="\033[41m"

OK="${GREEN}✓${RESET}"
FAIL="${RED}✗${RESET}"
WARN="${YELLOW}⚠${RESET}"
ARROW="${CYAN}→${RESET}"
BULLET="${DIM}•${RESET}"

# ── Helper Functions ─────────────────────────────────────────────────────────

banner() {
    clear
    echo ""
    echo -e "  ${BG_BLUE}${WHITE}                                                 ${RESET}"
    echo -e "  ${BG_BLUE}${WHITE}        📧  Email Migration Wizard  v1.0         ${RESET}"
    echo -e "  ${BG_BLUE}${WHITE}                                                 ${RESET}"
    echo ""
    echo -e "  ${DIM}Migrate your Outlook emails (.pst) to your${RESET}"
    echo -e "  ${DIM}new email account — step by step.${RESET}"
    echo ""
    echo -e "  ${DIM}────────────────────────────────────────────${RESET}"
    echo ""
}

step_header() {
    local num="$1"
    local total="$2"
    local title="$3"
    echo ""
    echo -e "  ${MAGENTA}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${RESET}"
    echo -e "  ${BOLD}Step ${num} of ${total}:${RESET} ${WHITE}${title}${RESET}"
    echo -e "  ${MAGENTA}━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━${RESET}"
    echo ""
}

info()    { echo -e "  ${BULLET} $*"; }
success() { echo -e "  ${OK} $*"; }
warn()    { echo -e "  ${WARN} $*"; }
fail()    { echo -e "  ${FAIL} ${RED}$*${RESET}"; }
prompt()  { echo -en "  ${ARROW} $*"; }

press_enter() {
    echo ""
    echo -en "  ${DIM}Press Enter to continue...${RESET}"
    read -r
}

confirm() {
    local msg="$1"
    local default="${2:-y}"
    if [[ "$default" == "y" ]]; then
        echo -en "  ${ARROW} ${msg} ${DIM}[Y/n]${RESET} "
    else
        echo -en "  ${ARROW} ${msg} ${DIM}[y/N]${RESET} "
    fi
    read -r answer
    answer="${answer:-$default}"
    [[ "$answer" == "y" || "$answer" == "Y" ]]
}

human_size() {
    local bytes=$1
    if (( bytes >= 1073741824 )); then
        echo "$(echo "scale=1; $bytes / 1073741824" | bc) GB"
    elif (( bytes >= 1048576 )); then
        echo "$(echo "scale=1; $bytes / 1048576" | bc) MB"
    elif (( bytes >= 1024 )); then
        echo "$(echo "scale=0; $bytes / 1024" | bc) KB"
    else
        echo "${bytes} bytes"
    fi
}

abort() {
    echo ""
    fail "$1"
    echo ""
    echo -e "  ${DIM}The wizard has stopped. You can run it again at any time.${RESET}"
    echo ""
    exit 1
}

cleanup_on_exit() {
    echo ""
    echo -e "  ${DIM}────────────────────────────────────────────${RESET}"
    echo -e "  ${DIM}Thank you for using Email Migration Wizard${RESET}"
    echo ""
}
trap cleanup_on_exit EXIT

TOTAL_STEPS=5

# ══════════════════════════════════════════════════════════════════════════════
#  WELCOME
# ══════════════════════════════════════════════════════════════════════════════

banner

echo -e "  ${BOLD}What this tool does:${RESET}"
echo ""
echo -e "  ${GREEN}1${RESET}  Installs required software (Homebrew, readpst)"
echo -e "  ${GREEN}2${RESET}  Finds your .pst email archive"
echo -e "  ${GREEN}3${RESET}  Converts it to individual email files"
echo -e "  ${GREEN}4${RESET}  Connects to your new email server"
echo -e "  ${GREEN}5${RESET}  Uploads all emails (with resume support)"
echo ""
echo -e "  ${DIM}You can stop at any time with Ctrl+C.${RESET}"
echo -e "  ${DIM}If you restart, it will pick up where it left off.${RESET}"

press_enter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 1: CHECK & INSTALL DEPENDENCIES
# ══════════════════════════════════════════════════════════════════════════════

step_header 1 $TOTAL_STEPS "Checking Requirements"

# -- macOS check --
if [[ "$(uname)" != "Darwin" ]]; then
    abort "This wizard is designed for macOS. Detected: $(uname)"
fi
success "macOS detected ($(sw_vers -productVersion))"

# -- Homebrew --
if command -v brew &>/dev/null; then
    success "Homebrew is installed"
else
    info "Homebrew is not installed — installing automatically..."
    echo ""
    info "Homebrew is a package manager for macOS."
    info "You may be asked for your Mac password."
    echo ""
    /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"

    # Add Homebrew to PATH for Apple Silicon Macs
    if [[ -f /opt/homebrew/bin/brew ]]; then
        eval "$(/opt/homebrew/bin/brew shellenv)"
    elif [[ -f /usr/local/bin/brew ]]; then
        eval "$(/usr/local/bin/brew shellenv)"
    fi

    if command -v brew &>/dev/null; then
        success "Homebrew installed successfully"
    else
        abort "Homebrew installation failed. Please install it manually:\n  /bin/bash -c \"\$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)\""
    fi
fi

# -- Python 3 --
if command -v python3 &>/dev/null; then
    PY_VERSION=$(python3 --version 2>&1 | awk '{print $2}')
    success "Python ${PY_VERSION} is available"
    PYTHON_CMD="python3"
else
    info "Python 3 is not installed — installing automatically..."
    echo ""
    brew install python3
    if command -v python3 &>/dev/null; then
        PY_VERSION=$(python3 --version 2>&1 | awk '{print $2}')
        success "Python ${PY_VERSION} installed"
        PYTHON_CMD="python3"
    else
        abort "Python installation failed."
    fi
fi

# -- readpst (libpst) --
if command -v readpst &>/dev/null; then
    success "readpst (email converter) is installed"
else
    info "readpst is not installed — installing automatically..."
    echo ""
    brew install libpst
    if command -v readpst &>/dev/null; then
        success "readpst installed successfully"
    else
        abort "readpst installation failed."
    fi
fi

# -- Python packages (requirements.txt) --
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
REQ_FILE="${SCRIPT_DIR}/scripts/requirements.txt"
VENV_DIR="${SCRIPT_DIR}/.venv"

# Check if requirements.txt has any actual packages (non-empty, non-comment lines)
HAS_PACKAGES=false
if [[ -f "$REQ_FILE" ]]; then
    if grep -qE '^[^#[:space:]]' "$REQ_FILE" 2>/dev/null; then
        HAS_PACKAGES=true
    fi
fi

if [[ "$HAS_PACKAGES" == true ]]; then
    info "Found Python packages in requirements.txt"

    if [[ -d "$VENV_DIR" ]] && [[ -f "${VENV_DIR}/bin/python3" ]]; then
        success "Virtual environment already exists"
        PYTHON_CMD="${VENV_DIR}/bin/python3"
    else
        info "Creating virtual environment..."
        ${PYTHON_CMD} -m venv "$VENV_DIR"
        if [[ -f "${VENV_DIR}/bin/python3" ]]; then
            success "Virtual environment created"
            PYTHON_CMD="${VENV_DIR}/bin/python3"
        else
            abort "Failed to create virtual environment."
        fi
    fi

    info "Installing Python packages..."
    "${VENV_DIR}/bin/pip3" install --quiet -r "$REQ_FILE"
    success "Python packages installed"
else
    success "No additional Python packages needed"
fi

success "All requirements are met!"
press_enter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 2: FIND PST FILE
# ══════════════════════════════════════════════════════════════════════════════

step_header 2 $TOTAL_STEPS "Finding Your Email Archive"

PST_FILES=()
while IFS= read -r -d '' f; do
    PST_FILES+=("$f")
done < <(find . -maxdepth 1 -iname "*.pst" -print0 2>/dev/null)

if [[ ${#PST_FILES[@]} -eq 0 ]]; then
    fail "No .pst files found in this folder."
    echo ""
    echo -e "  ${DIM}Please place your .pst file in the same folder${RESET}"
    echo -e "  ${DIM}as this script and run it again.${RESET}"
    echo ""
    echo -e "  ${DIM}Current folder: $(pwd)${RESET}"
    abort "No .pst file found."
fi

if [[ ${#PST_FILES[@]} -eq 1 ]]; then
    PST_FILE="${PST_FILES[0]}"
    PST_NAME=$(basename "$PST_FILE")
    PST_SIZE=$(stat -f%z "$PST_FILE" 2>/dev/null || stat --printf="%s" "$PST_FILE" 2>/dev/null)
    PST_HUMAN=$(human_size "$PST_SIZE")

    echo -e "  ${BOLD}Found:${RESET} ${CYAN}${PST_NAME}${RESET} (${PST_HUMAN})"
    echo ""
    if ! confirm "Use this file?"; then
        abort "No file selected."
    fi
else
    echo -e "  ${BOLD}Multiple .pst files found:${RESET}"
    echo ""
    for i in "${!PST_FILES[@]}"; do
        local_name=$(basename "${PST_FILES[$i]}")
        local_size=$(stat -f%z "${PST_FILES[$i]}" 2>/dev/null || stat --printf="%s" "${PST_FILES[$i]}" 2>/dev/null)
        local_human=$(human_size "$local_size")
        echo -e "    ${GREEN}$((i + 1))${RESET}  ${local_name} (${local_human})"
    done
    echo ""
    prompt "Enter number [1-${#PST_FILES[@]}]: "
    read -r choice
    choice=$((choice - 1))
    if [[ $choice -lt 0 || $choice -ge ${#PST_FILES[@]} ]]; then
        abort "Invalid selection."
    fi
    PST_FILE="${PST_FILES[$choice]}"
    PST_NAME=$(basename "$PST_FILE")
    PST_SIZE=$(stat -f%z "$PST_FILE" 2>/dev/null || stat --printf="%s" "$PST_FILE" 2>/dev/null)
    PST_HUMAN=$(human_size "$PST_SIZE")
    success "Selected: ${PST_NAME} (${PST_HUMAN})"
fi

# Derive output folder name from PST filename
PST_BASENAME="${PST_NAME%.*}"
EML_DIR="./${PST_BASENAME}_emails"
CHECKPOINT_FILE="./${PST_BASENAME}_checkpoint.json"

press_enter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 3: CONVERT PST → EML
# ══════════════════════════════════════════════════════════════════════════════

step_header 3 $TOTAL_STEPS "Converting Emails"

SKIP_CONVERSION=false

if [[ -d "$EML_DIR" ]]; then
    EXISTING_COUNT=$(find "$EML_DIR" -maxdepth 1 -name "*.eml" 2>/dev/null | wc -l | tr -d ' ')
    if [[ "$EXISTING_COUNT" -gt 0 ]]; then
        success "Found ${EXISTING_COUNT} previously converted emails in ${EML_DIR}"
        echo ""
        echo -e "  ${DIM}It looks like you've already converted this file before.${RESET}"
        echo ""
        echo -e "    ${GREEN}1${RESET}  Skip conversion — use the existing ${EXISTING_COUNT} emails"
        echo -e "    ${GREEN}2${RESET}  Re-convert — delete and start fresh"
        echo ""
        prompt "Enter choice [1/2]: "
        read -r conv_choice
        if [[ "$conv_choice" == "1" ]]; then
            SKIP_CONVERSION=true
            success "Using existing converted emails"
        else
            info "Removing old converted emails..."
            rm -rf "$EML_DIR"
        fi
    fi
fi

if [[ "$SKIP_CONVERSION" == false ]]; then
    mkdir -p "$EML_DIR"

    echo -e "  ${DIM}Converting ${PST_NAME} (${PST_HUMAN})...${RESET}"
    echo -e "  ${DIM}This may take a while for large files.${RESET}"
    echo ""

    TEMP_DIR="${EML_DIR}/_temp_readpst"
    mkdir -p "$TEMP_DIR"

    info "Running readpst..."
    echo ""

    if readpst -o "$TEMP_DIR" -r -e "$PST_FILE" 2>&1 | while IFS= read -r line; do
        echo -e "    ${DIM}${line}${RESET}"
    done; then
        success "PST extraction complete"
    else
        warn "readpst reported some warnings (this is usually OK)"
    fi

    echo ""
    info "Organizing email files..."

    # readpst -e creates individual .eml files in subdirectories
    EML_COUNT=0
    while IFS= read -r -d '' eml; do
        EML_COUNT=$((EML_COUNT + 1))
        DEST_NAME=$(printf "%06d_%s" "$EML_COUNT" "$(basename "$eml")")
        # Truncate very long filenames
        if [[ ${#DEST_NAME} -gt 200 ]]; then
            EXT="${DEST_NAME##*.}"
            DEST_NAME="${DEST_NAME:0:195}.${EXT}"
        fi
        mv "$eml" "${EML_DIR}/${DEST_NAME}"
        if (( EML_COUNT % 500 == 0 )); then
            echo -e "    ${DIM}Processed ${EML_COUNT} emails...${RESET}"
        fi
    done < <(find "$TEMP_DIR" -type f -name "*.eml" -print0 2>/dev/null)

    # Clean up temp
    rm -rf "$TEMP_DIR"

    if [[ "$EML_COUNT" -eq 0 ]]; then
        abort "No emails were extracted from the PST file. The file may be empty or corrupted."
    fi

    echo ""
    echo -e "  ${BG_GREEN}${WHITE}                                                 ${RESET}"
    echo -e "  ${BG_GREEN}${WHITE}   ✓  Converted ${EML_COUNT} emails successfully!       ${RESET}"
    echo -e "  ${BG_GREEN}${WHITE}                                                 ${RESET}"
    echo ""
    echo -e "  ${DIM}Saved to: ${EML_DIR}${RESET}"
fi

# Count actual emails
TOTAL_EMAILS=$(find "$EML_DIR" -maxdepth 1 -name "*.eml" 2>/dev/null | wc -l | tr -d ' ')
success "${TOTAL_EMAILS} emails ready for upload"

press_enter

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 4: EMAIL SERVER SETUP
# ══════════════════════════════════════════════════════════════════════════════

step_header 4 $TOTAL_STEPS "Email Server Setup"

echo -e "  ${DIM}Enter the details for your destination email account.${RESET}"
echo -e "  ${DIM}This is where the emails will be uploaded to.${RESET}"
echo ""

# IMAP Server
prompt "IMAP server (e.g. mail.yourdomain.com): "
read -r IMAP_SERVER
if [[ -z "$IMAP_SERVER" ]]; then
    abort "IMAP server is required."
fi

# Email / Username
echo ""
prompt "Email address (e.g. you@yourdomain.com): "
read -r IMAP_USER
if [[ -z "$IMAP_USER" ]]; then
    abort "Email address is required."
fi

# Password
echo ""
prompt "Password (hidden): "
read -rs IMAP_PASS
echo ""
if [[ -z "$IMAP_PASS" ]]; then
    abort "Password is required."
fi

# SSL
echo ""
USE_SSL="true"
if ! confirm "Use SSL/TLS? (recommended)" "y"; then
    USE_SSL="false"
fi

# Mailbox — list available folders from the server
echo ""
echo -e "  ${DIM}Connecting to list available mailbox folders...${RESET}"

FOLDER_LIST_SCRIPT=$(mktemp /tmp/email_folders_XXXXXX)
cat > "$FOLDER_LIST_SCRIPT" << 'PYFOLDERS'
import sys, imaplib
server, user, pw, use_ssl = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4] == "true"
try:
    c = (imaplib.IMAP4_SSL if use_ssl else imaplib.IMAP4)(server)
    c.login(user, pw)
    ok, data = c.list()
    if ok == 'OK':
        for item in data:
            if item is None:
                continue
            line = item.decode('utf-8', errors='replace') if isinstance(item, bytes) else str(item)
            parts = line.rsplit('"', 2)
            if len(parts) >= 2:
                folder = parts[-1].strip().strip('"')
            else:
                folder = line.split()[-1].strip('"')
            if folder:
                print(folder)
    c.logout()
except Exception as e:
    print("ERROR:" + str(e), file=sys.stderr)
    sys.exit(1)
PYFOLDERS

IMAP_FOLDERS=""
if IMAP_FOLDERS=$(${PYTHON_CMD} "$FOLDER_LIST_SCRIPT" "$IMAP_SERVER" "$IMAP_USER" "$IMAP_PASS" "$USE_SSL" 2>/dev/null); then
    FOLDER_COUNT=$(echo "$IMAP_FOLDERS" | wc -l | tr -d ' ')
    if [[ "$FOLDER_COUNT" -gt 0 ]] && [[ -n "$IMAP_FOLDERS" ]]; then
        echo ""
        echo -e "  ${BOLD}Available mailbox folders:${RESET}"
        echo ""
        IDX=0
        while IFS= read -r folder; do
            IDX=$((IDX + 1))
            if [[ "$folder" == "INBOX" ]]; then
                echo -e "    ${GREEN}${IDX}${RESET}  ${folder} ${DIM}(default)${RESET}"
            else
                echo -e "    ${GREEN}${IDX}${RESET}  ${folder}"
            fi
        done <<< "$IMAP_FOLDERS"
        echo ""
        prompt "Enter folder number or type a name [1]: "
        read -r MAILBOX_CHOICE
        MAILBOX_CHOICE="${MAILBOX_CHOICE:-1}"

        # Check if it's a number (select from list) or a typed name
        if echo "$MAILBOX_CHOICE" | grep -qE '^[0-9]+$'; then
            IMAP_MAILBOX=$(echo "$IMAP_FOLDERS" | sed -n "${MAILBOX_CHOICE}p")
            if [[ -z "$IMAP_MAILBOX" ]]; then
                warn "Invalid selection. Using INBOX."
                IMAP_MAILBOX="INBOX"
            fi
        else
            IMAP_MAILBOX="$MAILBOX_CHOICE"
        fi
        success "Selected folder: ${IMAP_MAILBOX}"
    else
        prompt "Mailbox [INBOX]: "
        read -r IMAP_MAILBOX
        IMAP_MAILBOX="${IMAP_MAILBOX:-INBOX}"
    fi
else
    warn "Could not list folders (connection will be retried during upload)"
    echo ""
    echo -e "  ${DIM}Which mailbox/folder should emails go into?${RESET}"
    prompt "Mailbox [INBOX]: "
    read -r IMAP_MAILBOX
    IMAP_MAILBOX="${IMAP_MAILBOX:-INBOX}"
fi
rm -f "$FOLDER_LIST_SCRIPT"

# Upload delay
echo ""
echo -e "  ${DIM}Delay between uploads prevents overloading the server.${RESET}"
prompt "Delay between uploads in ms [100]: "
read -r UPLOAD_DELAY
UPLOAD_DELAY="${UPLOAD_DELAY:-100}"

echo ""
echo -e "  ${BOLD}Configuration summary:${RESET}"
echo ""
echo -e "    Server   : ${CYAN}${IMAP_SERVER}${RESET}"
echo -e "    Email    : ${CYAN}${IMAP_USER}${RESET}"
echo -e "    Password : ${DIM}(hidden)${RESET}"
echo -e "    Mailbox  : ${CYAN}${IMAP_MAILBOX}${RESET}"
echo -e "    SSL/TLS  : ${CYAN}${USE_SSL}${RESET}"
echo -e "    Delay    : ${CYAN}${UPLOAD_DELAY}ms${RESET}"
echo -e "    Emails   : ${CYAN}${TOTAL_EMAILS}${RESET}"
echo ""

if ! confirm "Start uploading?"; then
    echo ""
    echo -e "  ${DIM}Your converted emails are saved in: ${EML_DIR}${RESET}"
    echo -e "  ${DIM}You can run this wizard again to upload them later.${RESET}"
    exit 0
fi

# ══════════════════════════════════════════════════════════════════════════════
#  STEP 5: UPLOAD
# ══════════════════════════════════════════════════════════════════════════════

step_header 5 $TOTAL_STEPS "Uploading Emails"

# Check for existing checkpoint
if [[ -f "$CHECKPOINT_FILE" ]]; then
    PREV_UPLOADED=$(${PYTHON_CMD} -c "import json; d=json.load(open('${CHECKPOINT_FILE}')); print(len(d.get('uploaded_files',[])))" 2>/dev/null || echo "0")
    if [[ "$PREV_UPLOADED" -gt 0 ]]; then
        success "Found checkpoint: ${PREV_UPLOADED} emails already uploaded"
        info "Will resume from where it left off."
        echo ""
    fi
fi

echo -e "  ${DIM}Uploading ${TOTAL_EMAILS} emails to ${IMAP_SERVER}...${RESET}"
echo -e "  ${DIM}Press Ctrl+C to pause — you can resume any time.${RESET}"
echo ""

# Generate the Python upload script in a temp location
UPLOAD_SCRIPT=$(mktemp /tmp/email_uploader_XXXXXX)
trap "rm -f '$UPLOAD_SCRIPT'; cleanup_on_exit" EXIT

cat > "$UPLOAD_SCRIPT" << 'PYTHON_UPLOAD_SCRIPT'
import os, sys, json, time, hashlib, imaplib, email, email.policy, socket
from pathlib import Path
from datetime import datetime, timezone

# ── Colors ──
C_RESET  = "\033[0m"
C_BOLD   = "\033[1m"
C_DIM    = "\033[2m"
C_RED    = "\033[1;31m"
C_GREEN  = "\033[1;32m"
C_YELLOW = "\033[1;33m"
C_CYAN   = "\033[1;36m"
C_BG_GRN = "\033[42m"
C_WHITE  = "\033[1;37m"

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
                    sys.stdout.write(f"\n  {C_YELLOW}⚠ Connection error. Retrying in {w}s "
                                     f"(attempt {attempt}/{self.MAX_RETRIES})...{C_RESET}\n")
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
        print(f"  {C_RED}✗ No .eml files found.{C_RESET}")
        sys.exit(1)

    ckpt = load_checkpoint(ckpt_path)
    done_files = ckpt['_file_set']
    done_ids   = ckpt['_msg_id_set']

    conn = IMAPConn(server, user, pw, mailbox, use_ssl)
    sys.stdout.write(f"  Connecting to {C_CYAN}{server}{C_RESET}...")
    sys.stdout.flush()
    try:
        conn.connect()
    except Exception as e:
        print(f"\n\n  {C_RED}✗ Connection failed: {e}{C_RESET}")
        print(f"\n  {C_DIM}Please check your server, email, and password.{C_RESET}\n")
        sys.exit(1)
    print(f" {C_GREEN}✓ Connected!{C_RESET}\n")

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
            bar = '█' * filled + '░' * (bw - filled)
            trunc = (name[:38] + '…') if len(name) > 38 else name
            line = (f"\r  {C_CYAN}{bar}{C_RESET} {pct:5.1f}% "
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
                sys.stdout.write(f"\n  {C_RED}✗ {name}: {e}{C_RESET}\n")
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
        print(f"\n\n  {C_YELLOW}⚠ Paused by user.{C_RESET}")
        print(f"  {C_DIM}Run the wizard again to resume.{C_RESET}")
    finally:
        conn.close()
        ckpt['total_failed'] = ckpt.get('total_failed', 0) + failed
        save_checkpoint(ckpt, ckpt_path)

    elapsed = time.time() - t0
    print(f"\n")
    print(f"  {C_BG_GRN}{C_WHITE}                                                 {C_RESET}")
    print(f"  {C_BG_GRN}{C_WHITE}            Upload Complete!                      {C_RESET}")
    print(f"  {C_BG_GRN}{C_WHITE}                                                 {C_RESET}")
    print()
    print(f"  {C_GREEN}✓{C_RESET} Uploaded  : {C_BOLD}{uploaded:,}{C_RESET}")
    print(f"  {C_GREEN}✓{C_RESET} Skipped   : {skipped:,} (already uploaded)")
    if failed:
        print(f"  {C_RED}✗{C_RESET} Failed    : {failed:,}")
    print(f"  {C_DIM}  Total     : {total:,} emails{C_RESET}")
    print(f"  {C_DIM}  Time      : {fmt_dur(elapsed)}{C_RESET}")
    cum = len(ckpt['uploaded_files'])
    print(f"  {C_DIM}  Lifetime  : {cum:,} across all runs{C_RESET}")
    print()

if __name__ == '__main__':
    main()
PYTHON_UPLOAD_SCRIPT

# Run the upload
${PYTHON_CMD} "$UPLOAD_SCRIPT" \
    "$EML_DIR" \
    "$IMAP_SERVER" \
    "$IMAP_USER" \
    "$IMAP_PASS" \
    "$IMAP_MAILBOX" \
    "$USE_SSL" \
    "$UPLOAD_DELAY" \
    "$CHECKPOINT_FILE"

echo ""
echo -e "  ${DIM}Checkpoint saved to: ${CHECKPOINT_FILE}${RESET}"
echo -e "  ${DIM}Converted emails in: ${EML_DIR}${RESET}"
echo ""
