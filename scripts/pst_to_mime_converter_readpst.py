#!/usr/bin/env python3
"""
PST to MIME Converter (using readpst)
Converts Microsoft Outlook .pst files to MIME format (.eml files) for cPanel IMAP import.
Uses readpst command-line tool (libpst) which is easier to install than pypff.
Handles emails with attachments.
"""

import os
import sys
import subprocess
import email
import email.parser
import email.utils
import email.header
from datetime import datetime
from pathlib import Path
import argparse
import shutil
import mailbox


def check_readpst():
    """Check if readpst is available."""
    if not shutil.which('readpst'):
        print("Error: readpst command not found.")
        print("\nPlease install libpst:")
        print("  macOS: brew install libpst")
        print("  Ubuntu/Debian: sudo apt-get install libpst-dev pst-utils")
        print("  CentOS/RHEL: sudo yum install libpst-devel")
        print("  Or download from: https://www.five-ten-sg.com/libpst/")
        sys.exit(1)


def sanitize_filename(filename):
    """Sanitize filename for filesystem compatibility."""
    if not filename:
        return "untitled"
    # Remove or replace invalid characters
    invalid_chars = '<>:"/\\|?*'
    for char in invalid_chars:
        filename = filename.replace(char, '_')
    # Limit length
    if len(filename) > 200:
        filename = filename[:200]
    return filename


def convert_pst_to_mbox(pst_file_path, temp_dir):
    """
    Convert PST file to MH format (separate RFC822 files) using readpst.
    Note: readpst -M -S creates MH format (numbered files), not mbox format.
    
    Args:
        pst_file_path: Path to the .pst file
        temp_dir: Temporary directory for MH format files
    """
    pst_file_path = Path(pst_file_path)
    temp_dir = Path(temp_dir)
    temp_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"Converting PST to MH format using readpst...")
    
    # readpst options:
    # -o: output directory
    # -r: recursive (process all folders)
    # -D: include deleted items
    # -M: output to mbox format
    # -S: separate mbox files for each folder
    cmd = [
        'readpst',
        '-o', str(temp_dir),
        '-r',  # recursive
        '-M',  # mbox format
        '-S',  # separate mbox files
        str(pst_file_path)
    ]
    
    try:
        result = subprocess.run(cmd, capture_output=True, text=True, check=True)
        print("✓ PST converted to mbox successfully")
        return True
    except subprocess.CalledProcessError as e:
        print(f"Error running readpst: {e.stderr}", file=sys.stderr)
        return False
    except FileNotFoundError:
        check_readpst()
        return False


def convert_mh_to_eml(mh_dir, output_dir):
    """
    Convert MH format files (from readpst -M -S) to individual .eml files.
    MH format creates numbered files (1, 2, 3...) that are already in RFC822 format.
    
    Args:
        mh_dir: Directory containing MH format files
        output_dir: Directory to save .eml files
    """
    mh_dir = Path(mh_dir)
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"\nConverting MH format files to .eml format...")
    
    message_count = 0
    
    # Find all message files (numbered files without extension, or files that look like emails)
    # readpst -M -S creates files named like: 1, 2, 3, etc. (no extension)
    message_files = []
    
    for path in mh_dir.rglob('*'):
        if path.is_file():
            # Check if it's a numbered file (MH format) or looks like an email
            name = path.name
            # Skip RTF body files and other attachments
            if name.endswith('-rtf-body.rtf') or name.endswith('.rtf'):
                continue
            # Include files that are numeric (MH format) or don't have extensions
            if name.isdigit() or (not path.suffix and name not in ['.', '..']):
                message_files.append(path)
    
    # Sort by path to process in order
    message_files.sort()
    
    for msg_file in message_files:
        try:
            # Read the message file (already in RFC822 format)
            with open(msg_file, 'rb') as f:
                msg_content = f.read()
            
            # Parse the message to extract metadata
            try:
                msg = email.message_from_bytes(msg_content)
                
                # Get subject for filename
                subject = msg.get('Subject', 'No Subject')
                if not subject:
                    subject = 'No Subject'
                
                # Decode subject if needed
                try:
                    decoded_header = email.header.decode_header(subject)
                    subject = ''.join([text.decode(encoding or 'utf-8', errors='ignore') if isinstance(text, bytes) else text 
                                     for text, encoding in decoded_header])
                except:
                    pass
                
                # Get date for filename
                date_str = msg.get('Date', '')
                try:
                    if date_str:
                        date_obj = email.utils.parsedate_to_datetime(date_str)
                        timestamp = date_obj.strftime("%Y%m%d_%H%M%S")
                    else:
                        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                except:
                    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                
                message_count += 1
                
                # Create filename
                safe_subject = sanitize_filename(subject)
                filename = f"{message_count:05d}_{timestamp}_{safe_subject[:50]}.eml"
                filepath = output_dir / filename
                
                # Write message to file (already in correct format)
                with open(filepath, 'wb') as f:
                    f.write(msg_content)
                
                print(f"  ✓ Saved: {filename}")
            
            except Exception as e:
                # If parsing fails, still save the file with a generic name
                message_count += 1
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"{message_count:05d}_{timestamp}_message.eml"
                filepath = output_dir / filename
                
                with open(filepath, 'wb') as f:
                    f.write(msg_content)
                
                print(f"  ✓ Saved: {filename} (parsing warning: {e})")
        
        except Exception as e:
            print(f"  ✗ Error processing file {msg_file}: {e}", file=sys.stderr)
            continue
    
    print(f"\n✓ Converted {message_count} messages to .eml files")
    return message_count


def convert_pst_to_mime(pst_file_path, output_dir, keep_temp=False):
    """
    Convert PST file to MIME format (.eml files).
    
    Args:
        pst_file_path: Path to the .pst file
        output_dir: Directory to save .eml files
        keep_temp: Keep temporary mbox files (default: False)
    """
    pst_file_path = Path(pst_file_path)
    output_dir = Path(output_dir)
    
    if not pst_file_path.exists():
        raise FileNotFoundError(f"PST file not found: {pst_file_path}")
    
    # Check for readpst
    check_readpst()
    
    # Create temporary directory for MH format files
    temp_dir = output_dir / "_temp_mh"
    
    try:
        # Step 1: Convert PST to MH format (separate RFC822 files)
        if not convert_pst_to_mbox(pst_file_path, temp_dir):
            raise Exception("Failed to convert PST to MH format")
        
        # Step 2: Convert MH format files to individual .eml files
        convert_mh_to_eml(temp_dir, output_dir)
        
        print(f"\n✓ Conversion complete! Files saved to: {output_dir}")
    
    finally:
        # Clean up temporary files
        if not keep_temp and temp_dir.exists():
            print(f"\nCleaning up temporary files...")
            shutil.rmtree(temp_dir, ignore_errors=True)


def main():
    parser = argparse.ArgumentParser(
        description='Convert PST files to MIME format (.eml) for cPanel IMAP import using readpst'
    )
    parser.add_argument('pst_file', help='Path to the .pst file')
    parser.add_argument('-o', '--output', default='./eml_output',
                       help='Output directory for .eml files (default: ./eml_output)')
    parser.add_argument('--keep-temp', action='store_true',
                       help='Keep temporary mbox files (for debugging)')
    
    args = parser.parse_args()
    
    try:
        convert_pst_to_mime(args.pst_file, args.output, args.keep_temp)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
