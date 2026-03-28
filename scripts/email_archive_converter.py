#!/usr/bin/env python3
"""
Email Archive to MIME Converter
Converts Microsoft Outlook .pst files and Apple Mail .olm files to MIME format (.eml files)
for importing into cPanel email IMAP accounts. Handles emails with attachments.
"""

import os
import sys
import subprocess
import email
import email.parser
import email.utils
import email.header
import email.mime.multipart
import email.mime.text
import email.mime.base
import zipfile
import mailbox
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
import argparse
import shutil
import tempfile
import html


def check_readpst():
    """Check if readpst is available."""
    if not shutil.which('readpst'):
        print("Error: readpst command not found.")
        print("\nPlease install libpst:")
        print("  macOS: brew install libpst")
        print("  Ubuntu/Debian: sudo apt-get install libpst-dev pst-utils")
        print("  CentOS/RHEL: sudo yum install libpst-devel")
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


def detect_file_type(file_path):
    """Detect if file is .pst or .olm based on extension and content."""
    file_path = Path(file_path)
    
    # Check extension first
    ext = file_path.suffix.lower()
    if ext == '.pst':
        return 'pst'
    elif ext == '.olm':
        return 'olm'
    
    # Check file content
    try:
        with open(file_path, 'rb') as f:
            header = f.read(4)
            # OLM files are zip archives (PK header)
            if header.startswith(b'PK'):
                return 'olm'
            # PST files have specific header
            elif header == b'!BDN' or header[:2] == b'\x21\x42':
                return 'pst'
    except:
        pass
    
    # Default based on extension
    return ext[1:] if ext else 'unknown'


def convert_pst_to_mh(pst_file_path, temp_dir):
    """
    Convert PST file to MH format (separate RFC822 files) using readpst.
    
    Args:
        pst_file_path: Path to the .pst file
        temp_dir: Temporary directory for MH format files
    """
    pst_file_path = Path(pst_file_path)
    temp_dir = Path(temp_dir)
    temp_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"Converting PST to MH format using readpst...")
    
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
        print("✓ PST converted to MH format successfully")
        return True
    except subprocess.CalledProcessError as e:
        print(f"Error running readpst: {e.stderr}", file=sys.stderr)
        return False
    except FileNotFoundError:
        check_readpst()
        return False


def extract_olm_file(olm_file_path, temp_dir):
    """
    Extract .olm file (which is a zip archive) to temporary directory.
    
    Args:
        olm_file_path: Path to the .olm file
        temp_dir: Temporary directory for extracted files
    """
    olm_file_path = Path(olm_file_path)
    temp_dir = Path(temp_dir)
    temp_dir.mkdir(parents=True, exist_ok=True)
    
    print(f"Extracting OLM archive...")
    
    try:
        with zipfile.ZipFile(olm_file_path, 'r') as zip_ref:
            zip_ref.extractall(temp_dir)
        print("✓ OLM file extracted successfully")
        return True
    except zipfile.BadZipFile:
        print(f"Error: {olm_file_path} is not a valid zip file", file=sys.stderr)
        return False
    except Exception as e:
        print(f"Error extracting OLM file: {e}", file=sys.stderr)
        return False


def find_mbox_files(directory):
    """
    Find all mbox files in a directory recursively.
    
    Args:
        directory: Directory to search
    Returns:
        List of mbox file paths
    """
    directory = Path(directory)
    mbox_files = []
    
    # Look for .mbox files
    mbox_files.extend(directory.rglob('*.mbox'))
    
    # Also look for files named "mbox" or in typical mbox locations
    for path in directory.rglob('*'):
        if path.is_file():
            name = path.name.lower()
            # Common mbox file names
            if name == 'mbox' or name.endswith('.mbox'):
                if path not in mbox_files:
                    mbox_files.append(path)
    
    return mbox_files


def find_xml_message_files(directory):
    """
    Find all XML message files in a directory recursively.
    OLM files contain message_*.xml files.
    
    Args:
        directory: Directory to search
    Returns:
        List of XML message file paths
    """
    directory = Path(directory)
    xml_files = []
    
    # Look for message_*.xml files (OLM format)
    xml_files.extend(directory.rglob('message_*.xml'))
    
    return sorted(xml_files)


def parse_olm_xml_message(xml_file_path, extract_dir):
    """
    Parse an OLM XML message file and extract email data.
    
    Args:
        xml_file_path: Path to the XML message file
        extract_dir: Base directory where OLM was extracted (for finding attachments)
    Returns:
        Dictionary with email data or None if parsing fails
    """
    try:
        tree = ET.parse(xml_file_path)
        root = tree.getroot()
        
        # Find the email element
        email_elem = root.find('.//email')
        if email_elem is None:
            return None
        
        # Extract email fields
        email_data = {}
        
        # Subject
        subject_elem = email_elem.find('OPFMessageCopySubject')
        email_data['subject'] = subject_elem.text if subject_elem is not None and subject_elem.text else 'No Subject'
        
        # From
        from_elem = email_elem.find('.//OPFMessageCopyFromAddresses/emailAddress')
        if from_elem is not None:
            from_name = from_elem.get('OPFContactEmailAddressName', '')
            from_addr = from_elem.get('OPFContactEmailAddressAddress', '')
            if from_name and from_addr:
                email_data['from'] = f'{from_name} <{from_addr}>'
            elif from_addr:
                email_data['from'] = from_addr
            else:
                email_data['from'] = 'unknown@unknown.com'
        else:
            email_data['from'] = 'unknown@unknown.com'
        
        # To
        to_addresses = []
        for to_elem in email_elem.findall('.//OPFMessageCopyToAddresses/emailAddress'):
            to_name = to_elem.get('OPFContactEmailAddressName', '')
            to_addr = to_elem.get('OPFContactEmailAddressAddress', '')
            if to_name and to_addr:
                to_addresses.append(f'{to_name} <{to_addr}>')
            elif to_addr:
                to_addresses.append(to_addr)
        email_data['to'] = ', '.join(to_addresses) if to_addresses else ''
        
        # Cc
        cc_addresses = []
        for cc_elem in email_elem.findall('.//OPFMessageCopyCCAddresses/emailAddress'):
            cc_name = cc_elem.get('OPFContactEmailAddressName', '')
            cc_addr = cc_elem.get('OPFContactEmailAddressAddress', '')
            if cc_name and cc_addr:
                cc_addresses.append(f'{cc_name} <{cc_addr}>')
            elif cc_addr:
                cc_addresses.append(cc_addr)
        email_data['cc'] = ', '.join(cc_addresses) if cc_addresses else ''
        
        # Date
        date_elem = email_elem.find('OPFMessageCopyReceivedTime')
        if date_elem is None:
            date_elem = email_elem.find('OPFMessageCopySentTime')
        if date_elem is not None and date_elem.text:
            try:
                # Parse ISO format date
                date_str = date_elem.text.replace('T', ' ').split('.')[0]
                email_data['date'] = datetime.strptime(date_str, '%Y-%m-%d %H:%M:%S')
            except:
                email_data['date'] = datetime.now()
        else:
            email_data['date'] = datetime.now()
        
        # Body - prefer HTML, fallback to plain text
        html_body_elem = email_elem.find('OPFMessageCopyHTMLBody')
        body_elem = email_elem.find('OPFMessageCopyBody')
        
        if html_body_elem is not None and html_body_elem.text:
            email_data['html_body'] = html.unescape(html_body_elem.text)
        else:
            email_data['html_body'] = None
        
        if body_elem is not None and body_elem.text:
            email_data['text_body'] = html.unescape(body_elem.text)
        else:
            email_data['text_body'] = None
        
        # Message ID
        msg_id_elem = email_elem.find('OPFMessageCopyMessageID')
        email_data['message_id'] = msg_id_elem.text if msg_id_elem is not None and msg_id_elem.text else None
        
        # Attachments
        attachments = []
        for att_elem in email_elem.findall('.//OPFMessageCopyAttachmentList/messageAttachment'):
            att_name = att_elem.get('OPFAttachmentName', '')
            att_url = att_elem.get('OPFAttachmentURL', '')
            att_type = att_elem.get('OPFAttachmentContentType', 'application/octet-stream')
            att_id = att_elem.get('OPFAttachmentContentID', '')
            
            if att_url:
                # Attachment path is relative to extract_dir
                att_path = extract_dir / att_url
                if att_path.exists():
                    attachments.append({
                        'name': att_name,
                        'path': att_path,
                        'content_type': att_type,
                        'content_id': att_id
                    })
        
        email_data['attachments'] = attachments
        
        return email_data
    
    except Exception as e:
        print(f"Error parsing XML message {xml_file_path}: {e}", file=sys.stderr)
        return None


def convert_olm_xml_to_eml(xml_file_path, extract_dir, output_dir, message_count):
    """
    Convert an OLM XML message file to .eml format.
    
    Args:
        xml_file_path: Path to XML message file
        extract_dir: Base directory where OLM was extracted
        output_dir: Directory to save .eml file
        message_count: Message number for filename
    Returns:
        True if successful, False otherwise
    """
    email_data = parse_olm_xml_message(xml_file_path, extract_dir)
    if not email_data:
        return False
    
    try:
        # Create MIME message
        # Use 'mixed' if there are attachments, 'alternative' if only body content
        has_attachments = bool(email_data.get('attachments'))
        if has_attachments:
            msg = email.mime.multipart.MIMEMultipart('mixed')
        else:
            msg = email.mime.multipart.MIMEMultipart('alternative')
        
        # Set headers
        msg['Subject'] = email_data['subject']
        msg['From'] = email_data['from']
        if email_data.get('to'):
            msg['To'] = email_data['to']
        if email_data.get('cc'):
            msg['Cc'] = email_data['cc']
        msg['Date'] = email.utils.formatdate(email_data['date'].timestamp())
        
        if email_data.get('message_id'):
            msg['Message-ID'] = f"<{email_data['message_id']}>"
        else:
            msg['Message-ID'] = email.utils.make_msgid()
        
        # Add body
        if has_attachments:
            # If we have attachments, wrap body in multipart/alternative
            if email_data.get('html_body') and email_data.get('text_body'):
                # Both HTML and text
                alt_msg = email.mime.multipart.MIMEMultipart('alternative')
                text_part = email.mime.text.MIMEText(email_data['text_body'], 'plain', 'utf-8')
                alt_msg.attach(text_part)
                html_part = email.mime.text.MIMEText(email_data['html_body'], 'html', 'utf-8')
                alt_msg.attach(html_part)
                msg.attach(alt_msg)
            elif email_data.get('html_body'):
                # Only HTML
                html_part = email.mime.text.MIMEText(email_data['html_body'], 'html', 'utf-8')
                msg.attach(html_part)
            elif email_data.get('text_body'):
                # Only text
                text_part = email.mime.text.MIMEText(email_data['text_body'], 'plain', 'utf-8')
                msg.attach(text_part)
            else:
                # Empty body
                text_part = email.mime.text.MIMEText('', 'plain', 'utf-8')
                msg.attach(text_part)
        else:
            # No attachments - use alternative for body
            if email_data.get('html_body') and email_data.get('text_body'):
                # Both HTML and text
                text_part = email.mime.text.MIMEText(email_data['text_body'], 'plain', 'utf-8')
                msg.attach(text_part)
                html_part = email.mime.text.MIMEText(email_data['html_body'], 'html', 'utf-8')
                msg.attach(html_part)
            elif email_data.get('html_body'):
                # Only HTML
                html_part = email.mime.text.MIMEText(email_data['html_body'], 'html', 'utf-8')
                msg.attach(html_part)
            elif email_data.get('text_body'):
                # Only text
                text_part = email.mime.text.MIMEText(email_data['text_body'], 'plain', 'utf-8')
                msg.attach(text_part)
            else:
                # Empty body
                text_part = email.mime.text.MIMEText('', 'plain', 'utf-8')
                msg.attach(text_part)
        
        # Add attachments
        for att in email_data.get('attachments', []):
            try:
                with open(att['path'], 'rb') as f:
                    att_data = f.read()
                
                main_type, sub_type = att['content_type'].split('/', 1) if '/' in att['content_type'] else ('application', 'octet-stream')
                att_part = email.mime.base.MIMEBase(main_type, sub_type)
                att_part.set_payload(att_data)
                email.encoders.encode_base64(att_part)
                
                # Use Content-ID if available (for inline images)
                if att.get('content_id'):
                    att_part.add_header('Content-ID', f"<{att['content_id']}>")
                    att_part.add_header('Content-Disposition', f'inline; filename="{att["name"]}"')
                else:
                    att_part.add_header('Content-Disposition', f'attachment; filename="{att["name"]}"')
                
                msg.attach(att_part)
            except Exception as e:
                print(f"  Warning: Could not attach {att['name']}: {e}", file=sys.stderr)
        
        # Create filename
        safe_subject = sanitize_filename(email_data['subject'])
        timestamp = email_data['date'].strftime("%Y%m%d_%H%M%S")
        filename = f"{message_count:05d}_{timestamp}_{safe_subject[:50]}.eml"
        filepath = output_dir / filename
        
        # Write message to file
        with open(filepath, 'wb') as f:
            f.write(msg.as_bytes())
        
        print(f"  ✓ Saved: {filename}")
        return True
    
    except Exception as e:
        print(f"  ✗ Error converting message: {e}", file=sys.stderr)
        return False


def convert_mbox_to_eml(mbox_file, output_dir, message_count_start=0):
    """
    Convert a single mbox file to individual .eml files.
    
    Args:
        mbox_file: Path to mbox file
        output_dir: Directory to save .eml files
        message_count_start: Starting message number
    Returns:
        Number of messages converted
    """
    mbox_file = Path(mbox_file)
    output_dir = Path(output_dir)
    message_count = message_count_start
    
    try:
        # Open mbox file
        mbox = mailbox.mbox(str(mbox_file))
        
        for msg in mbox:
            message_count += 1
            try:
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
                
                # Create filename
                safe_subject = sanitize_filename(subject)
                filename = f"{message_count:05d}_{timestamp}_{safe_subject[:50]}.eml"
                filepath = output_dir / filename
                
                # Write message to file
                with open(filepath, 'wb') as f:
                    f.write(msg.as_bytes())
                
                print(f"  ✓ Saved: {filename}")
            
            except Exception as e:
                print(f"  ✗ Error processing message {message_count}: {e}", file=sys.stderr)
                continue
        
        mbox.close()
    
    except Exception as e:
        print(f"Error processing mbox file {mbox_file}: {e}", file=sys.stderr)
    
    return message_count - message_count_start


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
    
    # Find all message files (numbered files without extension)
    message_files = []
    
    for path in mh_dir.rglob('*'):
        if path.is_file():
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


def convert_olm_to_eml(olm_file_path, output_dir, keep_temp=False):
    """
    Convert OLM file to MIME format (.eml files).
    
    Args:
        olm_file_path: Path to the .olm file
        output_dir: Directory to save .eml files
        keep_temp: Keep temporary extracted files (default: False)
    """
    olm_file_path = Path(olm_file_path)
    output_dir = Path(output_dir)
    
    if not olm_file_path.exists():
        raise FileNotFoundError(f"OLM file not found: {olm_file_path}")
    
    # Create temporary directory for extracted files
    temp_dir = output_dir / "_temp_olm"
    
    try:
        # Step 1: Extract OLM file (it's a zip archive)
        if not extract_olm_file(olm_file_path, temp_dir):
            raise Exception("Failed to extract OLM file")
        
        # Step 2: Find and convert messages
        print(f"\nSearching for message files in extracted archive...")
        
        # First try XML message files (OLM format)
        xml_files = find_xml_message_files(temp_dir)
        
        if xml_files:
            print(f"Found {len(xml_files)} XML message files")
            message_count = 0
            for xml_file in xml_files:
                if convert_olm_xml_to_eml(xml_file, temp_dir, output_dir, message_count + 1):
                    message_count += 1
            print(f"\n✓ Converted {message_count} messages to .eml files")
        else:
            # Fallback to mbox files
            print("No XML message files found. Searching for mbox files...")
            mbox_files = find_mbox_files(temp_dir)
            
            if mbox_files:
                print(f"Found {len(mbox_files)} mbox files")
                message_count = 0
                for mbox_file in mbox_files:
                    print(f"\nProcessing mbox file: {mbox_file.relative_to(temp_dir)}")
                    count = convert_mbox_to_eml(mbox_file, output_dir, message_count)
                    message_count += count
                print(f"\n✓ Converted {message_count} messages to .eml files")
            else:
                print("\nWarning: No message files found. The OLM file might be empty or in an unexpected format.")
                all_files = list(temp_dir.rglob('*'))
                print(f"Found {len([f for f in all_files if f.is_file()])} total files in archive")
        
        print(f"\n✓ Conversion complete! Files saved to: {output_dir}")
    
    finally:
        # Clean up temporary files
        if not keep_temp and temp_dir.exists():
            print(f"\nCleaning up temporary files...")
            shutil.rmtree(temp_dir, ignore_errors=True)


def convert_pst_to_eml(pst_file_path, output_dir, keep_temp=False):
    """
    Convert PST file to MIME format (.eml files).
    
    Args:
        pst_file_path: Path to the .pst file
        output_dir: Directory to save .eml files
        keep_temp: Keep temporary files (default: False)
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
        if not convert_pst_to_mh(pst_file_path, temp_dir):
            raise Exception("Failed to convert PST to MH format")
        
        # Step 2: Convert MH format files to individual .eml files
        convert_mh_to_eml(temp_dir, output_dir)
        
        print(f"\n✓ Conversion complete! Files saved to: {output_dir}")
    
    finally:
        # Clean up temporary files
        if not keep_temp and temp_dir.exists():
            print(f"\nCleaning up temporary files...")
            shutil.rmtree(temp_dir, ignore_errors=True)


def convert_archive_to_eml(archive_file_path, output_dir, keep_temp=False):
    """
    Convert email archive file (.pst or .olm) to MIME format (.eml files).
    Automatically detects file type.
    
    Args:
        archive_file_path: Path to the archive file (.pst or .olm)
        output_dir: Directory to save .eml files
        keep_temp: Keep temporary files (default: False)
    """
    archive_file_path = Path(archive_file_path)
    
    if not archive_file_path.exists():
        raise FileNotFoundError(f"Archive file not found: {archive_file_path}")
    
    # Detect file type
    file_type = detect_file_type(archive_file_path)
    
    print(f"Detected file type: {file_type.upper()}")
    
    if file_type == 'pst':
        convert_pst_to_eml(archive_file_path, output_dir, keep_temp)
    elif file_type == 'olm':
        convert_olm_to_eml(archive_file_path, output_dir, keep_temp)
    else:
        raise ValueError(f"Unsupported file type: {file_type}. Supported types: .pst, .olm")


def main():
    parser = argparse.ArgumentParser(
        description='Convert email archive files (.pst or .olm) to MIME format (.eml) for cPanel IMAP import'
    )
    parser.add_argument('archive_file', help='Path to the archive file (.pst or .olm)')
    parser.add_argument('-o', '--output', default='./eml_output',
                       help='Output directory for .eml files (default: ./eml_output)')
    parser.add_argument('--keep-temp', action='store_true',
                       help='Keep temporary files (for debugging)')
    parser.add_argument('--type', choices=['pst', 'olm', 'auto'],
                       default='auto', help='Force file type (default: auto-detect)')
    
    args = parser.parse_args()
    
    try:
        if args.type == 'auto':
            convert_archive_to_eml(args.archive_file, args.output, args.keep_temp)
        elif args.type == 'pst':
            convert_pst_to_eml(args.archive_file, args.output, args.keep_temp)
        elif args.type == 'olm':
            convert_olm_to_eml(args.archive_file, args.output, args.keep_temp)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
