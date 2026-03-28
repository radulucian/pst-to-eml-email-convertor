#!/usr/bin/env python3
"""
PST to MIME Converter
Converts Microsoft Outlook .pst files to MIME format (.eml files) for cPanel IMAP import.
Handles emails with attachments.
"""

import os
import sys
import email
import email.mime.multipart
import email.mime.text
import email.mime.base
import email.utils
from datetime import datetime
from pathlib import Path
import argparse
import base64
import mimetypes

try:
    import pypff
except ImportError:
    print("Error: pypff library not found. Please install it using: pip install pypff")
    sys.exit(1)


def sanitize_filename(filename):
    """Sanitize filename for filesystem compatibility."""
    # Remove or replace invalid characters
    invalid_chars = '<>:"/\\|?*'
    for char in invalid_chars:
        filename = filename.replace(char, '_')
    # Limit length
    if len(filename) > 200:
        filename = filename[:200]
    return filename


def format_email_address(address):
    """Format email address from PST format to standard format."""
    if not address:
        return ""
    
    # PST format might be: "Display Name <email@domain.com>" or just "email@domain.com"
    if isinstance(address, str):
        return address
    elif hasattr(address, 'name') and hasattr(address, 'email_address'):
        if address.name and address.email_address:
            return f"{address.name} <{address.email_address}>"
        elif address.email_address:
            return address.email_address
    return str(address)


def get_recipients(message):
    """Extract all recipients from a message."""
    recipients = []
    
    # Try to get recipients
    try:
        if hasattr(message, 'recipients'):
            for recipient in message.recipients:
                email_addr = format_email_address(recipient)
                if email_addr:
                    recipients.append(email_addr)
    except:
        pass
    
    return recipients


def convert_pst_to_mime(pst_file_path, output_dir, folder_name=None):
    """
    Convert PST file to MIME format (.eml files).
    
    Args:
        pst_file_path: Path to the .pst file
        output_dir: Directory to save .eml files
        folder_name: Specific folder to extract (None for all folders)
    """
    pst_file_path = Path(pst_file_path)
    output_dir = Path(output_dir)
    
    if not pst_file_path.exists():
        raise FileNotFoundError(f"PST file not found: {pst_file_path}")
    
    # Create output directory
    output_dir.mkdir(parents=True, exist_ok=True)
    
    # Create attachments directory
    attachments_dir = output_dir / "attachments"
    attachments_dir.mkdir(exist_ok=True)
    
    print(f"Opening PST file: {pst_file_path}")
    pst_file = pypff.file()
    pst_file.open(str(pst_file_path))
    
    try:
        root_folder = pst_file.get_root_folder()
        
        def process_folder(folder, folder_path=""):
            """Recursively process folders and messages."""
            folder_name_display = folder.name if hasattr(folder, 'name') else "Root"
            current_path = f"{folder_path}/{folder_name_display}" if folder_path else folder_name_display
            print(f"Processing folder: {current_path}")
            
            # Process messages in this folder
            message_count = 0
            try:
                for message in folder.sub_messages:
                    message_count += 1
                    try:
                        convert_message_to_mime(message, output_dir, attachments_dir, message_count)
                    except Exception as e:
                        print(f"Error processing message {message_count}: {e}", file=sys.stderr)
                        continue
            except Exception as e:
                print(f"Error accessing messages in folder {current_path}: {e}", file=sys.stderr)
            
            # Process subfolders
            try:
                for subfolder in folder.sub_folders:
                    if folder_name is None or folder_name in current_path:
                        process_folder(subfolder, current_path)
            except Exception as e:
                print(f"Error accessing subfolders in {current_path}: {e}", file=sys.stderr)
        
        # Start processing
        if folder_name:
            # Find specific folder
            found = False
            def find_folder(folder, target_name):
                nonlocal found
                if hasattr(folder, 'name') and target_name.lower() in folder.name.lower():
                    process_folder(folder)
                    found = True
                    return True
                try:
                    for subfolder in folder.sub_folders:
                        if find_folder(subfolder, target_name):
                            return True
                except:
                    pass
                return False
            
            find_folder(root_folder, folder_name)
            if not found:
                print(f"Warning: Folder '{folder_name}' not found. Processing all folders.")
                process_folder(root_folder)
        else:
            process_folder(root_folder)
    
    finally:
        pst_file.close()
    
    print(f"\nConversion complete! Files saved to: {output_dir}")


def convert_message_to_mime(message, output_dir, attachments_dir, message_number):
    """Convert a single PST message to MIME format."""
    try:
        # Create MIME message
        msg = email.mime.multipart.MIMEMultipart('mixed')
        
        # Extract message properties
        subject = ""
        sender = ""
        recipients = []
        date = None
        body_text = ""
        body_html = ""
        
        try:
            subject = message.subject if hasattr(message, 'subject') and message.subject else "No Subject"
        except:
            subject = "No Subject"
        
        try:
            sender = format_email_address(message.sender_name) if hasattr(message, 'sender_name') else ""
            if not sender and hasattr(message, 'sender_email_address'):
                sender = message.sender_email_address
        except:
            sender = "unknown@unknown.com"
        
        try:
            # Get recipients
            if hasattr(message, 'display_to'):
                recipients.extend([r.strip() for r in message.display_to.split(',') if r.strip()])
            if hasattr(message, 'display_cc'):
                recipients.extend([r.strip() for r in message.display_cc.split(',') if r.strip()])
            if hasattr(message, 'display_bcc'):
                recipients.extend([r.strip() for r in message.display_bcc.split(',') if r.strip()])
        except:
            pass
        
        try:
            if hasattr(message, 'client_submit_time'):
                date = message.client_submit_time
            elif hasattr(message, 'delivery_time'):
                date = message.delivery_time
        except:
            date = datetime.now()
        
        # Extract body
        try:
            if hasattr(message, 'plain_text_body'):
                body_text = message.plain_text_body or ""
        except:
            pass
        
        try:
            if hasattr(message, 'html_body'):
                body_html = message.html_body or ""
        except:
            pass
        
        # Set headers
        msg['Subject'] = subject
        msg['From'] = sender
        if recipients:
            msg['To'] = ', '.join(recipients[:10])  # Limit to avoid header issues
        
        if date:
            if isinstance(date, datetime):
                msg['Date'] = email.utils.formatdate(date.timestamp())
            else:
                try:
                    msg['Date'] = email.utils.formatdate(date)
                except:
                    msg['Date'] = email.utils.formatdate()
        else:
            msg['Date'] = email.utils.formatdate()
        
        msg['Message-ID'] = email.utils.make_msgid()
        
        # Add body
        if body_html:
            # Create multipart/alternative for HTML emails
            alt_msg = email.mime.multipart.MIMEMultipart('alternative')
            
            if body_text:
                text_part = email.mime.text.MIMEText(body_text, 'plain', 'utf-8')
                alt_msg.attach(text_part)
            
            html_part = email.mime.text.MIMEText(body_html, 'html', 'utf-8')
            alt_msg.attach(html_part)
            msg.attach(alt_msg)
        elif body_text:
            text_part = email.mime.text.MIMEText(body_text, 'plain', 'utf-8')
            msg.attach(text_part)
        else:
            # Empty body
            text_part = email.mime.text.MIMEText("", 'plain', 'utf-8')
            msg.attach(text_part)
        
        # Handle attachments
        try:
            if hasattr(message, 'attachments'):
                for attachment in message.attachments:
                    try:
                        attachment_name = ""
                        if hasattr(attachment, 'name'):
                            attachment_name = attachment.name
                        elif hasattr(attachment, 'display_name'):
                            attachment_name = attachment.display_name
                        
                        if not attachment_name:
                            attachment_name = f"attachment_{message_number}"
                        
                        # Get attachment data
                        attachment_data = None
                        if hasattr(attachment, 'read_buffer'):
                            attachment_data = attachment.read_buffer()
                        elif hasattr(attachment, 'data'):
                            attachment_data = attachment.data
                        
                        if attachment_data:
                            # Determine MIME type
                            mime_type, _ = mimetypes.guess_type(attachment_name)
                            if not mime_type:
                                mime_type = 'application/octet-stream'
                            
                            # Create attachment part
                            main_type, sub_type = mime_type.split('/', 1)
                            attachment_part = email.mime.base.MIMEBase(main_type, sub_type)
                            attachment_part.set_payload(attachment_data)
                            email.encoders.encode_base64(attachment_part)
                            attachment_part.add_header(
                                'Content-Disposition',
                                f'attachment; filename="{attachment_name}"'
                            )
                            msg.attach(attachment_part)
                            
                            print(f"  - Attached: {attachment_name}")
                    except Exception as e:
                        print(f"  - Warning: Could not process attachment: {e}", file=sys.stderr)
                        continue
        except Exception as e:
            # No attachments or error accessing them
            pass
        
        # Save to file
        safe_subject = sanitize_filename(subject)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{message_number:05d}_{timestamp}_{safe_subject[:50]}.eml"
        filepath = output_dir / filename
        
        # Write MIME message
        with open(filepath, 'wb') as f:
            f.write(msg.as_bytes())
        
        print(f"  ✓ Saved: {filename}")
        
    except Exception as e:
        print(f"Error converting message {message_number}: {e}", file=sys.stderr)
        raise


def main():
    parser = argparse.ArgumentParser(
        description='Convert PST files to MIME format (.eml) for cPanel IMAP import'
    )
    parser.add_argument('pst_file', help='Path to the .pst file')
    parser.add_argument('-o', '--output', default='./eml_output',
                       help='Output directory for .eml files (default: ./eml_output)')
    parser.add_argument('-f', '--folder', default=None,
                       help='Specific folder to extract (optional, extracts all if not specified)')
    
    args = parser.parse_args()
    
    try:
        convert_pst_to_mime(args.pst_file, args.output, args.folder)
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


if __name__ == '__main__':
    main()
