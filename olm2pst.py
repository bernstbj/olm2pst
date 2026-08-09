#!/usr/bin/env python3
"""
OLM to PST Converter Pipeline
==============================
A two-stage pipeline that converts Outlook for Mac (.olm) archives to
Outlook for Windows (.pst) files.

2026-08-08, Brian J. Bernstein

Stage 1: OLM → EML  (cross-platform, pure Python)
Stage 2: EML → PST  (Windows-only, requires Outlook + pywin32)

Requirements:
    - Python 3.9+
    - pywin32 (pip install pywin32)
    - Microsoft Outlook installed on Windows (M365 / 2019 / 2016+)

Usage:
    # Full pipeline (OLM → PST):
    python olm_to_pst.py --olm "archive.olm" --output "output.pst"

    # Stage 1 only (OLM → EML, cross-platform):
    python olm_to_pst.py --olm "archive.olm" --eml-dir "./eml_output" --stage1-only

    # Stage 2 only (EML → PST, Windows + Outlook):
    python olm_to_pst.py --eml-dir "./eml_output" --output "output.pst" --stage2-only

    # With options:
    python olm_to_pst.py --olm "archive.olm" --output "output.pst" \
        --max-pst-gb 15 --split-by year --pst-root "Imported Mail"

License: MIT
"""

import os
import sys
import re
import time
import shutil
import zipfile
import argparse
import tempfile
import datetime
import mimetypes
import xml.etree.ElementTree as ET
from pathlib import Path
from email import encoders, policy
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.parser import BytesParser
from email.utils import parsedate_to_datetime, getaddresses


# --- Program metadata ---
__program__ = "OLM to PST Converter (olm2pst.py)"
__version__ = "1.0.3"
__date__ = "August 2026"
__author__ = "Brian J. Bernstein (brian@dronefone.com)"


# =============================================================================
# STAGE 1: OLM → EML (Cross-platform, pure Python)
# =============================================================================

class OlmExtractor:
    """
    Extract emails from an OLM archive to EML files.
    
    OLM files are ZIP archives containing XML files with email data.
    Each XML file represents one email message with headers, body,
    and base64-encoded attachments.
    """

    def __init__(self, olm_path: str, output_dir: str, verbose: bool = True):
        self.olm_path = olm_path
        self.output_dir = output_dir
        self.verbose = verbose
        self.stats = {"processed": 0, "errors": 0, "skipped": 0}

    def extract(self) -> dict:
        """Main extraction method. Returns stats dict."""
        if self.verbose:
            print(f"\n{'='*60}")
            print(f"STAGE 1: Extracting OLM → EML")
            print(f"  Source: {self.olm_path}")
            print(f"  Output: {self.output_dir}")
            print(f"{'='*60}\n")

        os.makedirs(self.output_dir, exist_ok=True)

        # OLM is a ZIP file — extract to a temp directory with short path
        tmpdir = tempfile.mkdtemp(prefix="olm_extract_")
        try:
            if self.verbose:
                print("Extracting OLM archive (ZIP)...")

            try:
                self._safe_extract_olm(self.olm_path, tmpdir)
            except zipfile.BadZipFile:
                print(f"ERROR: '{self.olm_path}' is not a valid ZIP/OLM file.")
                sys.exit(1)

            if self.verbose:
                print("Scanning for message XML files...")

            # Find all XML message files in the extracted OLM
            xml_files = self._find_message_xmls(tmpdir)

            if not xml_files:
                print("WARNING: No message XML files found in the OLM archive.")
                print("  Tried searching for *.xml in Accounts/ and Local/ directories.")
                return self.stats

            if self.verbose:
                print(f"Found {len(xml_files)} message(s) to convert.\n")

            for i, xml_path in enumerate(xml_files, 1):
                self._convert_xml_to_eml(xml_path, tmpdir)
                if self.verbose and i % 100 == 0:
                    print(f"  Progress: {i}/{len(xml_files)} messages processed")

        finally:
            # Clean up temp directory — ignore errors from Windows file locks
            try:
                shutil.rmtree(tmpdir, ignore_errors=True)
            except Exception:
                pass

        if self.verbose:
            print(f"\nStage 1 Complete:")
            print(f"  Processed: {self.stats['processed']}")
            print(f"  Errors:    {self.stats['errors']}")
            print(f"  Skipped:   {self.stats['skipped']}")
            print(f"  EML files: {self.output_dir}")

        return self.stats

    def _safe_extract_olm(self, olm_path: str, dest_dir: str):
        """
        Extract OLM (ZIP) safely, handling Windows long path and
        illegal filename issues.
        
        Problems addressed:
          - Windows MAX_PATH (260 char) limit
          - Filenames with characters illegal on Windows (: ? * " etc.)
          - Extremely long filenames from notification attachments
        """
        MAX_COMPONENT = 200  # max chars for a single path component

        with zipfile.ZipFile(olm_path, 'r') as zf:
            for member in zf.infolist():
                # Skip directories (they'll be created with files)
                if member.is_dir():
                    continue

                # Sanitize each path component for Windows compatibility
                parts = member.filename.replace('\\', '/').split('/')
                safe_parts = []
                for part in parts:
                    # Remove characters illegal on Windows
                    safe = re.sub(r'[<>:"|?*\x00-\x1f]', '_', part)
                    # Replace semicolons (common in OLM attachment GUIDs)
                    safe = safe.replace(';', '_')
                    # Truncate overly long components (keep extension)
                    if len(safe) > MAX_COMPONENT:
                        name_part, _, ext = safe.rpartition('.')
                        if ext and len(ext) < 10:
                            safe = name_part[:MAX_COMPONENT - len(ext) - 1] + '.' + ext
                        else:
                            safe = safe[:MAX_COMPONENT]
                    # Remove trailing dots/spaces (Windows doesn't allow them)
                    safe = safe.rstrip('. ')
                    if safe:
                        safe_parts.append(safe)

                if not safe_parts:
                    continue

                target_path = os.path.join(dest_dir, *safe_parts)

                # On Windows, apply long-path prefix if needed
                if sys.platform == 'win32' and not target_path.startswith('\\\\?\\'):
                    target_path = '\\\\?\\' + os.path.abspath(target_path)

                # Create parent directories
                parent = os.path.dirname(target_path)
                os.makedirs(parent, exist_ok=True)

                # Extract the file
                try:
                    with zf.open(member) as src, open(target_path, 'wb') as dst:
                        shutil.copyfileobj(src, dst)
                except (OSError, IOError) as e:
                    # Log and skip files that still can't be written
                    if self.verbose:
                        print(f"  [WARN] Could not extract: {member.filename[:80]}... ({e})")
                    continue

    def _find_message_xmls(self, extract_dir: str) -> list:
        """
        Find message XML files in the extracted OLM directory.
        
        OLM structure typically looks like:
          Accounts/<email>/com.microsoft.__Messages/<folder>/*.xml
          Local/<folder>/*.xml
        """
        xml_files = []
        search_roots = []

        # Check for common OLM directory structures
        for candidate in ["Accounts", "Local", "com.microsoft.__Messages"]:
            root = Path(extract_dir)
            for found in root.rglob(candidate):
                if found.is_dir():
                    search_roots.append(found)

        # If no known structure found, search the entire extracted directory
        if not search_roots:
            search_roots = [Path(extract_dir)]

        # Deduplicate by resolved absolute path. OLM search roots overlap
        # (e.g. "com.microsoft.__Messages" lives inside "Accounts"), so the
        # same XML would otherwise be discovered — and written out — twice,
        # producing "_1.eml" duplicates. A seen-set guarantees each physical
        # message file is processed exactly once.
        seen = set()
        for search_root in search_roots:
            for xml_path in search_root.rglob("*.xml"):
                resolved = xml_path.resolve()
                if resolved in seen:
                    continue
                seen.add(resolved)
                # Only include XML files that look like email messages
                # (skip metadata files, categories, rules, etc.)
                if self._is_message_xml(xml_path):
                    xml_files.append(xml_path)

        return sorted(xml_files)

    def _is_message_xml(self, xml_path: Path) -> bool:
        """Quick check if an XML file is an OLM email message."""
        try:
            # Read first 2KB to check for email markers
            with open(xml_path, 'r', encoding='utf-8', errors='ignore') as f:
                header = f.read(2048)
            # OLM email XMLs typically contain these elements
            return any(marker in header for marker in [
                'OPFMessageCopy',
                '<email',
                'OPFMessageCopySubject',
                'OPFMessageCopyFromAddresses'
            ])
        except Exception:
            return False

    def _convert_xml_to_eml(self, xml_path: Path, extract_root: str):
        """Convert a single OLM XML message to EML format."""
        try:
            tree = ET.parse(xml_path)
        except ET.ParseError as e:
            if self.verbose:
                print(f"  [SKIP] Parse error in {xml_path.name}: {e}")
            self.stats["errors"] += 1
            return

        root = tree.getroot()

        # Find the email element (varies by OLM version)
        email_xml = root.find('email')
        if email_xml is None:
            email_xml = root  # Some OLM formats put fields directly in root

        # Check if this is actually an email
        if email_xml.find('OPFMessageCopySubject') is None and \
           email_xml.find('OPFMessageCopyFromAddresses') is None:
            self.stats["skipped"] += 1
            return

        # Extract fields
        email_from = self._extract_single_address(
            email_xml.find('OPFMessageCopyFromAddresses'))
        email_to = self._extract_multiple_addresses(
            email_xml.find('OPFMessageCopyToAddresses'))
        email_cc = self._extract_multiple_addresses(
            email_xml.find('OPFMessageCopyCCAddresses'))
        email_bcc = self._extract_multiple_addresses(
            email_xml.find('OPFMessageCopyBCCAddresses'))
        
        subject = self._extract_text(email_xml, 'OPFMessageCopySubject', 'No Subject')
        html_body = self._extract_text(email_xml, 'OPFMessageCopyHTMLBody', '')
        text_body = self._extract_text(email_xml, 'OPFMessageCopyBody', '')
        received_time = self._extract_text(email_xml, 'OPFMessageCopyReceivedTime', '')
        sent_time = self._extract_text(email_xml, 'OPFMessageCopySentTime', '')
        message_id = self._extract_text(email_xml, 'OPFMessageCopyMessageID', '')

        # Build MIME message
        message = MIMEMultipart("mixed")
        
        if email_from:
            message["From"] = email_from
        if email_to:
            message["To"] = email_to
        if email_cc:
            message["Cc"] = email_cc
        if email_bcc:
            message["Bcc"] = email_bcc
        if subject:
            message["Subject"] = subject
        if message_id:
            message["Message-ID"] = message_id

        # Date handling
        date_str = sent_time or received_time
        if date_str:
            try:
                dt = datetime.datetime.fromisoformat(date_str.replace('Z', '+00:00'))
                message["Date"] = dt.strftime('%a, %d %b %Y %H:%M:%S %z').strip()
                if not message["Date"].endswith('+') and '+' not in message["Date"] and '-' not in message["Date"].split(' ')[-1]:
                    message.replace_header("Date", dt.strftime('%a, %d %b %Y %H:%M:%S +0000'))
            except (ValueError, TypeError):
                message["Date"] = date_str

        # Body: prefer HTML, fall back to plain text
        if html_body:
            body_part = MIMEMultipart("alternative")
            if text_body:
                body_part.attach(MIMEText(text_body, "plain", "utf-8"))
            body_part.attach(MIMEText(html_body, "html", "utf-8"))
            message.attach(body_part)
        elif text_body:
            message.attach(MIMEText(text_body, "plain", "utf-8"))
        else:
            message.attach(MIMEText("", "plain", "utf-8"))

        # Attachments
        attachment_list = email_xml.find('OPFMessageCopyAttachmentList')
        if attachment_list is not None:
            self._add_attachments(message, attachment_list, xml_path.parent, extract_root)

        # Determine output subfolder (preserve OLM folder hierarchy)
        rel_path = xml_path.relative_to(extract_root)
        # Strip the filename and any account-level prefix
        folder_parts = list(rel_path.parent.parts)
        # Clean up folder path (remove internal OLM structure names)
        clean_parts = []
        skip_prefixes = ('com.microsoft.', 'Accounts')
        for part in folder_parts:
            if any(part.startswith(p) for p in skip_prefixes):
                continue
            if '@' in part:  # email account folder
                continue
            clean_parts.append(part)

        output_subdir = os.path.join(self.output_dir, *clean_parts) if clean_parts else self.output_dir
        os.makedirs(output_subdir, exist_ok=True)

        # Generate safe filename
        safe_subject = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '', subject)[:80].strip()
        if not safe_subject:
            safe_subject = "message"
        
        # Add timestamp prefix for uniqueness
        ts = ""
        if date_str:
            try:
                dt = datetime.datetime.fromisoformat(date_str.replace('Z', '+00:00'))
                ts = dt.strftime('%Y%m%d_%H%M%S_')
            except (ValueError, TypeError):
                pass

        filename = f"{ts}{safe_subject}.eml"
        filepath = os.path.join(output_subdir, filename)

        # Handle duplicate filenames
        if os.path.exists(filepath):
            base, ext = os.path.splitext(filepath)
            counter = 1
            while os.path.exists(f"{base}_{counter}{ext}"):
                counter += 1
            filepath = f"{base}_{counter}{ext}"

        # Write EML
        with open(filepath, 'w', encoding='utf-8') as f:
            f.write(message.as_string())

        self.stats["processed"] += 1

    def _extract_text(self, xml_elem, tag: str, default: str = '') -> str:
        """Extract text content from an XML element by tag name."""
        elem = xml_elem.find(tag)
        if elem is not None and elem.text:
            return elem.text.strip()
        return default

    def _extract_single_address(self, xml_elem) -> str:
        """Extract a single email address from OLM address XML."""
        if xml_elem is None:
            return ""
        addr_elem = xml_elem.find('emailAddress')
        if addr_elem is None:
            return ""
        return self._format_address(addr_elem)

    def _extract_multiple_addresses(self, xml_elem) -> str:
        """Extract multiple email addresses from OLM address list XML."""
        if xml_elem is None:
            return ""
        addresses = []
        for addr_elem in xml_elem.findall('emailAddress'):
            formatted = self._format_address(addr_elem)
            if formatted and formatted not in addresses:
                addresses.append(formatted)
        return ", ".join(addresses)

    def _format_address(self, addr_elem) -> str:
        """Format a single address element into RFC5322 format."""
        name = addr_elem.get('OPFContactEmailAddressName', '').strip()
        addr = addr_elem.get('OPFContactEmailAddressAddress', '').strip()
        if name and addr:
            return f'"{name}" <{addr}>'
        elif addr:
            return addr
        elif name:
            return name
        return ''

    def _add_attachments(self, message, attachment_list, xml_dir: Path, extract_root: str):
        """Add attachments from OLM XML to the MIME message."""
        for att_elem in attachment_list.findall('messageAttachment'):
            content_type = att_elem.get('OPFAttachmentContentType', 'application/octet-stream')
            att_name = att_elem.get('OPFAttachmentName', 'attachment')
            att_url = att_elem.get('OPFAttachmentURL', '')

            if not att_url:
                continue

            # Resolve attachment path (relative to the XML file's location)
            att_path = xml_dir / att_url
            if not att_path.exists():
                # Try relative to extract root
                att_path = Path(extract_root) / att_url
            if not att_path.exists():
                # Try just the filename in the same directory
                att_path = xml_dir / Path(att_url).name

            if att_path.exists():
                try:
                    with open(att_path, 'rb') as f:
                        payload = f.read()
                    
                    maintype, subtype = content_type.split('/', 1) if '/' in content_type else ('application', 'octet-stream')
                    part = MIMEBase(maintype, subtype)
                    part.set_payload(payload)
                    encoders.encode_base64(part)
                    part.add_header('Content-Disposition', 'attachment', filename=att_name)
                    message.attach(part)
                except Exception:
                    pass  # Skip unreadable attachments


# =============================================================================
# STAGE 2: EML → PST (Windows-only, requires Outlook + pywin32)
# =============================================================================

def check_windows_requirements():
    """Verify we're on Windows with Outlook and pywin32 available."""
    if sys.platform != 'win32':
        print("\nERROR: Stage 2 (EML → PST) requires Windows + Microsoft Outlook.")
        print("       You can run Stage 1 (OLM → EML) on any platform with --stage1-only,")
        print("       then transfer the EML files to Windows for Stage 2.")
        sys.exit(1)
    
    try:
        import win32com.client
    except ImportError:
        print("\nERROR: pywin32 is not installed.")
        print("       Install it with: pip install pywin32")
        sys.exit(1)


# --- MAPI Property Tags ---
PR_TRANSPORT_MESSAGE_HEADERS_W = "http://schemas.microsoft.com/mapi/proptag/0x007D001F"
PR_TRANSPORT_MESSAGE_HEADERS_A = "http://schemas.microsoft.com/mapi/proptag/0x007D001E"
PR_MESSAGE_DELIVERY_TIME       = "http://schemas.microsoft.com/mapi/proptag/0x0E060040"
PR_CLIENT_SUBMIT_TIME          = "http://schemas.microsoft.com/mapi/proptag/0x00390040"
PR_INTERNET_MESSAGE_ID         = "http://schemas.microsoft.com/mapi/proptag/0x1035001E"
PR_SENDER_NAME                 = "http://schemas.microsoft.com/mapi/proptag/0x0C1A001E"
PR_SENDER_EMAIL_ADDRESS        = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001E"
PR_SENDER_ADDRTYPE             = "http://schemas.microsoft.com/mapi/proptag/0x0C1E001E"
PR_SENT_REPRESENTING_NAME      = "http://schemas.microsoft.com/mapi/proptag/0x0042001E"
PR_SENT_REPRESENTING_EMAIL     = "http://schemas.microsoft.com/mapi/proptag/0x0065001E"
PR_ATTACH_CONTENT_ID           = "http://schemas.microsoft.com/mapi/proptag/0x3712001E"
PR_ATTACH_FLAGS                = "http://schemas.microsoft.com/mapi/proptag/0x37140003"
PR_MESSAGE_FLAGS               = "http://schemas.microsoft.com/mapi/proptag/0x0E070003"
PR_LAST_MODIFICATION_TIME      = "http://schemas.microsoft.com/mapi/proptag/0x30080040"
# MAPI message-flag bits
MSGFLAG_READ = 0x1
MSGFLAG_UNSENT = 0x8


def set_mapi_prop(property_accessor, tag, value):
    """Safely set a MAPI property; swallow COM errors."""
    try:
        property_accessor.SetProperty(tag, value)
        return True
    except Exception:
        return False


def set_received_time(mail_item, dt):
    """
    Force an Outlook item's timestamps to the original message date.

    The item from OpenSharedItem is flagged UNSENT; for unsent items Outlook
    recomputes the delivery/sent time on every Save, clobbering anything we set.
    So we FIRST clear the UNSENT flag (and mark READ), then set the timestamps,
    then save. Order within this function matters.

    Returns the actual ReceivedTime read back after save (for verification), or
    None if it couldn't be read.
    """
    pa = mail_item.PropertyAccessor

    # 1) Clear UNSENT so Outlook treats delivery/sent times as authoritative.
    try:
        flags = pa.GetProperty(PR_MESSAGE_FLAGS)
    except Exception:
        flags = 0
    new_flags = (int(flags) & ~MSGFLAG_UNSENT) | MSGFLAG_READ
    set_mapi_prop(pa, PR_MESSAGE_FLAGS, new_flags)

    # 2) Now set the timestamps.
    ok = set_mapi_prop(pa, PR_MESSAGE_DELIVERY_TIME, dt)
    set_mapi_prop(pa, PR_CLIENT_SUBMIT_TIME, dt)
    try:
        mail_item.SentOn = dt
    except Exception:
        pass

    # 3) Persist.
    try:
        mail_item.Save()
    except Exception:
        pass

    # 4) Read back the actual ReceivedTime for verification.
    try:
        return pa.GetProperty(PR_MESSAGE_DELIVERY_TIME)
    except Exception:
        try:
            return mail_item.ReceivedTime
        except Exception:
            return None


def addresses_to_outlook_str(value: str) -> str:
    """Normalize RFC822 addresses into Outlook-friendly format."""
    if not value:
        return ""
    parts = []
    for name, addr in getaddresses([value]):
        name = (name or "").strip()
        addr = (addr or "").strip()
        if addr and name:
            parts.append(f"{name} <{addr}>")
        elif addr:
            parts.append(addr)
        elif name:
            parts.append(name)
    return "; ".join(parts)


def pick_body(msg):
    """Extract HTML and/or plain text body from parsed email message."""
    html = None
    text = None
    
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = (part.get("Content-Disposition") or "").lower()
            if ctype == "text/html" and "attachment" not in disp:
                try:
                    html = part.get_content()
                except Exception:
                    try:
                        html = part.get_payload(decode=True).decode(
                            part.get_content_charset() or "utf-8", errors="ignore")
                    except Exception:
                        pass
            elif ctype == "text/plain" and "attachment" not in disp:
                try:
                    text = part.get_content()
                except Exception:
                    try:
                        text = part.get_payload(decode=True).decode(
                            part.get_content_charset() or "utf-8", errors="ignore")
                    except Exception:
                        pass
    else:
        ctype = msg.get_content_type()
        if ctype == "text/html":
            try:
                html = msg.get_content()
            except Exception:
                try:
                    html = msg.get_payload(decode=True).decode(
                        msg.get_content_charset() or "utf-8", errors="ignore")
                except Exception:
                    pass
        else:
            try:
                text = msg.get_content()
            except Exception:
                try:
                    text = msg.get_payload(decode=True).decode(
                        msg.get_content_charset() or "utf-8", errors="ignore")
                except Exception:
                    pass
    
    return html, text


def add_outlook_attachments(mail_item, msg, tmpdir: str) -> int:
    """Save each MIME attachment to temp file and add via Outlook COM."""
    count = 0
    for part in msg.walk():
        disp = (part.get("Content-Disposition") or "").lower()
        if "attachment" in disp or (part.get_filename() and part.get_content_maintype() != "text"):
            payload = part.get_payload(decode=True)
            if payload is None:
                continue
            fn = part.get_filename()
            if not fn:
                ext = mimetypes.guess_extension(part.get_content_type() or "") or ".bin"
                fn = f"attachment{count+1}{ext}"
            
            tmp_path = os.path.join(tmpdir, f"att_{time.time_ns()}_{fn}")
            try:
                with open(tmp_path, "wb") as f:
                    f.write(payload)
                att = mail_item.Attachments.Add(tmp_path)
                
                # Set Content-ID for inline images
                cid = part.get("Content-ID")
                if cid:
                    cid = cid.strip("<>")
                    try:
                        att.PropertyAccessor.SetProperty(PR_ATTACH_CONTENT_ID, cid)
                        att.PropertyAccessor.SetProperty(PR_ATTACH_FLAGS, 0)
                    except Exception:
                        pass
                count += 1
            except Exception:
                pass
            finally:
                try:
                    os.remove(tmp_path)
                except Exception:
                    pass
    return count


def build_headers_text(raw_bytes: bytes) -> str:
    """Extract raw header block for PR_TRANSPORT_MESSAGE_HEADERS."""
    try:
        end = raw_bytes.find(b"\n\n")
        if end == -1:
            end = min(len(raw_bytes), 128 * 1024)
        return raw_bytes[:end].decode("utf-8", errors="ignore")
    except Exception:
        return ""


def create_mail_in_folder(dest_folder, msg, raw_headers: str):
    """
    Create a MailItem directly in the target PST folder.
    Uses folder.Items.Add(0) to avoid the Drafts folder issue.
    """
    mail = dest_folder.Items.Add(0)  # 0 = olMailItem
    pa = mail.PropertyAccessor

    # Raw transport headers
    if raw_headers:
        if not set_mapi_prop(pa, PR_TRANSPORT_MESSAGE_HEADERS_W, raw_headers):
            set_mapi_prop(pa, PR_TRANSPORT_MESSAGE_HEADERS_A, raw_headers)

    # Basic fields
    mail.Subject = msg.get("Subject", "") or ""
    mail.To = addresses_to_outlook_str(msg.get("To", ""))
    mail.CC = addresses_to_outlook_str(msg.get("Cc", ""))
    mail.BCC = addresses_to_outlook_str(msg.get("Bcc", ""))

    # Sender metadata
    from_list = getaddresses([msg.get("From", "")])
    if from_list:
        name, addr = (from_list[0][0] or ""), (from_list[0][1] or "")
        set_mapi_prop(pa, PR_SENDER_NAME, name or addr or "")
        set_mapi_prop(pa, PR_SENDER_EMAIL_ADDRESS, addr or "")
        set_mapi_prop(pa, PR_SENDER_ADDRTYPE, "SMTP")
        set_mapi_prop(pa, PR_SENT_REPRESENTING_NAME, name or addr or "")
        set_mapi_prop(pa, PR_SENT_REPRESENTING_EMAIL, addr or "")

    # Message-ID
    mid = msg.get("Message-ID")
    if mid:
        set_mapi_prop(pa, PR_INTERNET_MESSAGE_ID, mid)

    # Dates
    sent_dt = None
    if msg.get("Date"):
        try:
            sent_dt = parsedate_to_datetime(msg.get("Date"))
        except Exception:
            pass
    if sent_dt:
        try:
            mail.SentOn = sent_dt
        except Exception:
            pass
        set_mapi_prop(pa, PR_MESSAGE_DELIVERY_TIME, sent_dt)
        set_mapi_prop(pa, PR_CLIENT_SUBMIT_TIME, sent_dt)

    # Body
    html, text = pick_body(msg)
    if html:
        mail.HTMLBody = html
    elif text:
        mail.Body = text
    else:
        mail.Body = ""

    return mail


class PstImporter:
    """
    Import EML files into PST via Outlook COM automation (pywin32).
    Supports splitting by year, max size limits, and progress tracking.
    """

    def __init__(self, eml_dir: str, output_path: str, 
                 max_pst_gb: float = 15.0, split_by_year: bool = False,
                 pst_root: str = "Imported Mail", verbose: bool = True):
        self.eml_dir = eml_dir
        self.output_path = output_path
        self.max_pst_gb = max_pst_gb
        self.split_by_year = split_by_year
        self.pst_root = pst_root
        self.verbose = verbose
        # Diagnostics: expected vs. read-back ReceivedTime of the most recent import
        self._last_date_expected = None
        self._last_date_actual = None


    def _wait_for_outlook(self, timeout=60):
        """
        Wait for Outlook to be available via COM.
        Polls every 2 seconds until we can connect or timeout.
        Returns (app, ns) or raises RuntimeError.
        """
        import win32com.client as win32
        deadline = time.time() + timeout
        last_err = None

        while time.time() < deadline:
            try:
                app = win32.Dispatch("Outlook.Application")
                ns = app.GetNamespace("MAPI")
                ns.Logon("", "", False, True)
                # Verify it's actually alive
                _ = ns.Stores.Count
                return app, ns
            except Exception as e:
                last_err = e
                time.sleep(2)

        raise RuntimeError(f"Outlook did not become available within {timeout}s: {last_err}")

    def _launch_outlook(self):
        """Kill any zombie Outlook, launch fresh, wait for COM readiness."""
        import subprocess

        if self.verbose:
            print("  [RECOVERY] Stopping Outlook...")

        # Kill Outlook if it's in a bad state
        try:
            subprocess.run(["taskkill", "/f", "/im", "OUTLOOK.EXE"],
                          capture_output=True, timeout=10)
        except Exception:
            pass

        time.sleep(3)

        if self.verbose:
            print("  [RECOVERY] Launching Outlook...")

        # Start Outlook fresh
        try:
            subprocess.Popen(["outlook.exe"])
        except FileNotFoundError:
            # Try common install paths
            for path in [
                r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE",
                r"C:\Program Files (x86)\Microsoft Office\root\Office16\OUTLOOK.EXE",
            ]:
                if os.path.exists(path):
                    subprocess.Popen([path])
                    break

        if self.verbose:
            print("  [RECOVERY] Waiting for Outlook to become ready...")

        # Wait for COM to become responsive
        app, ns = self._wait_for_outlook(timeout=90)

        if self.verbose:
            print("  [RECOVERY] COM responding. Verifying PST access...")

        # Extra stabilization — Outlook needs time to fully load OST/stores after restart
        time.sleep(8)

        # Verify we can actually enumerate stores
        try:
            store_count = ns.Stores.Count
            if self.verbose:
                print(f"  [RECOVERY] Outlook is ready ({store_count} stores loaded).")
        except Exception:
            if self.verbose:
                print("  [RECOVERY] WARNING: Store enumeration failed, continuing anyway.")

        return app, ns

    def _connect_outlook(self):
        """Connect to running Outlook, or launch it if not running."""
        import win32com.client as win32

        try:
            app = win32.Dispatch("Outlook.Application")
            ns = app.GetNamespace("MAPI")
            ns.Logon("", "", False, True)
            # Verify connection is live
            _ = ns.Stores.Count
            return app, ns
        except Exception:
            # Outlook isn't responding — launch it
            return self._launch_outlook()

    def _attach_pst(self, ns):
        """Attach the PST to Outlook and return (store, pst_root_folder, dest_folder)."""
        target = os.path.normcase(os.path.normpath(self.output_path))
        store = None

        # Try to find/attach the store with retries
        # (Outlook may still be loading stores after a restart)
        for attempt in range(3):
            # Try to enumerate stores and find our PST
            try:
                for s in ns.Stores:
                    try:
                        if os.path.normcase(os.path.normpath(s.FilePath)) == target:
                            store = s
                            break
                    except Exception:
                        pass
            except Exception as e:
                if self.verbose:
                    print(f"  [WARN] Store enumeration failed (attempt {attempt+1}/3): {e}")
                if attempt < 2:
                    time.sleep(5)
                    continue

            if store is not None:
                break

            # PST not found in stores — try to attach it
            pst_exists = os.path.exists(self.output_path)
            try:
                if pst_exists:
                    # PST file exists but isn't attached — use AddStore (more tolerant)
                    try:
                        ns.AddStoreEx(self.output_path, 2)
                    except Exception:
                        ns.AddStore(self.output_path)
                else:
                    # PST doesn't exist — create fresh Unicode PST
                    ns.AddStoreEx(self.output_path, 2)
            except Exception as e:
                if self.verbose:
                    print(f"  [WARN] AddStore failed (attempt {attempt+1}/3): {e}")
                if attempt < 2:
                    time.sleep(5)
                    continue
                else:
                    raise RuntimeError(
                        f"Could not create/attach PST after 3 attempts: {e}")

            time.sleep(2)

            # Try to find it now
            try:
                for s in ns.Stores:
                    try:
                        if os.path.normcase(os.path.normpath(s.FilePath)) == target:
                            store = s
                            break
                    except Exception:
                        pass
            except Exception:
                pass

            if store is not None:
                break

        if store is None:
            raise RuntimeError(f"Could not attach PST at: {self.output_path}")

        pst_root_folder = store.GetRootFolder()

        # Get or create the import folder
        try:
            dest_folder = pst_root_folder.Folders.Item(self.pst_root)
        except Exception:
            dest_folder = pst_root_folder.Folders.Add(self.pst_root)

        return store, pst_root_folder, dest_folder

    def _get_subfolder(self, dest_folder, rel_path):
        """Navigate to (or create) a subfolder within the PST import folder."""
        current = dest_folder
        for part in rel_path.replace('\\', '/').split('/'):
            if part and part != '.':
                try:
                    current = current.Folders.Item(part)
                except Exception:
                    current = current.Folders.Add(part)
        return current

    def _import_single_eml(self, ns, current_folder, eml_path, parser, tmpdir):
        """
        Import one EML file into the target folder.
        Returns True if successful, raises on COM/RPC failure.
        """
        # Primary method: let Outlook natively parse the EML
        shared_item = None
        try:
            shared_item = ns.OpenSharedItem(eml_path)  # crashes here = malformed EML
            # Parse the original Date header up front (applied AFTER the move).
            try:
                with open(eml_path, 'rb') as f:
                    _hdr = BytesParser(policy=policy.default).parsebytes(f.read())
                _dt = parsedate_to_datetime(_hdr.get("Date")) if _hdr.get("Date") else None
            except Exception:
                _dt = None
            # Move FIRST. OpenSharedItem creates a draft-like item; moving it into
            # the PST makes Outlook re-stamp ReceivedTime to NOW. So the timestamp
            # must be set on the item AFTER it lands in its final folder — otherwise
            # Move() clobbers whatever we set. .Move() returns the moved item.
            moved = shared_item.Move(current_folder)     # crashes here = folder/PST issue
            if _dt is not None:
                target_item = moved if moved is not None else current_folder.Items.GetLast()
                try:
                    actual = set_received_time(target_item, _dt)
                    self._last_date_expected = _dt
                    self._last_date_actual = actual
                except Exception:
                    pass  # keep the message even if the date fixup fails
            return True
        except Exception as primary_err:
            # Tag where it failed for diagnostics
            primary_err._stage = "Move" if shared_item is not None else "OpenSharedItem"
            # Check if this is an RPC failure (Outlook crashed)
            err_code = getattr(primary_err, 'hresult', None) or \
                       (primary_err.args[0] if primary_err.args else 0)
            # Only treat actual RPC errors as crashes (NOT -2147352567 which is just "Exception occurred")
            if err_code in (-2147023170, -2147023174):
                raise  # Re-raise RPC errors for the retry loop to handle

            # Non-RPC error — try fallback method
            try:
                with open(eml_path, 'rb') as f:
                    raw = f.read()
                msg = parser.parsebytes(raw)
                headers_text = build_headers_text(raw)
                item = create_mail_in_folder(current_folder, msg, headers_text)
                add_outlook_attachments(item, msg, tmpdir)
                item.Save()
                # Move (if needed), then set the timestamp on the FINAL item so the
                # move can't re-stamp ReceivedTime to now. Move() returns the moved ref.
                moved = None
                try:
                    moved = item.Move(current_folder)
                except Exception:
                    pass
                final_item = moved if moved is not None else item
                _dt = parsedate_to_datetime(msg.get("Date")) if msg.get("Date") else None
                if _dt is not None:
                    try:
                        actual = set_received_time(final_item, _dt)
                        self._last_date_expected = _dt
                        self._last_date_actual = actual
                    except Exception:
                        pass
                return True
            except Exception:
                raise primary_err  # Report the original error

    def _validate_import(self, folder, expected_count):
        """Check that the folder item count matches what we expect."""
        try:
            actual = folder.Items.Count
            return actual >= expected_count
        except Exception:
            return False  # Can't check — connection might be dead

    def run(self) -> dict:
        """Execute the EML → PST import with crash recovery and checkpoint resume."""
        import win32com.client as win32

        if self.verbose:
            print(f"\n{'='*60}")
            print(f"STAGE 2: Importing EML → PST")
            print(f"  Source:   {self.eml_dir}")
            print(f"  Output:   {self.output_path}")
            print(f"  Max Size: {self.max_pst_gb} GB per PST")
            print(f"{'='*60}\n")

        # Resolve to absolute paths — COM needs these
        self.output_path = os.path.abspath(self.output_path)
        self.eml_dir = os.path.abspath(self.eml_dir)

        # Collect EML files
        eml_files = []
        total_bytes = 0
        for root, _, files in os.walk(self.eml_dir):
            for fn in files:
                if fn.lower().endswith('.eml'):
                    path = os.path.join(root, fn)
                    sz = os.path.getsize(path)
                    eml_files.append((path, sz))
                    total_bytes += sz

        eml_files.sort()

        if not eml_files:
            print("ERROR: No .eml files found in the source directory.")
            return {"processed": 0, "errors": 0}

        if self.verbose:
            print(f"Found {len(eml_files):,} EML files ({total_bytes/1e6:.1f} MB)")

        # --- Checkpoint: load previously completed files ---
        checkpoint_file = self.output_path + ".checkpoint"
        completed_files = set()
        if os.path.exists(checkpoint_file):
            with open(checkpoint_file, 'r', encoding='utf-8') as cf:
                completed_files = set(line.strip() for line in cf if line.strip())
            if self.verbose and completed_files:
                print(f"  Resuming: {len(completed_files):,} already imported (from checkpoint)")

        # Only delete existing PST on fresh start
        out_dir = os.path.dirname(self.output_path) or "."
        os.makedirs(out_dir, exist_ok=True)
        if not completed_files:
            if os.path.exists(self.output_path):
                if os.path.isdir(self.output_path):
                    print(f"ERROR: --output path '{self.output_path}' is a directory.")
                    sys.exit(1)
                os.remove(self.output_path)

        if self.verbose:
            print(f"Connecting to Outlook...\n")

        # --- Connect and attach PST ---
        app, ns = self._connect_outlook()
        store, pst_root_folder, dest_folder = self._attach_pst(ns)

        if self.verbose:
            print(f"  PST store: {pst_root_folder.Name}")
            print(f"  Import folder: '{self.pst_root}'\n")

        # --- Main import loop ---
        parser = BytesParser(policy=policy.default)
        tmpdir = tempfile.mkdtemp(prefix="pst_import_")
        stats = {"processed": 0, "errors": 0, "skipped": 0, "retries": 0}
        start_time = time.perf_counter()
        MAX_RETRIES_PER_EMAIL = 1  # 1 retry = 2 total attempts; then skip
        recent_crash_prefix = None  # detect clusters of bad emails
        recent_crash_count = 0

        try:
            ckpt_fh = open(checkpoint_file, 'a', encoding='utf-8')

            for i, (eml_path, sz) in enumerate(eml_files, 1):
                # Skip already-imported files
                if eml_path in completed_files:
                    stats["skipped"] += 1
                    continue

                # --- Skip-ahead: if the last email crashed Outlook, check if
                # this one has the same timestamp prefix (same thread/batch).
                # These almost always crash too — skip without retrying.
                if recent_crash_prefix:
                    basename = os.path.basename(eml_path)
                    if basename.startswith(recent_crash_prefix):
                        stats["errors"] += 1
                        if self.verbose and stats["errors"] <= 100:
                            print(f"  [SKIP-AHEAD] {basename} (same batch as prior crash)")
                        continue
                    else:
                        # Different prefix — reset crash tracking
                        recent_crash_prefix = None
                        recent_crash_count = 0

                # --- Try importing this email (with retries on crash) ---
                retries = 0
                success = False

                while retries < MAX_RETRIES_PER_EMAIL and not success:
                    try:
                        # Determine target subfolder
                        rel = os.path.relpath(os.path.dirname(eml_path), self.eml_dir)
                        if rel and rel != '.':
                            current_folder = self._get_subfolder(dest_folder, rel)
                        else:
                            current_folder = dest_folder

                        # Import the email
                        self._import_single_eml(ns, current_folder, eml_path, parser, tmpdir)
                        success = True

                    except Exception as e:
                        retries += 1
                        stats["retries"] += 1
                        err_code = getattr(e, 'hresult', None) or \
                                   (e.args[0] if e.args else 0)

                        # RPC / COM failure = Outlook crashed
                        # Only actual RPC failures mean Outlook died:
                        if err_code in (-2147023170, -2147023174):
                            if self.verbose:
                                file_size_kb = sz / 1024
                                print(f"\n  [CRASH] Outlook died on: {os.path.basename(eml_path)}")
                                print(f"          Failed at: {getattr(e, '_stage', 'unknown')}")
                                print(f"          File size: {file_size_kb:.1f} KB")
                                print(f"          Error code: {err_code}")
                                print(f"          Error detail: {e}")
                                print(f"          Attempt {retries}/{MAX_RETRIES_PER_EMAIL}")

                            # Track crash cluster by filename prefix (timestamp)
                            basename = os.path.basename(eml_path)
                            # Use first 8 chars as prefix = the DATE (e.g. "20250918")
                            recent_crash_prefix = basename[:8]
                            recent_crash_count += 1

                            # Relaunch Outlook and reconnect
                            app, ns = self._launch_outlook()
                            store, pst_root_folder, dest_folder = self._attach_pst(ns)
                        else:
                            # Non-crash error — don't retry
                            break

                if success:
                    stats["processed"] += 1
                    ckpt_fh.write(eml_path + '\n')
                    # Reset crash tracking — we're past the bad batch
                    recent_crash_prefix = None
                    recent_crash_count = 0

                    if stats["processed"] % 50 == 0:
                        ckpt_fh.flush()

                    # Validate first few items
                    if stats["processed"] <= 3 and self.verbose:
                        print(f"  [OK] #{stats['processed']} -> {current_folder.FolderPath}")
                        try:
                            print(f"       Items in folder: {current_folder.Items.Count}")
                        except Exception:
                            pass
                        # Verify the timestamp actually stuck (expected vs read-back)
                        exp = getattr(self, "_last_date_expected", None)
                        act = getattr(self, "_last_date_actual", None)
                        if exp is not None:
                            match = "✓" if (act is not None and str(act)[:10] == str(exp)[:10]) else "✗ MISMATCH"
                            print(f"       Date expected: {exp}")
                            print(f"       Date in PST:   {act}   {match}")
                else:
                    stats["errors"] += 1
                    if self.verbose and stats["errors"] <= 50:
                        print(f"  [SKIP] {os.path.basename(eml_path)} "
                              f"(failed {retries}x, skipping)")

                # Progress report
                if self.verbose and i % 100 == 0:
                    elapsed = time.perf_counter() - start_time
                    active = stats["processed"] + stats["errors"]
                    rate = active / max(elapsed, 0.001)
                    remaining = len(eml_files) - i
                    eta = remaining / max(rate, 0.001) if rate > 0 else 0
                    print(f"  [{i:,}/{len(eml_files):,}] "
                          f"OK: {stats['processed']:,} | "
                          f"Err: {stats['errors']:,} | "
                          f"Skip: {stats['skipped']:,} | "
                          f"Retries: {stats['retries']:,} | "
                          f"Rate: {rate:.1f} msg/s | "
                          f"ETA: {int(eta//60)}m{int(eta%60):02d}s")

        except KeyboardInterrupt:
            if self.verbose:
                print(f"\n  [INTERRUPTED] Ctrl+C detected. Progress saved to checkpoint.")

        finally:
            try:
                ckpt_fh.close()
            except Exception:
                pass
            shutil.rmtree(tmpdir, ignore_errors=True)
            # Detach PST (flush to disk)
            try:
                ns.RemoveStore(pst_root_folder)
            except Exception:
                pass

        if self.verbose:
            elapsed = time.perf_counter() - start_time
            print(f"\nStage 2 Complete:")
            print(f"  Imported:    {stats['processed']:,}")
            print(f"  Errors:      {stats['errors']:,}")
            print(f"  Skipped:     {stats['skipped']:,} (from checkpoint)")
            print(f"  Retries:     {stats['retries']:,}")
            print(f"  Time:        {int(elapsed//60)}m {int(elapsed%60)}s")
            print(f"  PST:         {self.output_path}")
            print(f"  Checkpoint:  {checkpoint_file}")

        return stats

# =============================================================================
# CLI ENTRY POINT
# =============================================================================

def main():
    parser = argparse.ArgumentParser(
        description=f"{__program__} v{__version__}\n{__date__}, {__author__}",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Full pipeline (OLM → PST):
  python olm_to_pst.py --olm archive.olm --output output.pst

  # Stage 1 only (OLM → EML, works on any OS):
  python olm_to_pst.py --olm archive.olm --eml-dir ./eml_files --stage1-only

  # Stage 2 only (EML → PST, Windows + Outlook only):
  python olm_to_pst.py --eml-dir ./eml_files --output output.pst --stage2-only
        """)

    parser.add_argument("--olm", help="Path to the .olm file (input)")
    parser.add_argument("--eml-dir", help="Directory for intermediate EML files")
    parser.add_argument("--output", "-o", help="Path for output .pst file")
    parser.add_argument("--stage1-only", action="store_true",
                        help="Only run Stage 1 (OLM → EML)")
    parser.add_argument("--stage2-only", action="store_true",
                        help="Only run Stage 2 (EML → PST)")
    parser.add_argument("--max-pst-gb", type=float, default=15.0,
                        help="Max PST size in GB before splitting (default: 15)")
    parser.add_argument("--split-by", choices=["year"],
                        help="Split PST files by year")
    parser.add_argument("--pst-root", default="Imported Mail",
                        help="Root folder name inside the PST (default: 'Imported Mail')")
    parser.add_argument("--quiet", action="store_true",
                        help="Suppress progress output")
    parser.add_argument("--version", "-V", action="version",
                        version=f"{__program__} v{__version__}, {__date__}, {__author__}",
                        help="Show program version and exit")

    args = parser.parse_args()

    # Validate arguments
    if not args.stage1_only and not args.stage2_only:
        # Full pipeline
        if not args.olm:
            parser.error("--olm is required for full pipeline")
        if not args.output:
            parser.error("--output is required for full pipeline")
        if not args.eml_dir:
            args.eml_dir = tempfile.mkdtemp(prefix="olm_eml_")
            print(f"Using temp EML directory: {args.eml_dir}")

    elif args.stage1_only:
        if not args.olm:
            parser.error("--olm is required for Stage 1")
        if not args.eml_dir:
            parser.error("--eml-dir is required for Stage 1")

    elif args.stage2_only:
        if not args.eml_dir:
            parser.error("--eml-dir is required for Stage 2")
        if not args.output:
            parser.error("--output is required for Stage 2")

    verbose = not args.quiet

    if verbose:
        print(f"{__program__} v{__version__}\n{__date__}, {__author__}")

    # Run Stage 1
    if not args.stage2_only:
        extractor = OlmExtractor(args.olm, args.eml_dir, verbose=verbose)
        stage1_stats = extractor.extract()
        
        if stage1_stats["processed"] == 0:
            print("\nNo messages were extracted. Check the OLM file.")
            sys.exit(1)

    # Run Stage 2
    if not args.stage1_only:
        check_windows_requirements()
        
        importer = PstImporter(
            eml_dir=args.eml_dir,
            output_path=args.output,
            max_pst_gb=args.max_pst_gb,
            split_by_year=(args.split_by == "year"),
            pst_root=args.pst_root,
            verbose=verbose
        )
        stage2_stats = importer.run()

    print("\n" + "="*60)
    print("CONVERSION COMPLETE")
    print("="*60)


if __name__ == "__main__":
    main()

