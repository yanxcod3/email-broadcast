#!/usr/bin/env python3
"""
Email Broadcast Script — SMTP
Kirim email massal dari CSV/Excel dengan personalisasi otomatis.
"""

from __future__ import annotations

import csv
import email
import imaplib
import os
import re
import smtplib
import socket
import ssl
import sys
import time
import random
from datetime import datetime, timedelta
from email.header import Header
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import formataddr, formatdate, make_msgid, parsedate_to_datetime
from pathlib import Path

# Pastikan konsol Windows mendukung UTF-8 (emoji)
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass


# ============================================================
# Coba muat konfigurasi dari file .env jika ada
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# SMTP Settings
# Konfigurasi dapat disimpan di file .env atau diset langsung di bawah ini
SMTP_HOST = os.getenv("SMTP_HOST", "")
SMTP_PORT = int(os.getenv("SMTP_PORT") or 587)
SMTP_EMAIL = os.getenv("SMTP_EMAIL", "")
SMTP_PASSWORD = os.getenv("SMTP_PASSWORD", "")
SMTP_USE_TLS = os.getenv("SMTP_USE_TLS", "True").lower() in ("true", "1", "yes")

# File Settings (File data otomatis dideteksi dari folder data/)
TEMPLATE_FILE = "template.txt"                  # File template email (subjek & isi)
OUTPUT_LOG = "send_log.csv"                     # Log pengiriman

# Delay (detik) antar email
DELAY = 5

# Batas maksimal email dalam sekali proses (0 = tidak dibatasi / kirim semua)
MAX_SEND_PER_RUN = int(os.getenv("MAX_SEND_PER_RUN") or 0)

# ============================================================
# FUNCTIONS
# ============================================================

def load_template(filepath: str) -> tuple[str, str, str]:
    """
    Load sender_name, subject, dan body template dari file.
    
    Format file template (template.txt):
      SENDER_NAME: Nama Pengirim
      SUBJECT: Judul email {Keyword}
      
      Isi email / body...
    """
    path = Path(filepath)
    if not path.exists():
        raise FileNotFoundError(f"File template '{filepath}' tidak ditemukan!")
    
    with open(path, "r", encoding="utf-8-sig") as f:
        content = f.read()

    lines = content.splitlines()
    sender_name = ""
    subject = ""
    body_start_idx = len(lines)
    
    for i, line in enumerate(lines):
        line_stripped = line.strip()
        
        # Baris kosong pertama setelah header menandai awal body
        if not line_stripped:
            if sender_name or subject:
                body_start_idx = i + 1
                break
            else:
                continue
        
        lower_line = line_stripped.lower()
        if lower_line.startswith(("sender_name:", "sender:", "from:", "nama_pengirim:", "nama:")):
            sender_name = line_stripped.split(":", 1)[1].strip()
        elif lower_line.startswith(("subject:", "subjek:")):
            subject = line_stripped.split(":", 1)[1].strip()
        elif line_stripped == "---":
            body_start_idx = i + 1
            break
        else:
            if not subject:
                subject = line_stripped
                body_start_idx = i + 1
            else:
                body_start_idx = i
            break

    body_lines = lines[body_start_idx:]
    if body_lines and body_lines[0].strip() == "---":
        body_lines = body_lines[1:]

    body = "\n".join(body_lines).strip()
    return sender_name, subject, body


def get_available_data_files() -> list[Path]:
    """Mencari semua file CSV / Excel di folder data/."""
    data_dir = Path("data")
    if not data_dir.exists() or not data_dir.is_dir():
        return []
    valid_exts = {".csv", ".xlsx", ".xls"}
    files = [
        f for f in data_dir.iterdir()
        if f.is_file() and f.suffix.lower() in valid_exts and not f.name.startswith("~") and not f.name.startswith(".")
    ]
    files.sort(key=lambda f: f.stat().st_mtime, reverse=True)
    return files


def resolve_data_file(configured_file: str = "") -> str:
    """Deteksi file data target secara otomatis di folder data/."""
    target = (configured_file or os.getenv("CSV_FILE", "")).strip()
    
    # 1. Jika konfigurasi spesifik diisi dan file-nya ada
    if target:
        p = Path(target)
        if p.exists() and p.is_file():
            return str(p)
        alt = Path("data") / target
        if alt.exists() and alt.is_file():
            return str(alt)
    
    # 2. Auto-deteksi file di dalam folder data/
    available = get_available_data_files()
    if not available:
        return target or "data/recipients.csv"
        
    if len(available) == 1:
        auto_file = available[0]
        return str(auto_file)
        
    # Jika ada beberapa file di folder data/, tampilkan pilihan interaktif
    print(f"\n  📁 Ditemukan {len(available)} file data di folder 'data/':")
    for idx, f in enumerate(available, start=1):
        print(f"     [{idx}] {f.name} ({f.stat().st_size} bytes)")
    try:
        choice = input(f"  Pilih file data yang ingin digunakan (1-{len(available)}) [Default 1]: ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(available):
            return str(available[int(choice) - 1])
    except Exception:
        pass
    return str(available[0])


def load_data(filepath: str = "") -> list[dict]:
    """Load data dari CSV atau Excel dengan auto-detect delimiter dan BOM."""
    actual_path_str = resolve_data_file(filepath) if not filepath or not Path(filepath).exists() else filepath
    path = Path(actual_path_str)
    
    # Fallback pencarian ke folder data/
    if not path.exists():
        alt_path = Path("data") / actual_path_str
        if alt_path.exists():
            path = alt_path
        else:
            print(f"  ❌ ERROR: File data '{actual_path_str}' tidak ditemukan di folder data/!")
            return []
    
    if path.suffix.lower() == ".csv":
        try:
            with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
                sample = f.read(4096)
                f.seek(0)
                # Auto-deteksi pemisah koma vs titik-koma (format Excel regional)
                delim = ";" if sample.count(";") > sample.count(",") else ","
                reader = csv.DictReader(f, delimiter=delim)
                # Bersihkan spasi pada nama kolom dan abaikan baris kosong
                cleaned_data = []
                for file_row_idx, row in enumerate(reader, start=2):
                    if not any(v and str(v).strip() for v in row.values()):
                        continue  # Abaikan baris kosong
                    cleaned_row = {
                        (k.strip() if k else f"col_{idx}"): (v.strip() if isinstance(v, str) else v)
                        for idx, (k, v) in enumerate(row.items())
                    }
                    cleaned_row["_row_num"] = file_row_idx
                    cleaned_data.append(cleaned_row)
                return cleaned_data
        except Exception as e:
            print(f"  ❌ Gagal membaca CSV: {e}")
            return []

    elif path.suffix.lower() in (".xlsx", ".xls"):
        try:
            import openpyxl
            wb = openpyxl.load_workbook(path, data_only=True)
            ws = wb.active
            headers = [
                str(cell.value).strip() if cell.value is not None else f"col_{i}"
                for i, cell in enumerate(ws[1])
            ]
            data = []
            for file_row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
                if any(v is not None and str(v).strip() for v in row):
                    row_dict = {
                        headers[i]: (str(row[i]).strip() if row[i] is not None else "")
                        for i in range(len(headers)) if i < len(row)
                    }
                    row_dict["_row_num"] = file_row_idx
                    data.append(row_dict)
            return data
        except ImportError:
            print("  ❌ ERROR: Modul 'openpyxl' belum terinstall. Jalankan: pip install openpyxl")
            return []
        except Exception as e:
            print(f"  ❌ Gagal membaca file Excel: {e}")
            return []
    else:
        print(f"  ❌ ERROR: Format file tidak didukung: {path.suffix}")
        return []


def normalize_email_list(raw_email: str) -> str:
    """Normalisasi daftar email (pisah koma/titik-koma, rapikan spasi, lowercase)."""
    parts = [e.strip() for e in raw_email.replace(";", ",").split(",") if e.strip()]
    return ", ".join(parts)


def is_valid_email(addr: str) -> bool:
    """Validasi format alamat email dasar (RFC-like)."""
    return bool(re.match(r"^[A-Za-z0-9_.+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$", addr.strip()))


def create_email(row: dict, sender_name: str, subject_template: str, body_template: str) -> tuple[str, str, str]:
    """Buat email dari data row dan template dengan penggantian placeholder case-insensitive."""
    row_data = dict(row)
    row_data["sender_name"] = sender_name
    
    subject = subject_template
    body = body_template
    
    # Penggantian placeholder case-insensitive (misal {penulis} vs {Penulis})
    # Menggunakan lambda agar aman terhadap backslash dalam data
    for key, value in row_data.items():
        if key is not None and not str(key).startswith("_"):
            clean_k = str(key).strip()
            clean_v = str(value).strip() if value is not None else ""
            pattern = re.compile(rf"\{{{re.escape(clean_k)}\}}", re.IGNORECASE)
            subject = pattern.sub(lambda _: clean_v, subject)
            body = pattern.sub(lambda _: clean_v, body)
    
    # Sanitasi newline pada subject agar header email tetap valid
    subject = re.sub(r"[\r\n]+", " ", subject).strip()
    
    # Pencarian kolom email case-insensitive
    raw_email = ""
    for k, v in row_data.items():
        if k and str(k).strip().lower() in ("email", "e-mail", "mail", "surel"):
            raw_email = str(v or "").strip()
            break
    if not raw_email:
        raw_email = str(row_data.get("Email", "")).strip()
        
    # Standarisasi pemisah koma jika ada beberapa email
    to_email = normalize_email_list(raw_email)
    return to_email, subject, body


def send_email(smtp_server: smtplib.SMTP | smtplib.SMTP_SSL, from_email: str, to_email: str, subject: str, body: str, sender_name: str) -> tuple[bool, str]:
    """Kirim 1 email dengan header standar RFC lengkap (Message-ID, Date, MIME) agar lolos filter spam."""
    domain = from_email.split("@")[-1] if "@" in from_email else "example.com"
    
    # Deteksi HTML atau Plain Text (termasuk tag formatting seperti <b>, <strong>, <a>)
    html_tags = ("<html", "<p>", "<br>", "<div", "<table", "<body", "<b", "<strong", "<a", "<ul", "<ol", "<li", "<span")
    is_html = any(tag in body.lower() for tag in html_tags)
    
    if is_html:
        # Jika HTML, gunakan multipart/alternative dengan teks biasa sebagai fallback
        msg = MIMEMultipart("alternative")
        
        # Jika template berupa teks dengan tag inline (belum berstruktur <p> atau <html>),
        # konversi baris baru menjadi <br> agar susunan paragraf tetap rapi di email client
        html_body = body
        if "<p" not in body.lower() and "<html" not in body.lower():
            formatted = body.replace("\r\n", "\n").replace("\n", "<br>\n")
            # Bersihkan <br> di sekitar tag list agar tidak menimbulkan jarak berlebih
            formatted = re.sub(r"(</?(?:ul|ol|li)[^>]*>)\s*<br>", r"\1", formatted, flags=re.IGNORECASE)
            formatted = re.sub(r"<br>\s*(</?(?:ul|ol|li)[^>]*>)", r"\1", formatted, flags=re.IGNORECASE)
            html_body = (
                "<!DOCTYPE html><html><body style=\"font-family: Arial, Helvetica, sans-serif; "
                f"font-size: 14px; line-height: 1.6; color: #222;\">{formatted}</body></html>"
            )
            
        plain_fallback = re.sub(r"<li[^>]*>", "• ", body, flags=re.IGNORECASE)
        plain_fallback = re.sub(r"<br\s*/?>", "\n", plain_fallback, flags=re.IGNORECASE)
        plain_fallback = re.sub(r"<[^>]+>", "", plain_fallback).strip()
        plain_fallback = re.sub(r"\n{3,}", "\n\n", plain_fallback)
        msg.attach(MIMEText(plain_fallback, "plain", "utf-8"))
        msg.attach(MIMEText(html_body, "html", "utf-8"))
    else:
        # Jika Plain Text murni, gunakan MIMEText langsung (hindari empty multipart yang ditandai spam)
        msg = MIMEText(body, "plain", "utf-8")
    
    # Header wajib sesuai standar internet (RFC 5322) untuk lolos filter spam
    msg["From"] = formataddr((sender_name, from_email))
    msg["To"] = to_email
    msg["Reply-To"] = from_email
    msg["Subject"] = Header(subject, "utf-8")
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=domain)
    msg["List-Unsubscribe"] = f"<mailto:{from_email}?subject=Unsubscribe>"
    
    try:
        recipients = [e.strip() for e in to_email.split(",") if e.strip()]
        smtp_server.send_message(msg, from_addr=from_email, to_addrs=recipients)
        return True, ""
    except (smtplib.SMTPServerDisconnected, smtplib.SMTPConnectError, socket.error):
        # Re-raise agar blok auto-reconnect di pemanggil aktif
        raise
    except Exception as e:
        return False, str(e)


def init_smtp() -> smtplib.SMTP | smtplib.SMTP_SSL:
    """Inisialisasi koneksi SMTP dengan smart fallback."""
    context = ssl.create_default_context()
    
    if SMTP_PORT == 465:
        try:
            server = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT, context=context, timeout=12)
        except (ConnectionResetError, ConnectionRefusedError, ssl.SSLError, socket.error) as conn_err:
            print(f"    ℹ️  Port 465 SSL ditolak jaringan/server ({conn_err}).")
            print("       Mencoba beralih otomatis ke Port 587 (STARTTLS)...")
            server = smtplib.SMTP(SMTP_HOST, 587, timeout=12)
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
    else:
        server = smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=12)
        if SMTP_USE_TLS:
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
            
    server.login(SMTP_EMAIL, SMTP_PASSWORD)
    return server


def log_result(log_file: str, row_num: int, email: str, status: str, subject: str):
    """Log hasil pengiriman ke CSV."""
    file_path = Path(log_file)
    needs_header = not file_path.exists() or file_path.stat().st_size == 0
    with open(file_path, "a", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        if needs_header:
            writer.writerow(["row", "email", "status", "subject", "timestamp"])
        writer.writerow([row_num, email, status, subject, time.strftime("%Y-%m-%d %H:%M:%S")])


def parse_log_timestamp(ts_str: str) -> datetime | None:
    """Konversi string timestamp log (YYYY-MM-DD HH:MM:SS) ke timezone-aware datetime lokal."""
    if not ts_str:
        return None
    try:
        dt = datetime.strptime(ts_str.strip(), "%Y-%m-%d %H:%M:%S")
        return dt.astimezone()
    except Exception:
        return None


def get_sent_emails(log_file: str) -> set[str]:
    """Membaca log pengiriman untuk mendeteksi email yang status TERAKHIRNYA sudah sukses terkirim."""
    path = Path(log_file)
    if not path.exists() or path.stat().st_size == 0:
        return set()
    
    latest_status: dict[str, str] = {}
    try:
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            reader = csv.DictReader(f)
            for row in reader:
                email_val = row.get("email", "").strip().lower()
                st = row.get("status", "").strip().lower()
                if email_val:
                    latest_status[email_val] = st
    except Exception:
        pass
        
    return {
        email_val for email_val, st in latest_status.items()
        if st == "success" or st.startswith("delayed") or st.startswith("failed: bounced")
    }


def get_row_email(row: dict) -> str:
    """Ambil alamat email dari baris data secara case-insensitive dan ternormalisasi."""
    for k, v in row.items():
        if k and str(k).strip().lower() in ("email", "e-mail", "mail", "surel"):
            return normalize_email_list(str(v or "")).lower()
    return normalize_email_list(str(row.get("Email", ""))).lower()


def is_rate_limit_error(error_msg: str) -> bool:
    """Deteksi apakah pesan error disebabkan oleh batas kuota / rate limit server SMTP."""
    keywords = [
        "limit", "quota", "too many", "try again later", "exceeded", 
        "rate", "max allowed", "hourly", "daily", "451", "452", "421", "550 5.7"
    ]
    lower = error_msg.lower()
    return any(kw in lower for kw in keywords)


def fetch_delivery_reports(limit: int = 100, since_time: datetime | None = None) -> dict[str, list[dict]]:
    """
    Membaca INBOX via IMAP untuk mengambil daftar laporan pengiriman DSN:
    - delayed: antrean sementara / greylisting / rate-limiting (SMTP 4xx / Action: delayed)
    - failed: bounce permanen (SMTP 5xx / Action: failed)
    
    Mengembalikan dict: {email: [{"type": "delayed"|"failed", "reason": str, "date": datetime}]}
    Jika since_time diberikan, hanya laporan yang bertanggal >= since_time yang diproses.
    """
    imap_host = os.getenv("IMAP_HOST") or SMTP_HOST
    imap_port = int(os.getenv("IMAP_PORT") or 993)
    
    reports: dict[str, list[dict]] = {}
    try:
        mail = imaplib.IMAP4_SSL(imap_host, imap_port, timeout=15)
        mail.login(SMTP_EMAIL, SMTP_PASSWORD)
        mail.select("INBOX", readonly=True)
        
        status, data = mail.search(None, "ALL")
        if status != "OK" or not data or not data[0]:
            try:
                mail.logout()
            except Exception:
                pass
            return reports
            
        msg_ids = data[0].split()
        # Ambil maksimal pesan terakhir sesuai limit untuk efisiensi
        target_ids = msg_ids[-limit:] if len(msg_ids) > limit else msg_ids
        
        for mid in target_ids:
            try:
                res, msg_data = mail.fetch(mid, "(RFC822 INTERNALDATE)")
                if res != "OK" or not msg_data or not msg_data[0]:
                    continue
                raw_bytes = msg_data[0][1]
                msg = email.message_from_bytes(raw_bytes)
                
                sender = str(msg.get("From", "")).lower()
                subject = str(msg.get("Subject", "")).lower()
                
                # Filter apakah email ini merupakan laporan bounce / DSN / delay warning
                is_report = (
                    any(kw in sender for kw in ("mailer-daemon", "mail delivery", "postmaster")) or
                    any(kw in subject for kw in (
                        "delivery failed", "failure notice", "undelivered", "returned to sender", 
                        "delayed", "warning", "delivery status", "undeliverable"
                    ))
                )
                
                if not is_report:
                    continue
                
                # Ekstrak tanggal pesan bounce/laporan DSN
                report_dt = None
                date_header = msg.get("Date")
                if date_header:
                    try:
                        report_dt = parsedate_to_datetime(date_header).astimezone()
                    except Exception:
                        pass
                if report_dt is None and len(msg_data[0]) > 0:
                    try:
                        header_bytes = msg_data[0][0] if isinstance(msg_data[0][0], bytes) else str(msg_data[0][0]).encode("utf-8", errors="ignore")
                        tt = imaplib.Internaldate2tuple(header_bytes)
                        if tt:
                            report_dt = datetime.fromtimestamp(time.mktime(tt)).astimezone()
                    except Exception:
                        pass
                
                # Jika ada batasan since_time dan tanggal pesan lebih lama dari since_time, abaikan
                if since_time and report_dt and report_dt < since_time:
                    continue
                
                content = ""
                for part in msg.walk():
                    content_type = part.get_content_type()
                    if content_type in ("text/plain", "message/delivery-status"):
                        try:
                            payload = part.get_payload(decode=True)
                            if payload:
                                content += payload.decode("utf-8", errors="replace") + "\n"
                        except Exception:
                            pass
                
                # Ekstrak alamat email penerima
                target_email = ""
                failed_recipients = msg.get("X-Failed-Recipients")
                if failed_recipients:
                    target_email = failed_recipients.strip().split(",")[0].strip().lower()
                
                # Pola 1: Exim / cPanel ("The following address(es) failed:\n  email@domain")
                if not target_email:
                    m = re.search(r"The following address\(es\)\s+(?:failed|have not yet been delivered):\s*\n\s*([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-.]+)", content, re.IGNORECASE)
                    if m:
                        target_email = m.group(1).strip().lower()
                if not target_email:
                    m = re.search(r"The address to which the message has not yet been delivered is:\s*\n\s*([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-.]+)", content, re.IGNORECASE)
                    if m:
                        target_email = m.group(1).strip().lower()
                # Pola 2: RFC 3464 ("Final-Recipient: rfc822; email@domain")
                if not target_email:
                    m = re.search(r"Final-Recipient:\s*(?:rfc822;\s*)?([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-.]+)", content, re.IGNORECASE)
                    if m:
                        target_email = m.group(1).strip().lower()
                # Pola 3: SMTP RCPT TO ("RCPT TO:<email@domain>")
                if not target_email:
                    m = re.search(r"RCPT TO:<([a-zA-Z0-9_.+-]+@[a-zA-Z0-9-.]+)>", content, re.IGNORECASE)
                    if m:
                        target_email = m.group(1).strip().lower()
                        
                if target_email:
                    # Deteksi Action header (RFC 3464)
                    action_m = re.search(r"Action:\s*([a-zA-Z]+)", content, re.IGNORECASE)
                    action_val = action_m.group(1).lower() if action_m else ""
                    
                    # Deteksi status code RFC 3464 (Status: 4.x.x / 5.x.x)
                    status_m = re.search(r"Status:\s*([0-9]+\.[0-9]+\.[0-9]+)", content, re.IGNORECASE)
                    status_code = status_m.group(1) if status_m else ""
                    
                    # Ekstrak alasan error / diagnostic code (misal 450 ... atau 550 ...)
                    err_m = re.search(r"(?:SMTP error[^\n]*:\s*\n\s*|Diagnostic-Code:[^\n]*\n?\s*|Delay reason:[^\n]*\n?\s*)([0-9]{3}[^\n]+)", content, re.IGNORECASE)
                    if err_m:
                        err_reason = err_m.group(1).strip()
                    else:
                        delay_m = re.search(r"Delay reason:\s*(.+)", content, re.IGNORECASE)
                        if delay_m:
                            err_reason = delay_m.group(1).strip()
                        elif action_val == "delayed" or status_code.startswith("4"):
                            err_reason = "450 Delivery delayed temporarily by remote server"
                        else:
                            err_reason = "550 Mailbox unavailable / Recipient not found"
                    
                    # Tentukan apakah delayed atau failed permanen
                    is_delayed = (
                        action_val == "delayed" or
                        status_code.startswith("4") or
                        "delayed" in subject or
                        re.match(r"^4\d{2}\b", err_reason) is not None
                    )
                    
                    rep_type = "delayed" if is_delayed else "failed"
                    if target_email not in reports:
                        reports[target_email] = []
                    reports[target_email].append({
                        "type": rep_type,
                        "reason": err_reason,
                        "date": report_dt,
                    })
            except Exception:
                continue
                
        try:
            mail.logout()
        except Exception:
            pass
    except Exception as e:
        print(f"    ⚠️ Gagal memeriksa IMAP bounce / delay: {e}")
        
    return reports


def fetch_bounced_emails() -> dict[str, str]:
    """Compatibility wrapper: mengembalikan dict bounce permanen saja."""
    reports = fetch_delivery_reports()
    result = {}
    for email_addr, rep_list in reports.items():
        failed_reps = [r for r in rep_list if r["type"] == "failed"]
        if failed_reps:
            result[email_addr] = failed_reps[-1]["reason"]
    return result


def sync_bounces(
    log_file: str, 
    wait_seconds: int = 0, 
    limit: int = 100,
    since_time: datetime | None = None,
    target_emails: set[str] | None = None
) -> tuple[int, int]:
    """
    Periksa INBOX via IMAP dan otomatis sinkronkan status bounce & delay ke log_file.
    - Status 'success' diubah menjadi 'delayed: (...)' jika remote server menunda pengiriman (4xx).
    - Status 'success' atau 'delayed' diubah menjadi 'failed: Bounced (...)' jika email mental permanen (5xx).
    
    Hanya laporan bounce yang terjadi SETELAH email terkait dikirim yang akan diterapkan,
    sehingga bounce dari pengiriman lama/kemarin tidak akan membuat pengiriman baru hari ini gagal.
    
    Mengembalikan tuple: (bounced_count, delayed_count)
    """
    if wait_seconds > 0:
        print(f"\n  ⏳ Menunggu {wait_seconds} detik agar server menyelesaikan laporan bounce/delay...")
        for rem in range(wait_seconds, 0, -1):
            print(f"     Sisa waktu tunggu: {rem} detik...  ", end="\r")
            time.sleep(1)
        print(" " * 45, end="\r")
        
    print("  🔍 Memeriksa laporan pengiriman (bounce & delayed) di inbox pengirim via IMAP...")
    effective_since = (since_time - timedelta(seconds=60)) if since_time else None
    reports = fetch_delivery_reports(limit=limit, since_time=effective_since)
    if not reports:
        print("  ✅ Tidak ditemukan laporan bounce atau delay baru di inbox.")
        return 0, 0
        
    path = Path(log_file)
    if not path.exists():
        return 0, 0
        
    updated_bounces = 0
    updated_delays = 0
    
    with open(path, "r", newline="", encoding="utf-8-sig", errors="replace") as f:
        reader = [r for r in csv.reader(f) if any(cell.strip() for cell in r)]
        
    if not reader:
        return 0, 0

    header = reader[0]
    data_rows = reader[1:]
    
    # Buat peta timeline pengiriman per email: email -> list of (row_index, send_dt)
    email_timeline: dict[str, list[tuple[int, datetime]]] = {}
    for idx, r in enumerate(data_rows):
        if len(r) >= 2:
            em = r[1].strip().lower()
            ts = r[4].strip() if len(r) > 4 else ""
            dt = parse_log_timestamp(ts)
            if em and dt:
                if em not in email_timeline:
                    email_timeline[em] = []
                email_timeline[em].append((idx, dt))
                
    for idx, row in enumerate(data_rows):
        if len(row) < 3:
            continue
            
        email_val = row[1].strip().lower()
        status_val = row[2].strip().lower()
        ts_str = row[4].strip() if len(row) > 4 else ""
        row_send_dt = parse_log_timestamp(ts_str)
        
        # Filter jika target_emails ditentukan (misal sesi pengiriman saat ini)
        if target_emails is not None and email_val not in target_emails:
            continue
            
        # Filter jika since_time ditentukan
        if since_time and row_send_dt and row_send_dt < (since_time - timedelta(seconds=60)):
            continue
            
        if email_val in reports:
            # Tentukan batas waktu berikutnya jika email ini dikirim ulang nanti
            next_send_dt = None
            if email_val in email_timeline:
                entries = email_timeline[email_val]
                for pos, (e_idx, e_dt) in enumerate(entries):
                    if e_idx == idx:
                        if pos + 1 < len(entries):
                            next_send_dt = entries[pos + 1][1]
                        break
                        
            # Cari laporan bounce yang valid untuk pengiriman spesifik ini
            valid_reps = []
            for rep in reports[email_val]:
                rep_date = rep.get("date")
                if rep_date is None or row_send_dt is None:
                    if not since_time:
                        valid_reps.append(rep)
                else:
                    # Bounce harus terjadi setelah pengiriman ini (toleransi 60 detik)
                    after_send = rep_date >= (row_send_dt - timedelta(seconds=60))
                    # Dan sebelum pengiriman berikutnya dari email yang sama (jika ada)
                    before_next = (next_send_dt is None) or (rep_date < (next_send_dt - timedelta(seconds=60)))
                    if after_send and before_next:
                        valid_reps.append(rep)
                        
            if valid_reps:
                rep = valid_reps[-1]
                rep_type = rep["type"]
                reason = rep["reason"]
                
                # Kasus 1: Email sukses tapi ternyata tertunda (delayed / greylisting 4xx)
                if rep_type == "delayed" and status_val == "success":
                    row[2] = f"delayed: {reason}"
                    updated_delays += 1
                    print(f"     ⏳ TERDETEKSI DELAYED (ANTREAN): {email_val}")
                    print(f"        Alasan: {reason}")
                    
                # Kasus 2: Email sukses atau delayed tapi ternyata mental permanen (bounce 5xx)
                elif rep_type == "failed" and (status_val == "success" or status_val.startswith("delayed")):
                    row[2] = f"failed: Bounced ({reason})"
                    updated_bounces += 1
                    print(f"     ⚠️ TERDETEKSI BOUNCE (GAGAL): {email_val}")
                    print(f"        Alasan: {reason}")
                    
                # Kasus 3: Jika sebelumnya sempat salah tercatat 'failed' dengan kode 4xx, koreksi ke 'delayed'
                elif rep_type == "delayed" and status_val.startswith("failed: bounced (4"):
                    row[2] = f"delayed: {reason}"
                    updated_delays += 1
                    print(f"     🔄 KOREKSI DARI FAILED KE DELAYED: {email_val}")
                    print(f"        Alasan: {reason}")
                    
    total_updated = updated_bounces + updated_delays
    if total_updated > 0:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(header)
            writer.writerows(data_rows)
        print(f"  ✅ Log diperbarui: {updated_delays} delayed (antrean sementara), {updated_bounces} failed (mental permanen).")
    else:
        print("  ℹ️  Tidak ada perubahan status (semua laporan sudah tersinkronisasi di log).")
        
    return updated_bounces, updated_delays


# ============================================================
# MENU ACTIONS
# ============================================================

def menu_check_connection():
    """Menu 1: Cek Koneksi SMTP & IMAP."""
    protocol = "SSL" if (SMTP_PORT == 465 or not SMTP_USE_TLS) else "STARTTLS"
    print("\n" + "=" * 60)
    print("  [1] CEK KONEKSI SMTP & IMAP")
    print("=" * 60)
    print(f"  Host SMTP : {SMTP_HOST}:{SMTP_PORT} ({protocol})")
    print(f"  Akun      : {SMTP_EMAIL}")
    print("  Status    : Menghubungkan dan memverifikasi autentikasi SMTP...")
    
    try:
        server = init_smtp()
        print("  Hasil SMTP: ✅ Koneksi & Autentikasi SMTP Berhasil!")
        server.quit()
    except Exception as e:
        print("  Hasil SMTP: ❌ Gagal terhubung ke SMTP!")
        print(f"  Detail    : {e}")

    # Cek IMAP
    imap_host = os.getenv("IMAP_HOST") or SMTP_HOST
    imap_port = int(os.getenv("IMAP_PORT") or 993)
    print(f"\n  Host IMAP : {imap_host}:{imap_port} (SSL)")
    print("  Status    : Menghubungkan ke server IMAP (Inbox)...")
    try:
        mail = imaplib.IMAP4_SSL(imap_host, imap_port, timeout=12)
        mail.login(SMTP_EMAIL, SMTP_PASSWORD)
        mail.select("INBOX", readonly=True)
        print("  Hasil IMAP: ✅ Koneksi IMAP Berhasil (Siap baca Bounce & Delay)!")
        mail.logout()
    except Exception as e:
        print("  Hasil IMAP: ⚠️ Gagal terhubung ke IMAP!")
        print(f"  Detail    : {e}")


def menu_detail_template():
    """Menu 2: Detail Template & Data Target."""
    print("\n" + "=" * 60)
    print("  [2] DETAIL TEMPLATE & DATA TARGET")
    print("=" * 60)
    
    # 1. Detail Template
    print(f"  File Template : {TEMPLATE_FILE}")
    try:
        sender_name, subject_template, body_template = load_template(TEMPLATE_FILE)
        print(f"  Pengirim      : {sender_name or '(tidak diset)'}")
        print(f"  Subjek        : {subject_template}")
        print("\n  --- Cuplikan Isi Email ---")
        lines = body_template.strip().splitlines()
        for line in lines[:8]:
            print(f"  | {line}")
        if len(lines) > 8:
            print(f"  | ... ({len(lines) - 8} baris lainnya)")
        print("  " + "-" * 40)
    except Exception as e:
        print(f"  ❌ ERROR Template: {e}")
        return

    # 2. Detail Data & Status Log
    data_file = resolve_data_file()
    print(f"\n  File Data     : {data_file}")
    data = load_data(data_file)
    if not data:
        print("  ❌ ERROR: Data CSV kosong atau file tidak ditemukan!")
        return
        
    sent_emails = get_sent_emails(OUTPUT_LOG)
    already_sent = sum(1 for r in data if get_row_email(r) in sent_emails)
    pending_count = len(data) - already_sent

    columns_display = [k for k in data[0].keys() if not k.startswith("_")]
    print(f"  Total Target  : {len(data)} penerima")
    print(f"  Kolom CSV     : {', '.join(columns_display)}")
    print(f"  Sudah Terkirim: {already_sent} penerima (status 'success' di {OUTPUT_LOG})")
    print(f"  Sisa Antrean  : {pending_count} penerima belum terkirim")

    # 3. Contoh Render Email Pertama
    print("\n  --- Preview Email Pertama (Hasil Personalisasi) ---")
    to_email, subject, body = create_email(data[0], sender_name, subject_template, body_template)
    print(f"  Kepada  : {to_email}")
    print(f"  Subjek  : {subject}")
    print("  Isi     :")
    for line in body.splitlines()[:6]:
        print(f"    {line}")
    if len(body.splitlines()) > 6:
        print("    ...")
    print("  " + "-" * 50)


def apply_batch_limit(queue: list[dict], default_limit: int = 0) -> list[dict]:
    """Minta input batas jumlah email per sesi pengiriman dan potong antrean sesuai batas."""
    total = len(queue)
    if total == 0:
        return queue

    default_label = f"maks {default_limit}" if default_limit > 0 else "semua"
    print(f"  Total antrean tersedia: {total} penerima")
    while True:
        raw = input(
            f"  Batas jumlah kirim sesi ini (angka, 0=semua) [Enter={default_label}]: "
        ).strip()
        if raw == "":
            limit = default_limit
            break
        if raw.isdigit():
            limit = int(raw)
            break
        print("  ⚠️ Masukkan angka bulat >= 0 (atau tekan Enter untuk default).")

    if limit > 0 and limit < total:
        print(f"  📌 Sesi ini dibatasi maksimal {limit} email (sisa {total - limit} akan tetap di antrean).")
        return queue[:limit]
    return queue


def menu_send_broadcast():
    """Menu 3: Send Broadcast dengan Auto-Resume & Deteksi Limit."""
    print("\n" + "=" * 60)
    print("  [3] SEND BROADCAST")
    print("=" * 60)
    
    # Load template
    try:
        sender_name, subject_template, body_template = load_template(TEMPLATE_FILE)
    except Exception as e:
        print(f"  ❌ Gagal membaca template: {e}")
        return

    # Load data (otomatis deteksi dari folder data/)
    data_file = resolve_data_file()
    data = load_data(data_file)
    if not data:
        print("  ❌ Gagal membaca data CSV!")
        return

    # Cek riwayat pengiriman sebelumnya di send_log.csv
    sent_emails = get_sent_emails(OUTPUT_LOG)
    pending_data = [row for row in data if get_row_email(row) not in sent_emails]
    already_sent_count = len(data) - len(pending_data)

    print(f"  File Target  : {data_file} (Total: {len(data)} baris)")
    print(f"  Pengirim     : {sender_name}")
    print(f"  Subjek       : {subject_template}")
    print(f"  Delay        : {DELAY} detik / email")
    print(f"  Batas/Sesi   : {MAX_SEND_PER_RUN if MAX_SEND_PER_RUN > 0 else 'Tidak dibatasi (semua)'}")
    print(f"  Log Hasil    : {OUTPUT_LOG}")
    print("-" * 60)

    target_queue = data

    # Jika ada data yang sudah pernah sukses terkirim sebelumnya
    if already_sent_count > 0:
        print(f"  ℹ️  Ditemukan riwayat pengiriman di '{OUTPUT_LOG}':")
        print(f"     • Sudah sukses terkirim : {already_sent_count} penerima")
        print(f"     • Sisa antrean baru     : {len(pending_data)} penerima")
        print("-" * 60)

        if not pending_data:
            print("  🎉 SEMUA penerima dalam file data sudah berhasil terkirim sebelumnya!")
            print("  Pilihan:")
            print("    [1] Kirim ulang semua data dari awal")
            print("    [0] Kembali ke menu utama")
            ulang = input("  Pilih tindakan (1/0): ").strip()
            if ulang == "1":
                target_queue = data
            else:
                return
        else:
            print("  Pilihan Pengiriman:")
            print(f"    [1] Lanjutkan sisa antrean ({len(pending_data)} penerima) [Rekomendasi]")
            print(f"    [2] Kirim ulang seluruh data ({len(data)} penerima)")
            print("    [0] Batal")
            pilih_mode = input("  Pilih mode (1/2/0): ").strip()
            if pilih_mode == "1":
                target_queue = pending_data
            elif pilih_mode == "2":
                target_queue = data
            else:
                print("  ❌ Pengiriman dibatalkan.")
                return

        target_queue = apply_batch_limit(target_queue, MAX_SEND_PER_RUN)
    else:
        target_queue = apply_batch_limit(target_queue, MAX_SEND_PER_RUN)
        konfirmasi = input(f"  Yakin ingin mengirim email ke {len(target_queue)} penerima? (y/n): ").strip().lower()
        if konfirmasi != "y":
            print("  ❌ Pengiriman dibatalkan oleh pengguna.")
            return

    print(f"\n  Menghubungkan ke SMTP server...")
    try:
        server = init_smtp()
        print(f"  ✅ Terhubung ke SMTP. Memulai proses broadcast ({len(target_queue)} email)...")
    except Exception as e:
        print(f"  ❌ Gagal terhubung ke SMTP: {e}")
        return

    print("-" * 60)
    session_start_time = datetime.now().astimezone()
    session_emails: set[str] = set()
    success_count = 0
    fail_count = 0
    
    try:
        for i, row in enumerate(target_queue, start=1):
            to_email, subject, body = create_email(row, sender_name, subject_template, body_template)
            recipient_info = row.get("Penulis") or row.get("Nama") or row.get("Name") or ""
            recipient_display = f"{to_email} ({recipient_info})" if recipient_info else to_email
            
            row_num = row.get("_row_num", i)
            
            if not to_email:
                print(f"  [{i}/{len(target_queue)}] ⚠️ SKIP — Alamat email kosong (Baris #{row_num})")
                fail_count += 1
                log_result(OUTPUT_LOG, row_num, "", "skipped (empty email)", subject)
                continue

            raw_addrs = [e.strip() for e in to_email.split(",") if e.strip()]
            valid_addrs = [e for e in raw_addrs if is_valid_email(e)]
            if not valid_addrs:
                print(f"  [{i}/{len(target_queue)}] ⚠️ SKIP — Format email tidak valid: {to_email} (Baris #{row_num})")
                fail_count += 1
                log_result(OUTPUT_LOG, row_num, to_email, "skipped (invalid email)", subject)
                continue
            to_email = ", ".join(valid_addrs)
            
            for addr in valid_addrs:
                session_emails.add(addr.lower())
            print(f"  [{i}/{len(target_queue)}] (Baris CSV #{row_num}) Mengirim ke : {recipient_display}")
            print(f"        Subjek      : {subject}")
            
            # Coba kirim email dengan auto-reconnect jika koneksi idle/drop
            try:
                success, error_msg = send_email(server, SMTP_EMAIL, to_email, subject, body, sender_name)
            except (smtplib.SMTPServerDisconnected, smtplib.SMTPConnectError, socket.error):
                print("        ⚠️ Koneksi terputus. Mencoba reconnect otomatis...")
                try:
                    server = init_smtp()
                    success, error_msg = send_email(server, SMTP_EMAIL, to_email, subject, body, sender_name)
                except Exception as rec_err:
                    success, error_msg = False, f"Reconnect failed: {rec_err}"
            
            if success:
                print("        Status      : ✅ Berhasil terkirim")
                success_count += 1
                log_result(OUTPUT_LOG, row_num, to_email, "success", subject)
            else:
                print(f"        Status      : ❌ Gagal ({error_msg})")
                fail_count += 1
                log_result(OUTPUT_LOG, row_num, to_email, f"failed: {error_msg}", subject)
                
                # Deteksi jika server menolak karena kena limit/kuota
                if is_rate_limit_error(error_msg):
                    print("\n  " + "!" * 58)
                    print("  ⚠️ TERDETEKSI LIMIT / KUOTA PENGIRIMAN DARI SERVER!")
                    print(f"     Pesan: {error_msg}")
                    print("  " + "!" * 58)
                    print("  Pengiriman dijeda otomatis untuk melindungi reputasi email Anda.")
                    print("  Data yang sudah berhasil terkirim TETAP TERSIMPAN AMAN di log.")
                    print("  Pilihan:")
                    print("    [1] Tunggu 10 menit lalu coba lanjutkan otomatis")
                    print("    [2] Hentikan sekarang (Nanti bisa lanjut otomatis kapan saja)")
                    pilihan_limit = input("  Pilih tindakan (1/2): ").strip()
                    
                    if pilihan_limit == "1":
                        print("  Menunggu 10 menit (600 detik)...")
                        for rem in range(600, 0, -30):
                            print(f"  Tersisa {rem // 60} menit {rem % 60} detik...")
                            time.sleep(30)
                        try:
                            server = init_smtp()
                            print("  ✅ Re-koneksi berhasil. Melanjutkan pengiriman...")
                        except Exception as e_recon:
                            print(f"  ❌ Re-koneksi gagal ({e_recon}). Menghentikan proses.")
                            break
                    else:
                        print("  Proses dihentikan secara aman.")
                        break
            
            # Delay antar email (kecuali email terakhir) dengan sedikit jeda acak agar natural
            if i < len(target_queue):
                sleep_sec = DELAY + random.uniform(1.0, 3.5)
                time.sleep(sleep_sec)
            print()
            
    except KeyboardInterrupt:
        print("\n  ⚠️ Pengiriman dihentikan oleh pengguna (Ctrl+C).")
    finally:
        try:
            server.quit()
        except Exception:
            pass
    
    # Auto-sinkronisasi bounce & delayed setelah pengiriman selesai
    delayed_total = 0
    if success_count > 0:
        print("\n" + "-" * 60)
        print("  SINKRONISASI STATUS PENGIRIMAN (IMAP)")
        print("-" * 60)
        bounced_count, delayed_count = sync_bounces(
            OUTPUT_LOG, 
            wait_seconds=8, 
            since_time=session_start_time, 
            target_emails=session_emails
        )
        if bounced_count > 0 or delayed_count > 0:
            success_count -= (bounced_count + delayed_count)
            fail_count += bounced_count
            delayed_total += delayed_count
    
    # Summary
    print("=" * 60)
    print("  SUMMARY PENGIRIMAN")
    print("=" * 60)
    print(f"  Diproses sesi ini : {len(target_queue)}")
    print(f"  ✅ Benar Terkirim : {success_count}")
    if delayed_total > 0:
        print(f"  ⏳ Antrean Tertunda: {delayed_total} (server remote menunda via greylisting/delay)")
    print(f"  ❌ Gagal / Mental : {fail_count}")
    print(f"  📁 File Log       : {OUTPUT_LOG}")
    print("=" * 60)


def menu_sync_status():
    """Menu 4: Sinkronisasi Status Pengiriman (Bounce & Delayed via IMAP)."""
    print("\n" + "=" * 60)
    print("  [4] SINKRONISASI STATUS PENGIRIMAN (IMAP)")
    print("=" * 60)
    
    path = Path(OUTPUT_LOG)
    if not path.exists() or path.stat().st_size == 0:
        print(f"  ⚠️ File log '{OUTPUT_LOG}' belum ada atau masih kosong.")
        print("     Silakan lakukan pengiriman email terlebih dahulu.")
        return
        
    print(f"  File Log   : {OUTPUT_LOG}")
    print("  Membaca laporan bounce & delay dari inbox email pengirim via IMAP...")
    
    bounced_count, delayed_count = sync_bounces(OUTPUT_LOG, wait_seconds=0, limit=100)
    
    # Hitung rekap status terbaru dari file send_log.csv
    total_entries = 0
    success_count = 0
    delayed_total = 0
    failed_count = 0
    
    try:
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            reader = csv.DictReader(f)
            for row in reader:
                st = row.get("status", "").strip().lower()
                total_entries += 1
                if st == "success":
                    success_count += 1
                elif st.startswith("delayed"):
                    delayed_total += 1
                elif "fail" in st or "bounce" in st or "skip" in st:
                    failed_count += 1
    except Exception:
        pass
        
    print("\n" + "-" * 60)
    print("  REKAP STATUS FILE LOG TERKINI")
    print("-" * 60)
    print(f"  Total Data di Log  : {total_entries} baris")
    print(f"  ✅ Sukses          : {success_count}")
    print(f"  ⏳ Delayed (Antre) : {delayed_total}")
    print(f"  ❌ Gagal / Bounce  : {failed_count}")
    print(f"  📁 File Log        : {OUTPUT_LOG}")
    print("=" * 60)


# ============================================================
# MAIN
# ============================================================

def main():
    while True:
        print("\n" + "=" * 60)
        print("           EMAIL BROADCAST SYSTEM — SMTP")
        print("=" * 60)
        print("PILIHAN MENU:")
        print("  [1] Cek Koneksi SMTP & IMAP")
        print("  [2] Detail Template & Data Target")
        print("  [3] Send Broadcast")
        print("  [4] Sinkronisasi Status Pengiriman (IMAP)")
        print("  [0] Keluar")
        print("=" * 60)
        
        try:
            pilihan = input("Pilih menu (0-4): ").strip()
        except (KeyboardInterrupt, EOFError):
            print("\nProgram dihentikan.")
            break
            
        if pilihan == "1":
            menu_check_connection()
        elif pilihan == "2":
            menu_detail_template()
        elif pilihan == "3":
            menu_send_broadcast()
        elif pilihan == "4":
            menu_sync_status()
        elif pilihan in ("0", "exit", "q"):
            print("\nTerima kasih. Program selesai.")
            break
        else:
            print("\n⚠️ Pilihan tidak valid! Masukkan angka 0 - 4.")


if __name__ == "__main__":
    main()
