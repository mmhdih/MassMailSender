"""
Mass Mail Sender
================

اپلیکیشن ارسال ایمیل انبوه با رابط کاربری الهام‌گرفته از macOS (CustomTkinter).

قابلیت‌ها:
- خواندن متن ایمیل از فایل .docx
- خواندن لیست گیرنده‌ها از Excel (ستون‌های: seller id, seller name, email)
- سه حالت اتچمنت: بدون اتچمنت / اتچمنت مشترک / اتچمنت اختصاصی بر اساس seller id
- ارسال از طریق SMTP با STARTTLS / SSL / بدون رمزنگاری
- ذخیره/خواندن رمز عبور از طریق keyring (روی ویندوز: Windows Credential Manager)
- حالت Dry Run برای شبیه‌سازی بدون ارسال واقعی

اصلاحات این نسخه:
- رفع خطای «(501, 5.1.7 Invalid address)»: آدرس فرستنده دیگر از نام کاربری SMTP
  ساخته نمی‌شود؛ فیلد مستقل «آدرس فرستنده» اضافه شده و پیش از شروع ارسال اعتبارسنجی می‌شود.
- استفاده از یک اتصال پایدار SMTP برای همه‌ی گیرنده‌ها (به‌جای اتصال مجدد به ازای هر ایمیل)
- توقف هوشمند در خطاهای تکرارشونده (احراز هویت، آدرس فرستنده نامعتبر) به‌جای ۴۵ خطای یکسان
- پیام‌های خطای فارسی و قابل‌فهم به‌جای متن خام سرور
- رابط کاربری تب‌بندی‌شده، نوار وضعیت ثابت، امکان توقف ارسال، پیش‌نمایش ایمیل و خروجی خطاها
"""

import os
import re
import sys
import csv
import json
import time
import shutil
import socket
import ctypes
import smtplib
import ssl
import threading
import mimetypes
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid

import customtkinter as ctk
import pandas as pd
from docx import Document

try:
    import keyring
except Exception:
    keyring = None

APP_NAME = "Mass Mail Sender"
APP_VERSION = "1.2.0"
BRAND_LINE = "Powered By HajMehdi"
SERVICE_NAME = "email_sender_smtp_app"

CONFIG_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "MassMailSender")
CONFIG_PATH = os.path.join(CONFIG_DIR, "settings.json")


def resource_path(relative_path: str) -> str:
    """مسیر فایل‌های همراه برنامه را چه در حالت اجرای مستقیم و چه در exe ساخته‌شده با PyInstaller برمی‌گرداند."""
    base_path = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_path, relative_path)


# ---------------- فونت اختصاصی (وزیرمتن) ----------------

FONT_FAMILY = "Vazirmatn"
_BUNDLED_FONT_FILES = ["Vazirmatn-Regular.ttf", "Vazirmatn-Medium.ttf",
                       "Vazirmatn-Bold.ttf", "Vazirmatn-Light.ttf"]
_loaded_font_paths = []


def load_bundled_fonts():
    """فونت وزیرمتن را به‌صورت خصوصی (بدون نصب روی سیستم) برای این پردازش بار می‌کند (فقط ویندوز)."""
    if sys.platform != "win32":
        return
    try:
        gdi32 = ctypes.WinDLL("gdi32")
    except Exception:
        return
    FR_PRIVATE = 0x10
    for name in _BUNDLED_FONT_FILES:
        path = resource_path(os.path.join("assets", "fonts", name))
        if os.path.isfile(path):
            try:
                if gdi32.AddFontResourceExW(path, FR_PRIVATE, 0):
                    _loaded_font_paths.append(path)
            except Exception:
                pass


def unload_bundled_fonts():
    if sys.platform != "win32" or not _loaded_font_paths:
        return
    try:
        gdi32 = ctypes.WinDLL("gdi32")
        FR_PRIVATE = 0x10
        for path in _loaded_font_paths:
            gdi32.RemoveFontResourceExW(path, FR_PRIVATE, 0)
    except Exception:
        pass


# ---------------- تنظیمات غیرحساس (به‌خاطرسپاری بین اجراها) ----------------

def load_settings() -> dict:
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_settings(data: dict):
    try:
        os.makedirs(CONFIG_DIR, exist_ok=True)
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ---------------- خواندن فایل‌ها ----------------

def read_docx_body(docx_path: str) -> str:
    if not os.path.isfile(docx_path):
        raise FileNotFoundError(f"فایل Word پیدا نشد: {docx_path}")
    doc = Document(docx_path)
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    body_text = "\n\n".join(paragraphs)
    if not body_text:
        raise ValueError("متن فایل Word خالی است.")
    return body_text


def load_recipients(excel_path: str) -> pd.DataFrame:
    if not os.path.isfile(excel_path):
        raise FileNotFoundError(f"فایل Excel پیدا نشد: {excel_path}")
    df = pd.read_excel(excel_path)
    df.columns = [str(c).strip().lower() for c in df.columns]
    required = {"seller id", "seller name", "email"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"ستون‌های لازم موجود نیستند: {', '.join(sorted(missing))}. ستون‌ها باید شامل seller id, seller name, email باشند.")
    df = df.dropna(subset=["seller id", "email"])
    df["seller id"] = df["seller id"].astype(str).str.strip()
    df["seller name"] = df["seller name"].astype(str).str.strip()
    df["email"] = df["email"].astype(str).map(normalize_email)
    return df


def find_attachment_for_seller(attachments_dir: str, seller_id: str) -> str:
    if not os.path.isdir(attachments_dir):
        return ""
    for name in os.listdir(attachments_dir):
        if name.lower().startswith(seller_id.lower()):
            path = os.path.join(attachments_dir, name)
            if os.path.isfile(path):
                return path
    return ""


def personalize_body(body_text: str, row: dict) -> str:
    text = body_text
    seller_name = str(row.get("seller name", "")).strip()
    seller_id = str(row.get("seller id", "")).strip()
    email = str(row.get("email", "")).strip()
    text = text.replace("{seller_name}", seller_name)
    text = text.replace("{seller_id}", seller_id)
    text = text.replace("{email}", email)
    return text


# ---------------- keyring helpers ----------------

def get_saved_password(username: str):
    if keyring is None:
        return None
    try:
        return keyring.get_password(SERVICE_NAME, username)
    except Exception:
        return None


def save_password(username: str, password: str):
    if keyring is None:
        raise RuntimeError("keyring نصب نیست.")
    keyring.set_password(SERVICE_NAME, username, password)


# ---------------- آدرس ایمیل: اعتبارسنجی و حدس هوشمند ----------------

EMAIL_RE = re.compile(r"^[^@\s,;:<>\\\"]+@[A-Za-z0-9]([A-Za-z0-9\-\.]*[A-Za-z0-9])?\.[A-Za-z]{2,}$")
_HOST_PREFIXES = ("smtp.", "mail.", "mx.", "email.", "webmail.", "exchange.", "outbound.")


def normalize_email(value) -> str:
    """فاصله‌های اضافی، کاراکترهای نامرئی و قالب «نام <ایمیل>» را پاک‌سازی می‌کند."""
    text = "" if value is None else str(value)
    text = text.replace("‌", " ").replace("‏", "").replace("‎", "")
    text = text.replace("\xa0", " ").strip().strip("،,;")
    if "<" in text and ">" in text:
        text = text[text.rfind("<") + 1:text.rfind(">")]
    return text.strip()


def is_valid_email(value) -> bool:
    return bool(EMAIL_RE.match(normalize_email(value)))


def guess_from_address(username: str, server_host: str) -> str:
    """اگر نام کاربری ایمیل کامل نباشد، از روی دامنه‌ی سرور SMTP یک آدرس فرستنده حدس می‌زند."""
    user = normalize_email(username)
    if is_valid_email(user):
        return user
    if not user or "@" in user:
        return ""
    host = (server_host or "").strip().lower().rstrip(".")
    for prefix in _HOST_PREFIXES:
        if host.startswith(prefix):
            host = host[len(prefix):]
            break
    if host and "." in host:
        candidate = f"{user}@{host}"
        return candidate if is_valid_email(candidate) else ""
    return ""


# ---------------- ساخت پیام و ارسال از طریق SMTP ----------------

def build_message(from_addr: str, to_addr: str, subject: str, body: str,
                  attachment_path: str = None, from_name: str = "", reply_to: str = "") -> EmailMessage:
    msg = EmailMessage()
    msg["From"] = formataddr((str(from_name), from_addr)) if from_name else from_addr
    msg["To"] = to_addr
    msg["Subject"] = subject
    if reply_to:
        msg["Reply-To"] = reply_to
    msg["Date"] = formatdate(localtime=True)
    domain = from_addr.split("@", 1)[1] if "@" in from_addr else None
    try:
        msg["Message-ID"] = make_msgid(domain=domain)
    except Exception:
        msg["Message-ID"] = make_msgid()
    msg.set_content(body)
    if attachment_path:
        ctype, _ = mimetypes.guess_type(attachment_path)
        maintype, subtype = (ctype or "application/octet-stream").split("/", 1)
        with open(attachment_path, "rb") as f:
            data = f.read()
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=os.path.basename(attachment_path))
    return msg


SECURITY_STARTTLS = "starttls"
SECURITY_SSL = "ssl"
SECURITY_NONE = "none"

SECURITY_LABELS = {
    SECURITY_STARTTLS: "STARTTLS (پورت ۵۸۷)",
    SECURITY_SSL: "SSL/TLS (پورت ۴۶۵)",
    SECURITY_NONE: "بدون رمزنگاری",
}
SECURITY_VALUES = {v: k for k, v in SECURITY_LABELS.items()}


class SmtpSession:
    """یک اتصال SMTP که بین همه‌ی گیرنده‌ها به اشتراک گذاشته می‌شود و در صورت قطع شدن، دوباره وصل می‌شود."""

    def __init__(self, host: str, port: int, username: str, password: str,
                 security: str = SECURITY_STARTTLS, timeout: int = 60):
        self.host = host
        self.port = port
        self.username = username
        self.password = password
        self.security = security
        self.timeout = timeout
        self.server = None

    def connect(self):
        self.close()
        context = ssl.create_default_context()
        if self.security == SECURITY_SSL:
            server = smtplib.SMTP_SSL(self.host, self.port, timeout=self.timeout, context=context)
            server.ehlo()
        else:
            server = smtplib.SMTP(self.host, self.port, timeout=self.timeout)
            server.ehlo()
            if self.security == SECURITY_STARTTLS:
                server.starttls(context=context)
                server.ehlo()
        if self.username and self.password:
            server.login(self.username, self.password)
        self.server = server

    def _is_alive(self) -> bool:
        if self.server is None:
            return False
        try:
            code, _ = self.server.noop()
            return code == 250
        except Exception:
            return False

    def send(self, msg: EmailMessage, from_addr: str, to_addr: str):
        if not self._is_alive():
            self.connect()
        self.server.send_message(msg, from_addr=from_addr, to_addrs=[to_addr])

    def close(self):
        if self.server is not None:
            try:
                self.server.quit()
            except Exception:
                pass
        self.server = None

    def __enter__(self):
        self.connect()
        return self

    def __exit__(self, exc_type, exc, tb):
        self.close()
        return False


def send_via_smtp(server_host: str, server_port: int, username: str, password: str, msg: EmailMessage,
                  use_tls: bool = True, timeout: int = 60, from_addr: str = None, to_addr: str = None):
    """ارسال تک‌ایمیلی (برای استفاده‌های ساده و سازگاری با نسخه‌های قبلی)."""
    security = SECURITY_STARTTLS if use_tls else SECURITY_SSL
    with SmtpSession(server_host, server_port, username, password, security, timeout) as session:
        session.send(msg, from_addr or msg["From"], to_addr or msg["To"])


# ---------------- ترجمه‌ی خطاهای SMTP به زبان آدمیزاد ----------------

def _decode(value) -> str:
    if isinstance(value, bytes):
        try:
            return value.decode("utf-8", "replace")
        except Exception:
            return str(value)
    return str(value)


def describe_smtp_error(err: Exception, from_addr: str = "", to_addr: str = ""):
    """پیام فارسی + راهنمای رفع خطا برمی‌گرداند و مشخص می‌کند آیا خطا برای همه‌ی گیرنده‌ها تکرار می‌شود یا نه.

    خروجی: (متن خطا، متن راهنما، آیا خطا کشنده/تکرارشونده است)
    """
    if isinstance(err, smtplib.SMTPAuthenticationError):
        return ("نام کاربری یا رمز عبور توسط سرور پذیرفته نشد.",
                "نام کاربری و رمز SMTP را بررسی کنید. در سرورهای سازمانی معمولاً نام کاربری همان آدرس ایمیل کامل است.",
                True)

    if isinstance(err, smtplib.SMTPSenderRefused):
        sender = _decode(getattr(err, "sender", from_addr) or from_addr)
        code = getattr(err, "smtp_code", "")
        if is_valid_email(sender):
            hint = ("سرور اجازه‌ی ارسال از این آدرس را نمی‌دهد. معمولاً آدرس فرستنده باید دقیقاً همان حساب "
                    "SMTP باشد که با آن وارد شده‌اید یا دسترسی Send As داشته باشد.")
        else:
            hint = ("آدرس فرستنده باید یک ایمیل کامل باشد (مثل name@company.com)، نه فقط نام کاربری. "
                    "آن را در فیلد «آدرس فرستنده» تصحیح کنید.")
        return (f"سرور آدرس فرستنده «{sender}» را نپذیرفت (کد {code}).", hint, True)

    if isinstance(err, smtplib.SMTPRecipientsRefused):
        recipients = getattr(err, "recipients", {}) or {}
        detail = ""
        for addr, (code, text) in recipients.items():
            detail = f"{addr} (کد {code}: {_decode(text)})"
            break
        return (f"سرور آدرس گیرنده را نپذیرفت: {detail or to_addr}",
                "آدرس ایمیل این ردیف از فایل Excel را بررسی کنید.",
                False)

    if isinstance(err, (smtplib.SMTPHeloError, smtplib.SMTPNotSupportedError)):
        return (f"سرور SMTP این درخواست را پشتیبانی نمی‌کند: {err}",
                "نوع رمزنگاری (STARTTLS / SSL) و پورت را با تنظیمات سرور هماهنگ کنید.",
                True)

    if isinstance(err, ssl.SSLError):
        return (f"خطای رمزنگاری در ارتباط با سرور: {err}",
                "احتمالاً پورت و نوع رمزنگاری با هم نمی‌خوانند. برای پورت ۵۸۷ از STARTTLS و برای ۴۶۵ از SSL/TLS استفاده کنید.",
                True)

    if isinstance(err, (smtplib.SMTPConnectError, socket.timeout, socket.gaierror, ConnectionError, OSError)) \
            and not isinstance(err, smtplib.SMTPResponseException):
        return (f"اتصال به سرور برقرار نشد: {err}",
                "آدرس سرور، پورت، اینترنت و VPN/فایروال را بررسی کنید.",
                False)

    if isinstance(err, smtplib.SMTPServerDisconnected):
        return ("اتصال به سرور قطع شد.",
                "برنامه به‌صورت خودکار دوباره وصل می‌شود؛ در صورت تکرار، تاخیر بین ایمیل‌ها را افزایش دهید.",
                False)

    if isinstance(err, smtplib.SMTPResponseException):
        code = getattr(err, "smtp_code", 0)
        text = _decode(getattr(err, "smtp_error", err))
        if code == 421:
            return (f"سرور موقتاً ارسال را محدود کرده است (کد {code}: {text}).",
                    "تاخیر بین ایمیل‌ها را بیشتر کنید و بعداً دوباره تلاش کنید.",
                    False)
        if code in (530, 535):
            return (f"سرور نیاز به احراز هویت معتبر دارد (کد {code}: {text}).",
                    "نام کاربری و رمز عبور را بررسی کنید.",
                    True)
        if code == 552:
            return (f"حجم پیام یا اتچمنت بیش از حد مجاز است (کد {code}: {text}).",
                    "حجم فایل پیوست را کاهش دهید.",
                    False)
        return (f"سرور پیام را نپذیرفت (کد {code}: {text}).", "", False)

    return (f"خطای پیش‌بینی‌نشده: {err}", "", False)


# ---------------- پالت طراحی (سبک اپل) ----------------

COLOR_BG = ("#F2F2F7", "#171719")
COLOR_CARD = ("#FFFFFF", "#242426")
COLOR_CARD_BORDER = ("#E3E3E8", "#343436")
COLOR_SURFACE = ("#F7F7FA", "#2C2C2E")
COLOR_TEXT = ("#1D1D1F", "#F5F5F7")
COLOR_TEXT_MUTED = ("#6E6E73", "#98989D")
COLOR_ACCENT = ("#007AFF", "#0A84FF")
COLOR_ACCENT_HOVER = ("#0066D6", "#3AA0FF")
COLOR_ACCENT_SOFT = ("#E8F1FF", "#0B2545")
COLOR_SUCCESS = ("#1E9E4A", "#30D158")
COLOR_WARNING = ("#B26A00", "#FFD60A")
COLOR_DANGER = ("#D7362B", "#FF453A")
COLOR_DANGER_HOVER = ("#B92A21", "#FF6961")
COLOR_LOG_BG = ("#FBFBFD", "#1E1E20")
COLOR_HOVER_SOFT = ("#EDEDF2", "#2F2F31")

LOG_COLORS = {
    "info": ("#3C3C43", "#D8D8DC"),
    "ok": ("#1E9E4A", "#30D158"),
    "warn": ("#B26A00", "#FFD60A"),
    "error": ("#D7362B", "#FF453A"),
    "muted": ("#8A8A8E", "#8A8A8E"),
}


def font(size=13, weight="normal"):
    return ctk.CTkFont(family=FONT_FAMILY, size=size, weight=weight)


class Card(ctk.CTkFrame):
    """یک بخش کارت‌مانند با عنوان، مطابق زبان طراحی macOS."""

    def __init__(self, parent, title: str, subtitle: str = ""):
        super().__init__(parent, corner_radius=16, fg_color=COLOR_CARD,
                         border_width=1, border_color=COLOR_CARD_BORDER)
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=18, pady=(16, 4))
        ctk.CTkLabel(header, text=title, font=font(16, "bold"),
                     text_color=COLOR_TEXT, anchor="e", justify="right").pack(fill="x")
        if subtitle:
            ctk.CTkLabel(header, text=subtitle, font=font(12),
                         text_color=COLOR_TEXT_MUTED, anchor="e", justify="right").pack(fill="x", pady=(2, 0))
        self.body = ctk.CTkFrame(self, fg_color="transparent")
        self.body.pack(fill="both", expand=True, padx=18, pady=(4, 16))


class StatChip(ctk.CTkFrame):
    """نشانگر عددی کوچک برای نمایش زنده‌ی وضعیت ارسال."""

    def __init__(self, parent, title: str, color=COLOR_TEXT):
        super().__init__(parent, corner_radius=12, fg_color=COLOR_SURFACE,
                         border_width=1, border_color=COLOR_CARD_BORDER)
        self.value_label = ctk.CTkLabel(self, text="۰", font=font(18, "bold"), text_color=color)
        self.value_label.pack(padx=16, pady=(8, 0))
        ctk.CTkLabel(self, text=title, font=font(11), text_color=COLOR_TEXT_MUTED).pack(padx=16, pady=(0, 8))

    def set(self, value):
        self.value_label.configure(text=to_persian_digits(value))


PERSIAN_DIGITS = str.maketrans("0123456789", "۰۱۲۳۴۵۶۷۸۹")


def to_persian_digits(value) -> str:
    return str(value).translate(PERSIAN_DIGITS)


MODE_LABELS = {1: "بدون اتچمنت", 2: "اتچمنت مشترک", 3: "اتچمنت اختصاصی"}
MODE_VALUES = {v: k for k, v in MODE_LABELS.items()}

APPEARANCE_LABELS = {"system": "سیستم", "light": "روشن", "dark": "تیره"}
APPEARANCE_VALUES = {v: k for k, v in APPEARANCE_LABELS.items()}

TAB_CONTENT = "۱ · محتوا و گیرندگان"
TAB_ACCOUNT = "۲ · حساب و ارسال"
TAB_LOG = "۳ · گزارش"


class EmailSenderApp(ctk.CTk):
    def __init__(self):
        super().__init__(fg_color=COLOR_BG)

        settings = load_settings()
        self._appearance = settings.get("appearance", "system")
        ctk.set_appearance_mode(self._appearance)

        self.title(f"{APP_NAME} — ارسال ایمیل گروهی")
        self.geometry("1000x900")
        self.minsize(900, 700)

        try:
            self.iconbitmap(resource_path(os.path.join("assets", "app_icon.ico")))
        except Exception:
            pass

        # متغیرهای محتوا
        self.docx_path = tk.StringVar()
        self.excel_path = tk.StringVar()
        self.subject = tk.StringVar(value=settings.get("subject", ""))
        self.mode = tk.IntVar(value=settings.get("mode", 1))
        self.global_attachment = tk.StringVar()
        self.attachments_dir = tk.StringVar()

        # متغیرهای ارسال (به‌جای Double/IntVar از StringVar استفاده می‌شود تا ورودی نامعتبر برنامه را نشکند)
        self.delay = tk.StringVar(value=str(settings.get("delay", "0")))
        self.dry_run = tk.BooleanVar(value=False)

        # تنظیمات SMTP (رمز عبور هرگز در فایل تنظیمات ذخیره نمی‌شود)
        self.smtp_server = tk.StringVar(value=settings.get("smtp_server", "mail.digikala.com"))
        self.smtp_port = tk.StringVar(value=str(settings.get("smtp_port", 587)))
        self.smtp_user = tk.StringVar(value=settings.get("smtp_user", ""))
        self.smtp_pass = tk.StringVar()
        self.security = tk.StringVar(value=settings.get("security", SECURITY_STARTTLS))
        self.from_addr = tk.StringVar(value=settings.get("from_addr", ""))
        self.from_name = tk.StringVar(value=settings.get("from_name", ""))
        self.save_cred = tk.BooleanVar(value=settings.get("save_cred", False))
        self.use_system_username = tk.BooleanVar(value=settings.get("use_system_username", True))
        self.show_pass = tk.BooleanVar(value=False)

        self._is_sending = False
        self._cancel_event = threading.Event()
        self._failures = []
        self._auto_from = ""

        self._build_ui()
        self._refresh_from_hint()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------- ساخت رابط کاربری ----------------

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._build_header()
        self._build_tabs()
        self._build_footer()

        self._on_mode_change(self.mode_segment.get())
        self._on_security_change(SECURITY_LABELS.get(self.security.get(), SECURITY_LABELS[SECURITY_STARTTLS]))

        # پیش‌نمایش و راهنمای زنده
        self.docx_path.trace_add("write", lambda *a: self._update_docx_preview())
        self.excel_path.trace_add("write", lambda *a: self._update_excel_preview())
        self.smtp_user.trace_add("write", lambda *a: self._refresh_from_hint())
        self.smtp_server.trace_add("write", lambda *a: self._refresh_from_hint())
        self.from_addr.trace_add("write", lambda *a: self._update_from_status())

    def _build_header(self):
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=20, pady=(18, 6))
        header.grid_columnconfigure(1, weight=1)

        appearance = ctk.CTkSegmentedButton(
            header, values=list(APPEARANCE_LABELS.values()), width=190, height=30,
            font=font(12), selected_color=COLOR_ACCENT, selected_hover_color=COLOR_ACCENT_HOVER,
            command=self._on_appearance_change)
        appearance.set(APPEARANCE_LABELS.get(self._appearance, "سیستم"))
        appearance.grid(row=0, column=0, sticky="w")

        titles = ctk.CTkFrame(header, fg_color="transparent")
        titles.grid(row=0, column=1, sticky="ew")
        ctk.CTkLabel(titles, text=f"✉️  {APP_NAME}", font=font(26, "bold"),
                     text_color=COLOR_TEXT, anchor="e", justify="right").pack(fill="x")
        ctk.CTkLabel(titles,
                     text="فایل Word و Excel را انتخاب کنید، تنظیمات حساب را کامل کنید و ارسال را شروع کنید. "
                          "کلیدهای {seller_name}، {seller_id} و {email} در متن جایگزین می‌شوند.",
                     font=font(12), text_color=COLOR_TEXT_MUTED,
                     anchor="e", justify="right", wraplength=760).pack(fill="x", pady=(2, 0))

    def _build_tabs(self):
        self.tabs = ctk.CTkTabview(self, fg_color=COLOR_BG, segmented_button_selected_color=COLOR_ACCENT,
                                   segmented_button_selected_hover_color=COLOR_ACCENT_HOVER,
                                   corner_radius=14, border_width=0)
        self.tabs.grid(row=1, column=0, sticky="nsew", padx=14, pady=(0, 6))
        for name in (TAB_CONTENT, TAB_ACCOUNT, TAB_LOG):
            self.tabs.add(name)
        try:
            self.tabs._segmented_button.configure(font=font(13, "bold"))
        except Exception:
            pass

        self._build_content_tab(self._scroll_area(self.tabs.tab(TAB_CONTENT)))
        self._build_account_tab(self._scroll_area(self.tabs.tab(TAB_ACCOUNT)))
        self._build_log_tab(self.tabs.tab(TAB_LOG))

    def _scroll_area(self, parent):
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        return scroll

    # ----- تب ۱: محتوا و گیرندگان -----

    def _build_content_tab(self, scroll):
        files_card = Card(scroll, "📁 فایل‌های ورودی", "متن ایمیل و لیست گیرنده‌ها")
        files_card.pack(fill="x", pady=(0, 14))

        self._file_picker(files_card.body, "فایل Word (.docx):", self.docx_path,
                          filetypes=[("Word", "*.docx")])
        self.docx_status = self._status_label(files_card.body)

        self._file_picker(files_card.body, "فایل Excel گیرنده‌ها:", self.excel_path,
                          filetypes=[("Excel", "*.xlsx;*.xls")])
        self.excel_status = self._status_label(files_card.body)

        tmpl_row = ctk.CTkFrame(files_card.body, fg_color="transparent")
        tmpl_row.pack(fill="x", pady=(2, 10))
        self._ghost_button(tmpl_row, "📊 دانلود قالب Excel",
                           lambda: self._download_template("recipients_template.xlsx", "قالب-گیرندگان.xlsx",
                                                           [("Excel", "*.xlsx")]), height=32).pack(side="right")
        self._ghost_button(tmpl_row, "📄 دانلود قالب Word",
                           lambda: self._download_template("email_template.docx", "قالب-ایمیل.docx",
                                                           [("Word", "*.docx")]), height=32).pack(side="right", padx=(0, 8))
        self._ghost_button(tmpl_row, "👁 پیش‌نمایش ایمیل اول", self.preview_email,
                           height=32, accent=False).pack(side="left")

        subject_row = self._grid_row(files_card.body)
        ctk.CTkLabel(subject_row, text="موضوع ایمیل:", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        ctk.CTkEntry(subject_row, textvariable=self.subject, height=36, corner_radius=10,
                     justify="right", placeholder_text="مثلاً: اطلاعیه مهم برای فروشندگان").grid(
            row=0, column=1, sticky="ew", padx=8)

        mode_card = Card(scroll, "📎 حالت ارسال اتچمنت")
        mode_card.pack(fill="x", pady=(0, 14))
        self.mode_segment = ctk.CTkSegmentedButton(
            mode_card.body, values=list(MODE_LABELS.values()), height=34,
            selected_color=COLOR_ACCENT, selected_hover_color=COLOR_ACCENT_HOVER,
            font=font(13), command=self._on_mode_change)
        self.mode_segment.set(MODE_LABELS.get(self.mode.get(), "بدون اتچمنت"))
        self.mode_segment.pack(fill="x", pady=(0, 6))
        self.mode_hint = ctk.CTkLabel(mode_card.body, text="", font=font(12),
                                      text_color=COLOR_TEXT_MUTED, anchor="e", justify="right")
        self.mode_hint.pack(fill="x", pady=(0, 6))

        self.global_attachment_row = self._file_picker(
            mode_card.body, "اتچمنت مشترک:", self.global_attachment,
            filetypes=[("All files", "*.*")], pack_now=False)
        self.attachments_dir_row = self._dir_picker(
            mode_card.body, "پوشه اتچمنت‌های اختصاصی:", self.attachments_dir, pack_now=False)

    # ----- تب ۲: حساب و ارسال -----

    def _build_account_tab(self, scroll):
        server_card = Card(scroll, "🔐 اتصال به سرور SMTP", "این اطلاعات را از تیم IT سازمان خود بگیرید")
        server_card.pack(fill="x", pady=(0, 14))

        row = self._grid_row(server_card.body)
        ctk.CTkLabel(row, text="سرور SMTP:", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        ctk.CTkEntry(row, textvariable=self.smtp_server, height=36, corner_radius=10,
                     justify="right", placeholder_text="mail.company.com").grid(row=0, column=1, sticky="ew", padx=8)
        port_box = ctk.CTkFrame(row, fg_color="transparent")
        port_box.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(port_box, text="پورت:", font=font(13), text_color=COLOR_TEXT).pack(side="left", padx=(0, 6))
        ctk.CTkEntry(port_box, textvariable=self.smtp_port, height=36, width=80,
                     corner_radius=10, justify="center").pack(side="left")

        sec_row = self._grid_row(server_card.body)
        ctk.CTkLabel(sec_row, text="نوع رمزنگاری:", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        self.security_menu = ctk.CTkOptionMenu(
            sec_row, values=list(SECURITY_LABELS.values()), height=36, corner_radius=10,
            font=font(13), fg_color=COLOR_SURFACE, button_color=COLOR_SURFACE,
            button_hover_color=COLOR_HOVER_SOFT, text_color=COLOR_TEXT,
            dropdown_font=font(12), command=self._on_security_change)
        self.security_menu.set(SECURITY_LABELS.get(self.security.get(), SECURITY_LABELS[SECURITY_STARTTLS]))
        self.security_menu.grid(row=0, column=1, sticky="ew", padx=8)

        cred_row = self._grid_row(server_card.body)
        ctk.CTkLabel(cred_row, text="نام کاربری:", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        ctk.CTkEntry(cred_row, textvariable=self.smtp_user, height=36, corner_radius=10,
                     justify="right", placeholder_text="نام کاربری یا ایمیل کامل").grid(row=0, column=1, sticky="ew", padx=8)

        pass_row = self._grid_row(server_card.body)
        ctk.CTkLabel(pass_row, text="رمز عبور:", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        self.pass_entry = ctk.CTkEntry(pass_row, textvariable=self.smtp_pass, show="●", height=36,
                                       corner_radius=10, justify="right")
        self.pass_entry.grid(row=0, column=1, sticky="ew", padx=8)
        self.pass_toggle = ctk.CTkButton(pass_row, text="👁", width=44, height=36, corner_radius=10,
                                         font=font(13), fg_color="transparent", border_width=1,
                                         border_color=COLOR_CARD_BORDER, text_color=COLOR_TEXT,
                                         hover_color=COLOR_HOVER_SOFT, command=self._toggle_password)
        self.pass_toggle.grid(row=0, column=0, sticky="w")

        switches = ctk.CTkFrame(server_card.body, fg_color="transparent")
        switches.pack(fill="x", pady=(10, 0))
        self._switch(switches, "در صورت خالی بودن نام کاربری، از نام کاربری ویندوز استفاده شود", self.use_system_username)
        self._switch(switches, "ذخیره امن رمز عبور (Windows Credential Manager)", self.save_cred)

        sender_card = Card(scroll, "🪪 هویت فرستنده",
                           "آدرس فرستنده باید یک ایمیل کامل باشد؛ نام کاربری تنها کافی نیست.")
        sender_card.pack(fill="x", pady=(0, 14))

        from_row = self._grid_row(sender_card.body)
        ctk.CTkLabel(from_row, text="آدرس فرستنده (From):", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        ctk.CTkEntry(from_row, textvariable=self.from_addr, height=36, corner_radius=10,
                     justify="left", placeholder_text="name@company.com").grid(row=0, column=1, sticky="ew", padx=8)
        self._ghost_button(from_row, "پیشنهاد خودکار", self._apply_suggested_from,
                           height=36, width=120).grid(row=0, column=0, sticky="w")
        self.from_status = self._status_label(sender_card.body)

        name_row = self._grid_row(sender_card.body)
        ctk.CTkLabel(name_row, text="نام نمایشی:", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        ctk.CTkEntry(name_row, textvariable=self.from_name, height=36, corner_radius=10,
                     justify="right", placeholder_text="مثلاً: تیم فروشندگان دیجی‌کالا").grid(
            row=0, column=1, sticky="ew", padx=8)

        send_card = Card(scroll, "⚙️ تنظیمات ارسال")
        send_card.pack(fill="x", pady=(0, 14))
        self._switch(send_card.body, "🧪 Dry Run (فقط شبیه‌سازی، بدون ارسال واقعی)", self.dry_run)

        delay_row = self._grid_row(send_card.body)
        ctk.CTkLabel(delay_row, text="تاخیر بین ایمیل‌ها (ثانیه):", font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        delay_box = ctk.CTkFrame(delay_row, fg_color="transparent")
        delay_box.grid(row=0, column=1, sticky="ew", padx=8)
        ctk.CTkEntry(delay_box, textvariable=self.delay, height=36, width=90,
                     corner_radius=10, justify="center").pack(side="right")
        ctk.CTkLabel(delay_box, text="برای سرورهایی که ارسال انبوه را محدود می‌کنند، مقدار ۱ تا ۳ ثانیه مناسب است.",
                     font=font(12), text_color=COLOR_TEXT_MUTED, anchor="e",
                     justify="right").pack(side="right", padx=8)

        test_row = ctk.CTkFrame(send_card.body, fg_color="transparent")
        test_row.pack(fill="x", pady=(12, 0))
        self.test_btn = ctk.CTkButton(
            test_row, text="🔌 تست اتصال SMTP", height=38, corner_radius=12, font=font(13),
            fg_color="transparent", border_width=1, border_color=COLOR_ACCENT,
            text_color=COLOR_ACCENT, hover_color=COLOR_ACCENT_SOFT, command=self.test_connection)
        self.test_btn.pack(side="right")

    # ----- تب ۳: گزارش -----

    def _build_log_tab(self, parent):
        wrapper = ctk.CTkFrame(parent, fg_color="transparent")
        wrapper.pack(fill="both", expand=True, padx=4, pady=4)

        toolbar = ctk.CTkFrame(wrapper, fg_color="transparent")
        toolbar.pack(fill="x", pady=(0, 8))
        self._ghost_button(toolbar, "🧹 پاک کردن", self.clear_log, height=32, accent=False).pack(side="left")
        self._ghost_button(toolbar, "💾 ذخیره گزارش", self.save_log, height=32, accent=False).pack(side="left", padx=8)
        self._ghost_button(toolbar, "📄 خروجی خطاها (CSV)", self.export_failures, height=32,
                           accent=False).pack(side="left")
        ctk.CTkLabel(toolbar, text="گزارش لحظه‌ای ارسال", font=font(13, "bold"),
                     text_color=COLOR_TEXT, anchor="e").pack(side="right")

        self.log = ctk.CTkTextbox(wrapper, corner_radius=12, fg_color=COLOR_LOG_BG,
                                  border_width=1, border_color=COLOR_CARD_BORDER,
                                  font=ctk.CTkFont(family=FONT_FAMILY, size=12))
        self.log.pack(fill="both", expand=True)
        for name, color in LOG_COLORS.items():
            try:
                self.log.tag_config(name, foreground=color[0] if ctk.get_appearance_mode() == "Light" else color[1])
            except Exception:
                pass
        self.log_line("آماده‌ی ارسال. برای شروع، تب‌های ۱ و ۲ را تکمیل کنید.", "muted")

    # ----- نوار پایینی همیشه‌قابل‌مشاهده -----

    def _build_footer(self):
        footer = ctk.CTkFrame(self, corner_radius=18, fg_color=COLOR_CARD,
                              border_width=1, border_color=COLOR_CARD_BORDER)
        footer.grid(row=2, column=0, sticky="ew", padx=20, pady=(6, 16))
        footer.grid_columnconfigure(1, weight=1)

        stats = ctk.CTkFrame(footer, fg_color="transparent")
        stats.grid(row=0, column=0, sticky="w", padx=(16, 8), pady=14)
        self.chip_total = StatChip(stats, "گیرندگان", COLOR_TEXT)
        self.chip_total.pack(side="left", padx=(0, 8))
        self.chip_sent = StatChip(stats, "موفق", COLOR_SUCCESS)
        self.chip_sent.pack(side="left", padx=(0, 8))
        self.chip_failed = StatChip(stats, "خطا", COLOR_DANGER)
        self.chip_failed.pack(side="left", padx=(0, 8))
        self.chip_skipped = StatChip(stats, "رد شده", COLOR_WARNING)
        self.chip_skipped.pack(side="left")

        middle = ctk.CTkFrame(footer, fg_color="transparent")
        middle.grid(row=0, column=1, sticky="ew", padx=8, pady=14)
        self.progress = ctk.CTkProgressBar(middle, height=8, corner_radius=6, progress_color=COLOR_ACCENT)
        self.progress.set(0)
        self.progress.pack(fill="x", pady=(6, 4))
        self.progress_label = ctk.CTkLabel(middle, text="در انتظار شروع…", font=font(12),
                                           text_color=COLOR_TEXT_MUTED, anchor="e", justify="right")
        self.progress_label.pack(fill="x")

        actions = ctk.CTkFrame(footer, fg_color="transparent")
        actions.grid(row=0, column=2, sticky="e", padx=(8, 16), pady=14)
        self.send_btn = ctk.CTkButton(
            actions, text="🚀 شروع ارسال", height=44, width=150, corner_radius=14,
            font=font(14, "bold"), fg_color=COLOR_ACCENT, hover_color=COLOR_ACCENT_HOVER,
            command=self.start_sending)
        self.send_btn.pack(side="right")
        self.stop_btn = ctk.CTkButton(
            actions, text="⏹ توقف", height=44, width=100, corner_radius=14, font=font(13),
            fg_color="transparent", border_width=1, border_color=COLOR_DANGER,
            text_color=COLOR_DANGER, hover_color=COLOR_HOVER_SOFT,
            state="disabled", command=self.request_cancel)
        self.stop_btn.pack(side="right", padx=(0, 10))

        brand = ctk.CTkFrame(footer, fg_color="transparent")
        brand.grid(row=1, column=0, columnspan=3, sticky="ew", padx=16, pady=(0, 10))
        ctk.CTkLabel(brand, text=BRAND_LINE, font=font(12, "bold"),
                     text_color=COLOR_TEXT_MUTED).pack(side="right")
        ctk.CTkLabel(brand, text=f"نسخه {to_persian_digits(APP_VERSION)}", font=font(11),
                     text_color=COLOR_TEXT_MUTED).pack(side="left")

    # ---------------- ویجت‌های کمکی ----------------

    def _grid_row(self, parent):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", pady=5)
        row.grid_columnconfigure(1, weight=1)
        return row

    def _status_label(self, parent):
        label = ctk.CTkLabel(parent, text="", font=font(12), anchor="e",
                             justify="right", text_color=COLOR_TEXT_MUTED)
        label.pack(fill="x", pady=(0, 6))
        return label

    def _ghost_button(self, parent, text, command, height=34, width=140, accent=True):
        return ctk.CTkButton(
            parent, text=text, height=height, width=width, corner_radius=10, font=font(12),
            fg_color="transparent", border_width=1,
            border_color=COLOR_ACCENT if accent else COLOR_CARD_BORDER,
            text_color=COLOR_ACCENT if accent else COLOR_TEXT,
            hover_color=COLOR_ACCENT_SOFT if accent else COLOR_HOVER_SOFT,
            command=command)

    def _switch(self, parent, text, variable):
        sw = ctk.CTkSwitch(parent, text=text, variable=variable, font=font(13),
                           text_color=COLOR_TEXT, progress_color=COLOR_ACCENT,
                           onvalue=True, offvalue=False)
        sw.pack(anchor="e", pady=4)
        return sw

    def _file_picker(self, parent, label, var, filetypes, pack_now=True):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.grid_columnconfigure(1, weight=1)
        ctk.CTkButton(row, text="انتخاب...", width=96, height=36, corner_radius=10, font=font(13),
                      fg_color="transparent", border_width=1, border_color=COLOR_CARD_BORDER,
                      text_color=COLOR_TEXT, hover_color=COLOR_HOVER_SOFT,
                      command=lambda: self._choose_file(var, filetypes)).grid(row=0, column=0, sticky="w")
        ctk.CTkEntry(row, textvariable=var, height=36, corner_radius=10,
                     justify="right").grid(row=0, column=1, sticky="ew", padx=8)
        ctk.CTkLabel(row, text=label, font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        if pack_now:
            row.pack(fill="x", pady=5)
        return row

    def _dir_picker(self, parent, label, var, pack_now=True):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.grid_columnconfigure(1, weight=1)
        ctk.CTkButton(row, text="انتخاب...", width=96, height=36, corner_radius=10, font=font(13),
                      fg_color="transparent", border_width=1, border_color=COLOR_CARD_BORDER,
                      text_color=COLOR_TEXT, hover_color=COLOR_HOVER_SOFT,
                      command=lambda: self._choose_dir(var)).grid(row=0, column=0, sticky="w")
        ctk.CTkEntry(row, textvariable=var, height=36, corner_radius=10,
                     justify="right").grid(row=0, column=1, sticky="ew", padx=8)
        ctk.CTkLabel(row, text=label, font=font(13), text_color=COLOR_TEXT,
                     width=170, anchor="e").grid(row=0, column=2, sticky="e", padx=(8, 0))
        if pack_now:
            row.pack(fill="x", pady=5)
        return row

    def _choose_file(self, var, filetypes):
        path = filedialog.askopenfilename(title="انتخاب فایل", filetypes=filetypes)
        if path:
            var.set(path)

    def _choose_dir(self, var):
        path = filedialog.askdirectory(title="انتخاب پوشه")
        if path:
            var.set(path)

    def _toggle_password(self):
        self.show_pass.set(not self.show_pass.get())
        self.pass_entry.configure(show="" if self.show_pass.get() else "●")
        self.pass_toggle.configure(text="🙈" if self.show_pass.get() else "👁")

    def _on_appearance_change(self, label):
        self._appearance = APPEARANCE_VALUES.get(label, "system")
        ctk.set_appearance_mode(self._appearance)
        is_light = ctk.get_appearance_mode() == "Light"
        for name, color in LOG_COLORS.items():
            try:
                self.log.tag_config(name, foreground=color[0] if is_light else color[1])
            except Exception:
                pass

    def _on_security_change(self, label):
        self.security.set(SECURITY_VALUES.get(label, SECURITY_STARTTLS))
        current_port = self.smtp_port.get().strip()
        if current_port in ("", "25", "465", "587"):
            self.smtp_port.set({SECURITY_SSL: "465", SECURITY_NONE: "25"}.get(self.security.get(), "587"))

    def _on_mode_change(self, selected_value):
        self.mode.set(MODE_VALUES.get(selected_value, 1))
        self.global_attachment_row.pack_forget()
        self.attachments_dir_row.pack_forget()
        hints = {
            1: "فقط متن ایمیل ارسال می‌شود.",
            2: "یک فایل واحد برای همه‌ی گیرنده‌ها پیوست می‌شود.",
            3: "برای هر گیرنده، فایلی که نامش با seller id شروع شود پیوست می‌شود.",
        }
        self.mode_hint.configure(text=hints.get(self.mode.get(), ""))
        if self.mode.get() == 2:
            self.global_attachment_row.pack(fill="x", pady=4)
        elif self.mode.get() == 3:
            self.attachments_dir_row.pack(fill="x", pady=4)

    # ---------------- پیش‌نمایش و اعتبارسنجی زنده ----------------

    def _system_username(self) -> str:
        try:
            return os.getlogin()
        except Exception:
            return os.environ.get("USERNAME") or os.environ.get("USER") or ""

    def _effective_username(self) -> str:
        username = self.smtp_user.get().strip()
        if not username and self.use_system_username.get():
            username = self._system_username()
        return username

    def _refresh_from_hint(self):
        guess = guess_from_address(self._effective_username(), self.smtp_server.get())
        current = self.from_addr.get().strip()
        previous_auto = self._auto_from
        self._auto_from = guess
        if guess and (not current or current == previous_auto):
            self.from_addr.set(guess)
        else:
            self._update_from_status()

    def _apply_suggested_from(self):
        guess = guess_from_address(self._effective_username(), self.smtp_server.get())
        if guess:
            self._auto_from = guess
            self.from_addr.set(guess)
        else:
            messagebox.showinfo(
                "پیشنهاد در دسترس نیست",
                "برای ساخت پیشنهاد، نام کاربری و آدرس سرور SMTP را وارد کنید.\n"
                "در غیر این صورت آدرس ایمیل کامل خود را دستی وارد کنید.")

    def _update_from_status(self):
        value = self.from_addr.get().strip()
        if not value:
            self.from_status.configure(
                text="⚠️ آدرس فرستنده خالی است؛ بدون آن سرور ایمیل‌ها را رد می‌کند.",
                text_color=COLOR_WARNING)
        elif not is_valid_email(value):
            self.from_status.configure(
                text="❌ آدرس فرستنده معتبر نیست. باید یک ایمیل کامل مثل name@company.com باشد.",
                text_color=COLOR_DANGER)
        else:
            self.from_status.configure(text=f"✅ ایمیل‌ها از طرف {value} ارسال می‌شوند.",
                                       text_color=COLOR_SUCCESS)

    def _update_docx_preview(self):
        path = self.docx_path.get()
        if not path:
            self.docx_status.configure(text="")
            return
        if not os.path.isfile(path):
            self.docx_status.configure(text="⚠️ فایل پیدا نشد", text_color=COLOR_DANGER)
            return
        try:
            body = read_docx_body(path)
            preview = body.replace("\n", " ")[:60]
            self.docx_status.configure(text=f"✅ متن ایمیل آماده است: «{preview}…»", text_color=COLOR_SUCCESS)
        except Exception as e:
            self.docx_status.configure(text=f"⚠️ {e}", text_color=COLOR_DANGER)

    def _update_excel_preview(self):
        path = self.excel_path.get()
        if not path:
            self.excel_status.configure(text="")
            self.chip_total.set(0)
            return
        if not os.path.isfile(path):
            self.excel_status.configure(text="⚠️ فایل پیدا نشد", text_color=COLOR_DANGER)
            return
        try:
            df = load_recipients(path)
            invalid = [e for e in df["email"] if not is_valid_email(e)]
            self.chip_total.set(len(df))
            if invalid:
                self.excel_status.configure(
                    text=f"⚠️ {to_persian_digits(len(df))} گیرنده شناسایی شد؛ "
                         f"{to_persian_digits(len(invalid))} آدرس نامعتبر است (مثال: {invalid[0]}).",
                    text_color=COLOR_WARNING)
            else:
                self.excel_status.configure(text=f"✅ {to_persian_digits(len(df))} گیرنده شناسایی شد",
                                            text_color=COLOR_SUCCESS)
        except Exception as e:
            self.chip_total.set(0)
            self.excel_status.configure(text=f"⚠️ {e}", text_color=COLOR_DANGER)

    def preview_email(self):
        if not self.docx_path.get() or not self.excel_path.get():
            messagebox.showinfo("پیش‌نمایش", "برای پیش‌نمایش، ابتدا فایل Word و Excel را انتخاب کنید.")
            return
        try:
            body = read_docx_body(self.docx_path.get())
            df = load_recipients(self.excel_path.get())
            if df.empty:
                messagebox.showinfo("پیش‌نمایش", "فایل Excel هیچ گیرنده‌ی معتبری ندارد.")
                return
            row = df.iloc[0]
            text = personalize_body(body, row)
        except Exception as e:
            messagebox.showerror("خطا", f"ساخت پیش‌نمایش ممکن نشد: {e}")
            return

        win = ctk.CTkToplevel(self)
        win.title("پیش‌نمایش ایمیل اول")
        win.geometry("640x560")
        win.configure(fg_color=COLOR_BG)
        win.transient(self)
        after_id = win.after(220, lambda: win.grab_set())
        win.protocol("WM_DELETE_WINDOW", lambda: (win.after_cancel(after_id), win.destroy()))

        header = (f"از: {self.from_name.get().strip()} <{self.from_addr.get().strip()}>\n"
                  f"به: {row['email']}\n"
                  f"موضوع: {self.subject.get().strip()}\n"
                  f"{'-' * 50}\n\n")
        box = ctk.CTkTextbox(win, corner_radius=12, fg_color=COLOR_LOG_BG,
                             font=ctk.CTkFont(family=FONT_FAMILY, size=13))
        box.pack(fill="both", expand=True, padx=16, pady=16)
        box.insert("1.0", header + text)
        box.configure(state="disabled")

    # ---------------- گزارش ----------------

    def log_line(self, text, kind="info"):
        stamp = datetime.now().strftime("%H:%M:%S")
        start = self.log.index("end-1c")
        self.log.insert("end", f"[{stamp}] {text}\n")
        try:
            self.log.tag_add(kind, start, self.log.index("end-1c"))
        except Exception:
            pass
        self.log.see("end")

    def clear_log(self):
        self.log.delete("1.0", "end")
        self._failures = []

    def save_log(self):
        content = self.log.get("1.0", "end").strip()
        if not content:
            messagebox.showinfo("گزارش", "گزارشی برای ذخیره وجود ندارد.")
            return
        path = filedialog.asksaveasfilename(
            title="ذخیره گزارش", defaultextension=".txt",
            initialfile=f"گزارش-ارسال-{datetime.now():%Y%m%d-%H%M}.txt",
            filetypes=[("Text", "*.txt")])
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8-sig") as f:
                f.write(content)
            messagebox.showinfo("ذخیره شد", f"گزارش ذخیره شد:\n{path}")
        except Exception as e:
            messagebox.showerror("خطا", f"ذخیره گزارش ناموفق بود: {e}")

    def export_failures(self):
        if not self._failures:
            messagebox.showinfo("خروجی خطاها", "خطایی برای خروجی گرفتن ثبت نشده است.")
            return
        path = filedialog.asksaveasfilename(
            title="ذخیره لیست خطاها", defaultextension=".csv",
            initialfile=f"خطاهای-ارسال-{datetime.now():%Y%m%d-%H%M}.csv",
            filetypes=[("CSV", "*.csv")])
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f)
                writer.writerow(["email", "seller id", "reason"])
                writer.writerows(self._failures)
            messagebox.showinfo("ذخیره شد", f"لیست خطاها ذخیره شد:\n{path}")
        except Exception as e:
            messagebox.showerror("خطا", f"ذخیره لیست خطاها ناموفق بود: {e}")

    def set_progress(self, done, total):
        fraction = (done / total) if total else 0.0
        self.progress.set(max(0.0, min(1.0, fraction)))
        self.progress_label.configure(
            text=f"{to_persian_digits(done)} از {to_persian_digits(total)} پردازش شد" if total else "در انتظار شروع…")

    def _set_stats(self, sent=None, failed=None, skipped=None, total=None):
        if total is not None:
            self.chip_total.set(total)
        if sent is not None:
            self.chip_sent.set(sent)
        if failed is not None:
            self.chip_failed.set(failed)
        if skipped is not None:
            self.chip_skipped.set(skipped)

    def _ui(self, func, *args, **kwargs):
        """اجرای امن یک تابع روی نخ رابط کاربری."""
        self.after(0, lambda: func(*args, **kwargs))

    # ---------------- اعتبارسنجی ----------------

    def _lookup_credentials(self):
        """نام کاربری/رمز را از فیلدها، نام‌کاربری سیستم و Credential Manager تعیین می‌کند (بدون ارسال خطا)."""
        username = self.smtp_user.get().strip()
        info_lines = []
        if not username and self.use_system_username.get():
            username = self._system_username()
            if username:
                info_lines.append(f"نام کاربری سیستم استفاده شد: {username}")

        saved_pass = get_saved_password(username) if username else None
        if saved_pass:
            password = saved_pass
            info_lines.append("رمز از Windows Credential Manager خوانده شد.")
        else:
            password = self.smtp_pass.get().strip()

        return username, password, saved_pass, info_lines

    def _parse_port(self):
        try:
            port = int(str(self.smtp_port.get()).strip())
        except Exception:
            return None
        return port if 1 <= port <= 65535 else None

    def _parse_delay(self) -> float:
        try:
            value = float(str(self.delay.get()).strip().replace("٫", "."))
        except Exception:
            return 0.0
        return max(0.0, value)

    def validate_inputs(self):
        if not self.docx_path.get():
            return "فایل Word انتخاب نشده."
        if not self.excel_path.get():
            return "فایل Excel انتخاب نشده."
        if not os.path.isfile(self.docx_path.get()):
            return "مسیر فایل Word نامعتبر است."
        if not os.path.isfile(self.excel_path.get()):
            return "مسیر فایل Excel نامعتبر است."
        if not self.subject.get().strip():
            return "موضوع ایمیل خالی است."
        if self.mode.get() == 2:
            if not self.global_attachment.get():
                return "در حالت «اتچمنت مشترک» باید یک فایل انتخاب شود."
            if not os.path.isfile(self.global_attachment.get()):
                return "مسیر اتچمنت مشترک نامعتبر است."
        if self.mode.get() == 3:
            if not self.attachments_dir.get():
                return "در حالت «اتچمنت اختصاصی» باید پوشه‌ی فایل‌ها انتخاب شود."
            if not os.path.isdir(self.attachments_dir.get()):
                return "مسیر پوشه اتچمنت‌های اختصاصی نامعتبر است."
        if not self.smtp_server.get().strip():
            return "آدرس سرور SMTP وارد نشده است."
        if self._parse_port() is None:
            return "پورت SMTP نامعتبر است (عددی بین ۱ تا ۶۵۵۳۵ وارد کنید)."
        if not self._effective_username():
            return "نام کاربری SMTP وارد نشده و گزینه‌ی استفاده از نام کاربری ویندوز غیرفعال است."
        from_value = self.from_addr.get().strip()
        if not from_value:
            return ("آدرس فرستنده (From) وارد نشده است.\n"
                    "در تب «حساب و ارسال» یک ایمیل کامل مثل name@company.com وارد کنید؛ "
                    "بدون آن سرور همه‌ی ایمیل‌ها را با خطای «Invalid address» رد می‌کند.")
        if not is_valid_email(from_value):
            return (f"آدرس فرستنده «{from_value}» معتبر نیست.\n"
                    "این فیلد باید ایمیل کامل باشد (name@company.com)، نه فقط نام کاربری. "
                    "همین موضوع باعث خطای «(501, 5.1.7 Invalid address)» می‌شود.")
        if self.save_cred.get() and keyring is None:
            return "برای ذخیره رمز باید کتابخانه keyring نصب باشد (pip install keyring)."
        return ""

    # ---------------- تست اتصال ----------------

    def test_connection(self):
        if self._is_sending:
            return
        server_host = self.smtp_server.get().strip()
        if not server_host:
            messagebox.showerror("خطا", "آدرس سرور SMTP وارد نشده است.")
            return
        server_port = self._parse_port()
        if server_port is None:
            messagebox.showerror("خطا", "پورت SMTP نامعتبر است.")
            return
        username, password, _, info_lines = self._lookup_credentials()
        if not username:
            messagebox.showerror("خطا", "نام کاربری SMTP در دسترس نیست.")
            return
        if not password:
            messagebox.showerror("خطا", "رمز SMTP در دسترس نیست. آن را وارد کنید یا رمز ذخیره‌شده‌ای داشته باشید.")
            return
        self.tabs.set(TAB_LOG)
        for line in info_lines:
            self.log_line(line, "muted")
        self.test_btn.configure(state="disabled", text="در حال بررسی…")
        threading.Thread(target=self._test_connection_worker,
                         args=(server_host, server_port, username, password, self.security.get()),
                         daemon=True).start()

    def _test_connection_worker(self, server_host, server_port, username, password, security):
        session = SmtpSession(server_host, server_port, username, password, security, timeout=20)
        try:
            session.connect()
            self._ui(self.log_line, f"✅ اتصال به {server_host}:{server_port} با نام کاربری «{username}» موفق بود.", "ok")
            self._ui(messagebox.showinfo, "اتصال موفق", "اتصال و ورود به سرور SMTP با موفقیت انجام شد.")
        except Exception as e:
            text, hint, _ = describe_smtp_error(e)
            self._ui(self.log_line, f"❌ خطا در اتصال آزمایشی: {text}", "error")
            if hint:
                self._ui(self.log_line, f"↩ راهنما: {hint}", "muted")
            self._ui(messagebox.showerror, "خطا در اتصال", text + (f"\n\n{hint}" if hint else ""))
        finally:
            session.close()
            self._ui(self.test_btn.configure, state="normal", text="🔌 تست اتصال SMTP")

    # ---------------- ارسال ----------------

    def start_sending(self):
        if self._is_sending:
            return
        err = self.validate_inputs()
        if err:
            self.tabs.set(TAB_ACCOUNT if "فرستنده" in err or "SMTP" in err else TAB_CONTENT)
            messagebox.showerror("پیش از ارسال", err)
            return

        try:
            df = load_recipients(self.excel_path.get())
        except Exception as e:
            messagebox.showerror("خطا", f"خواندن فایل Excel ممکن نشد: {e}")
            return

        valid_count = sum(1 for e in df["email"] if is_valid_email(e))
        invalid_count = len(df) - valid_count
        if valid_count == 0:
            messagebox.showerror("خطا", "هیچ آدرس ایمیل معتبری در فایل Excel پیدا نشد.")
            return

        username, password, saved_pass, info_lines = self._lookup_credentials()
        if not username:
            self.tabs.set(TAB_ACCOUNT)
            messagebox.showerror("خطا", "نام کاربری SMTP در دسترس نیست.")
            return
        if not password and not self.dry_run.get():
            self.tabs.set(TAB_ACCOUNT)
            messagebox.showerror("خطا", "رمز SMTP در دسترس نیست. یا آن را وارد کنید یا Dry Run را فعال کنید.")
            return

        summary = (
            f"ارسال به {to_persian_digits(valid_count)} گیرنده انجام می‌شود"
            + (f" ({to_persian_digits(invalid_count)} آدرس نامعتبر رد می‌شود)" if invalid_count else "")
            + ".\n\n"
            f"فرستنده: {self.from_addr.get().strip()}\n"
            f"موضوع: {self.subject.get().strip()}\n"
            f"حالت: {MODE_LABELS.get(self.mode.get())}"
            + ("\n\n🧪 حالت Dry Run فعال است؛ ایمیلی واقعاً ارسال نمی‌شود." if self.dry_run.get() else "")
            + "\n\nشروع شود؟")
        if not messagebox.askyesno("تایید ارسال", summary):
            return

        # همه‌ی مقادیر روی نخ اصلی خوانده می‌شوند؛ Tkinter از نخ‌های دیگر قابل خواندن نیست.
        config = {
            "docx_path": self.docx_path.get(),
            "excel_path": self.excel_path.get(),
            "subject": self.subject.get().strip(),
            "mode": self.mode.get(),
            "global_attachment": self.global_attachment.get(),
            "attachments_dir": self.attachments_dir.get(),
            "host": self.smtp_server.get().strip(),
            "port": self._parse_port(),
            "security": self.security.get(),
            "username": username,
            "password": password,
            "saved_pass": saved_pass,
            "save_cred": self.save_cred.get(),
            "from_addr": self.from_addr.get().strip(),
            "from_name": self.from_name.get().strip(),
            "delay": self._parse_delay(),
            "dry_run": self.dry_run.get(),
        }

        self._is_sending = True
        self._cancel_event.clear()
        self._failures = []
        self.tabs.set(TAB_LOG)
        self.send_btn.configure(state="disabled", text="در حال ارسال…")
        self.stop_btn.configure(state="normal")
        self._set_stats(sent=0, failed=0, skipped=0, total=len(df))
        self.set_progress(0, len(df))
        for line in info_lines:
            self.log_line(line, "muted")
        threading.Thread(target=self._send_worker, args=(config,), daemon=True).start()

    def request_cancel(self):
        if self._is_sending and not self._cancel_event.is_set():
            self._cancel_event.set()
            self.stop_btn.configure(state="disabled", text="در حال توقف…")
            self.log_line("درخواست توقف ثبت شد؛ پس از پایان ایمیل جاری متوقف می‌شود.", "warn")

    def _finish_sending(self):
        self._is_sending = False
        self._cancel_event.clear()
        self.send_btn.configure(state="normal", text="🚀 شروع ارسال")
        self.stop_btn.configure(state="disabled", text="⏹ توقف")

    def _send_worker(self, config):
        try:
            body_text = read_docx_body(config["docx_path"])
            df = load_recipients(config["excel_path"])
        except Exception as e:
            self._ui(self.log_line, f"خطا در خواندن فایل‌ها: {e}", "error")
            self._ui(messagebox.showerror, "خطا", f"خطا در خواندن فایل‌ها: {e}")
            self._ui(self._finish_sending)
            return

        from_addr = config["from_addr"]
        from_name = config["from_name"]
        subject = config["subject"]
        mode = config["mode"]
        delay = config["delay"]
        dry_run = config["dry_run"]

        total = len(df)
        sent = errors = skipped = 0
        aborted_reason = ""
        consecutive_errors = 0
        first_success_saved = False

        self._ui(self.log_line,
                 f"شروع ارسال به {to_persian_digits(total)} گیرنده | فرستنده: {from_addr} | "
                 f"حالت: {MODE_LABELS.get(mode)}" + (" | 🧪 Dry Run" if dry_run else ""), "info")

        session = None
        if not dry_run:
            session = SmtpSession(config["host"], config["port"], config["username"],
                                  config["password"], config["security"])
            try:
                session.connect()
                self._ui(self.log_line, f"اتصال به {config['host']}:{config['port']} برقرار شد.", "ok")
            except Exception as e:
                text, hint, _ = describe_smtp_error(e, from_addr=from_addr)
                self._ui(self.log_line, f"❌ اتصال اولیه برقرار نشد: {text}", "error")
                if hint:
                    self._ui(self.log_line, f"↩ راهنما: {hint}", "muted")
                self._ui(messagebox.showerror, "خطا در اتصال", text + (f"\n\n{hint}" if hint else ""))
                session.close()
                self._ui(self._finish_sending)
                return

        try:
            for idx, (_, row) in enumerate(df.iterrows(), start=1):
                if self._cancel_event.is_set():
                    aborted_reason = "ارسال به درخواست کاربر متوقف شد."
                    break

                to_email = normalize_email(row["email"])
                seller_id = str(row["seller id"]).strip()

                if not is_valid_email(to_email):
                    skipped += 1
                    self._failures.append((to_email, seller_id, "آدرس ایمیل نامعتبر در فایل Excel"))
                    self._ui(self.log_line,
                             f"⏭ رد شد (آدرس نامعتبر): «{to_email or 'خالی'}» | seller id: {seller_id}", "warn")
                    self._ui(self._set_stats, None, None, skipped)
                    self._ui(self.set_progress, idx, total)
                    continue

                attachment_path = None
                if mode == 2:
                    attachment_path = config["global_attachment"]
                elif mode == 3:
                    attachment_path = find_attachment_for_seller(config["attachments_dir"], seller_id)
                    if not attachment_path:
                        self._ui(self.log_line,
                                 f"هشدار: برای seller id «{seller_id}» فایل اختصاصی پیدا نشد؛ بدون اتچمنت ارسال می‌شود.",
                                 "warn")

                try:
                    if dry_run:
                        line = f"[DRY-RUN] به: {to_email} | موضوع: {subject}"
                        if attachment_path:
                            line += f" | اتچمنت: {os.path.basename(attachment_path)}"
                        self._ui(self.log_line, line, "muted")
                    else:
                        msg = build_message(from_addr, to_email, subject,
                                            personalize_body(body_text, row), attachment_path, from_name)
                        session.send(msg, from_addr, to_email)
                        line = f"✅ ارسال شد: {to_email}"
                        if attachment_path:
                            line += f" | اتچمنت: {os.path.basename(attachment_path)}"
                        self._ui(self.log_line, line, "ok")

                        if config["save_cred"] and keyring is not None and not config["saved_pass"] \
                                and not first_success_saved:
                            try:
                                save_password(config["username"], config["password"])
                                first_success_saved = True
                                self._ui(self.log_line, "رمز با موفقیت در Windows Credential Manager ذخیره شد.", "muted")
                            except Exception as e:
                                self._ui(self.log_line, f"خطا در ذخیره رمز: {e}", "warn")

                    sent += 1
                    consecutive_errors = 0
                    self._ui(self._set_stats, sent)
                except Exception as e:
                    errors += 1
                    consecutive_errors += 1
                    text, hint, fatal = describe_smtp_error(e, from_addr=from_addr, to_addr=to_email)
                    self._failures.append((to_email, seller_id, text))
                    self._ui(self.log_line, f"❌ خطا در ارسال به {to_email}: {text}", "error")
                    if hint:
                        self._ui(self.log_line, f"↩ راهنما: {hint}", "muted")
                    self._ui(self._set_stats, None, errors)

                    if fatal:
                        aborted_reason = f"{text}\n{hint}\n\nارسال متوقف شد تا این خطا برای بقیه‌ی گیرنده‌ها تکرار نشود.".strip()
                        break
                    if consecutive_errors >= 8:
                        aborted_reason = ("۸ خطای پیاپی رخ داد؛ ارسال متوقف شد.\n"
                                          "تنظیمات سرور و وضعیت شبکه را بررسی کنید.")
                        break

                self._ui(self.set_progress, idx, total)

                if delay > 0 and not self._cancel_event.is_set():
                    time.sleep(delay)
        finally:
            if session is not None:
                session.close()

        processed = sent + errors + skipped
        self._ui(self.set_progress, processed, total)
        self._ui(self._set_stats, sent, errors, skipped)

        summary = (f"پایان. موفق: {to_persian_digits(sent)} | خطا: {to_persian_digits(errors)} | "
                   f"رد شده: {to_persian_digits(skipped)} | از {to_persian_digits(total)}")
        self._ui(self.log_line, summary, "ok" if errors == 0 and not aborted_reason else "warn")

        if aborted_reason:
            remaining = total - processed
            self._ui(self.log_line, f"⛔ {aborted_reason}", "error")
            if remaining > 0:
                self._ui(self.log_line, f"{to_persian_digits(remaining)} گیرنده ارسال نشدند.", "warn")
            self._ui(messagebox.showwarning, "ارسال ناتمام", f"{aborted_reason}\n\n{summary}")
        else:
            self._ui(messagebox.showinfo, "پایان", f"ارسال کامل شد.\n\n{summary}")

        if errors or skipped:
            self._ui(self.log_line, "برای بررسی دقیق، از دکمه‌ی «خروجی خطاها (CSV)» استفاده کنید.", "muted")

        self._ui(self._finish_sending)

    # ---------------- بستن برنامه ----------------

    def _on_close(self):
        if self._is_sending and not messagebox.askyesno(
                "خروج", "ارسال هنوز در جریان است. مطمئنید می‌خواهید خارج شوید؟"):
            return
        self._cancel_event.set()
        save_settings({
            "smtp_server": self.smtp_server.get(),
            "smtp_port": self.smtp_port.get(),
            "smtp_user": self.smtp_user.get(),
            "security": self.security.get(),
            "from_addr": self.from_addr.get(),
            "from_name": self.from_name.get(),
            "subject": self.subject.get(),
            "delay": self.delay.get(),
            "use_system_username": self.use_system_username.get(),
            "save_cred": self.save_cred.get(),
            "mode": self.mode.get(),
            "appearance": self._appearance,
        })
        self.destroy()


if __name__ == "__main__":
    load_bundled_fonts()
    import atexit
    atexit.register(unload_bundled_fonts)
    app = EmailSenderApp()
    app.mainloop()
