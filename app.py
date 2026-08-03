"""
Mass Mail Sender
================

اپلیکیشن ارسال ایمیل انبوه با رابط کاربری الهام‌گرفته از macOS (CustomTkinter).

قابلیت‌ها (بدون تغییر نسبت به نسخه‌ی اولیه):
- خواندن متن ایمیل از فایل .docx
- خواندن لیست گیرنده‌ها از Excel (ستون‌های: seller id, seller name, email)
- سه حالت اتچمنت: بدون اتچمنت / اتچمنت مشترک / اتچمنت اختصاصی بر اساس seller id
- ارسال از طریق SMTP با STARTTLS (پیش‌فرض: mail.digikala.com:587)
- ذخیره/خواندن رمز عبور از طریق keyring (روی ویندوز: Windows Credential Manager)
- استفاده خودکار از نام کاربری سیستم در صورت خالی بودن فیلد نام کاربری
- حالت Dry Run برای شبیه‌سازی بدون ارسال واقعی

اضافه‌شده در این نسخه:
- فونت اختصاصی شبنم (بدون نیاز به نصب روی ویندوز)
- پیش‌نمایش زنده‌ی فایل Word/Excel (تعداد گیرنده، خطاهای احتمالی)
- دکمه‌ی تست اتصال SMTP بدون ارسال ایمیل واقعی
- دانلود قالب آماده‌ی Word و Excel از داخل برنامه
- به‌خاطرسپاری تنظیمات غیرحساس بین اجراهای مختلف
"""

import os
import sys
import json
import time
import shutil
import ctypes
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk
import pandas as pd
from docx import Document
import smtplib
import ssl
from email.message import EmailMessage
import mimetypes

try:
    import keyring
except Exception:
    keyring = None

APP_NAME = "Mass Mail Sender"
APP_VERSION = "1.0.0"
SERVICE_NAME = "email_sender_smtp_app"

CONFIG_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "MassMailSender")
CONFIG_PATH = os.path.join(CONFIG_DIR, "settings.json")


def resource_path(relative_path: str) -> str:
    """مسیر فایل‌های همراه برنامه را چه در حالت اجرای مستقیم و چه در exe ساخته‌شده با PyInstaller برمی‌گرداند."""
    base_path = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_path, relative_path)


# ---------------- فونت اختصاصی (شبنم) ----------------

FONT_FAMILY = "Shabnam"
_BUNDLED_FONT_FILES = ["Shabnam.ttf", "Shabnam-Medium.ttf", "Shabnam-Bold.ttf", "Shabnam-Light.ttf"]
_loaded_font_paths = []


def load_bundled_fonts():
    """فونت شبنم را به‌صورت خصوصی (بدون نصب روی سیستم) برای این پردازش بار می‌کند (فقط ویندوز)."""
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
    df["email"] = df["email"].astype(str).str.strip()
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


# ---------------- ارسال از طریق SMTP ----------------

def build_message(from_addr: str, to_addr: str, subject: str, body: str, attachment_path: str = None) -> EmailMessage:
    msg = EmailMessage()
    msg["From"] = from_addr
    msg["To"] = to_addr
    msg["Subject"] = subject
    msg.set_content(body)
    if attachment_path:
        ctype, _ = mimetypes.guess_type(attachment_path)
        maintype, subtype = (ctype or "application/octet-stream").split("/", 1)
        with open(attachment_path, "rb") as f:
            data = f.read()
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=os.path.basename(attachment_path))
    return msg


def send_via_smtp(server_host: str, server_port: int, username: str, password: str, msg: EmailMessage, use_tls: bool = True, timeout: int = 60):
    context = ssl.create_default_context()
    if use_tls:
        with smtplib.SMTP(server_host, server_port, timeout=timeout) as server:
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
            server.login(username, password)
            server.send_message(msg)
    else:
        with smtplib.SMTP_SSL(server_host, server_port, timeout=timeout) as server:
            server.login(username, password)
            server.send_message(msg)


# ---------------- پالت طراحی (سبک اپل) ----------------

COLOR_BG = ("#F5F5F7", "#1C1C1E")
COLOR_CARD = ("#FFFFFF", "#2C2C2E")
COLOR_CARD_BORDER = ("#E5E5EA", "#3A3A3C")
COLOR_TEXT = ("#1D1D1F", "#F5F5F7")
COLOR_TEXT_MUTED = ("#6E6E73", "#98989D")
COLOR_ACCENT = ("#007AFF", "#0A84FF")
COLOR_ACCENT_HOVER = ("#0066D6", "#3AA0FF")
COLOR_SUCCESS = ("#34C759", "#30D158")
COLOR_DANGER = ("#FF3B30", "#FF453A")
COLOR_DANGER_HOVER = ("#E0332A", "#FF6961")
COLOR_LOG_BG = ("#FBFBFD", "#232325")


class Card(ctk.CTkFrame):
    """یک بخش کارت‌مانند با عنوان، مطابق زبان طراحی macOS."""

    def __init__(self, parent, title: str, subtitle: str = ""):
        super().__init__(parent, corner_radius=16, fg_color=COLOR_CARD,
                          border_width=1, border_color=COLOR_CARD_BORDER)
        header = ctk.CTkFrame(self, fg_color="transparent")
        header.pack(fill="x", padx=18, pady=(16, 4))
        ctk.CTkLabel(header, text=title, font=ctk.CTkFont(family=FONT_FAMILY, size=16, weight="bold"),
                     text_color=COLOR_TEXT, anchor="e", justify="right").pack(fill="x")
        if subtitle:
            ctk.CTkLabel(header, text=subtitle, font=ctk.CTkFont(family=FONT_FAMILY, size=12),
                         text_color=COLOR_TEXT_MUTED, anchor="e", justify="right").pack(fill="x", pady=(2, 0))
        self.body = ctk.CTkFrame(self, fg_color="transparent")
        self.body.pack(fill="both", expand=True, padx=18, pady=(4, 16))


MODE_LABELS = {1: "بدون اتچمنت", 2: "اتچمنت مشترک", 3: "اتچمنت اختصاصی"}
MODE_VALUES = {v: k for k, v in MODE_LABELS.items()}


class EmailSenderApp(ctk.CTk):
    def __init__(self):
        super().__init__(fg_color=COLOR_BG)
        ctk.set_appearance_mode("system")

        self.title(f"{APP_NAME} — ارسال ایمیل گروهی")
        self.geometry("940x860")
        self.minsize(820, 640)

        try:
            self.iconbitmap(resource_path(os.path.join("assets", "app_icon.ico")))
        except Exception:
            pass

        settings = load_settings()

        # متغیرها
        self.docx_path = tk.StringVar()
        self.excel_path = tk.StringVar()
        self.subject = tk.StringVar()
        self.mode = tk.IntVar(value=settings.get("mode", 1))
        self.global_attachment = tk.StringVar()
        self.attachments_dir = tk.StringVar()
        self.delay = tk.DoubleVar(value=0.0)
        self.dry_run = tk.BooleanVar(value=False)

        # تنظیمات SMTP (بخشی از آن‌ها بین اجراها به خاطر سپرده می‌شود؛ رمز عبور هرگز)
        self.smtp_server = tk.StringVar(value=settings.get("smtp_server", "mail.digikala.com"))
        self.smtp_port = tk.IntVar(value=settings.get("smtp_port", 587))
        self.smtp_user = tk.StringVar(value=settings.get("smtp_user", ""))
        self.smtp_pass = tk.StringVar()
        self.save_cred = tk.BooleanVar(value=settings.get("save_cred", False))
        self.use_system_username = tk.BooleanVar(value=settings.get("use_system_username", True))

        self._is_sending = False

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------- ساخت رابط کاربری ----------------

    def _build_ui(self):
        scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=20, pady=20)

        header = ctk.CTkFrame(scroll, fg_color="transparent")
        header.pack(fill="x", pady=(0, 16))
        ctk.CTkLabel(header, text=f"✉️ {APP_NAME}",
                     font=ctk.CTkFont(family=FONT_FAMILY, size=26, weight="bold"),
                     text_color=COLOR_TEXT, anchor="e", justify="right").pack(fill="x")
        ctk.CTkLabel(header,
                     text="فایل Word، Excel و تنظیمات SMTP را وارد کنید. کلیدهای {seller_name}, {seller_id}, {email} در متن جایگزین می‌شوند.",
                     font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT_MUTED, anchor="e", justify="right", wraplength=860).pack(fill="x", pady=(4, 0))

        # کارت فایل‌ها
        files_card = Card(scroll, "📁 فایل‌های ورودی", "فایل متن ایمیل و لیست گیرنده‌ها")
        files_card.pack(fill="x", pady=(0, 14))

        self._file_picker(files_card.body, "فایل Word (.docx):", self.docx_path, filetypes=[("Word", "*.docx")])
        self.docx_status = ctk.CTkLabel(files_card.body, text="", font=ctk.CTkFont(family=FONT_FAMILY, size=12),
                                         anchor="e", justify="right", text_color=COLOR_TEXT_MUTED)
        self.docx_status.pack(fill="x", pady=(0, 8))

        self._file_picker(files_card.body, "فایل Excel گیرنده‌ها:", self.excel_path, filetypes=[("Excel", "*.xlsx;*.xls")])
        self.excel_status = ctk.CTkLabel(files_card.body, text="", font=ctk.CTkFont(family=FONT_FAMILY, size=12),
                                          anchor="e", justify="right", text_color=COLOR_TEXT_MUTED)
        self.excel_status.pack(fill="x", pady=(0, 8))

        tmpl_row = ctk.CTkFrame(files_card.body, fg_color="transparent")
        tmpl_row.pack(fill="x", pady=(0, 8))
        ctk.CTkButton(tmpl_row, text="📊 دانلود قالب Excel", height=32, corner_radius=10,
                      font=ctk.CTkFont(family=FONT_FAMILY, size=12),
                      fg_color="transparent", border_width=1, border_color=COLOR_ACCENT,
                      text_color=COLOR_ACCENT, hover_color=COLOR_BG,
                      command=lambda: self._download_template(
                          "recipients_template.xlsx", "قالب-گیرندگان.xlsx", [("Excel", "*.xlsx")])).pack(side="right")
        ctk.CTkButton(tmpl_row, text="📄 دانلود قالب Word", height=32, corner_radius=10,
                      font=ctk.CTkFont(family=FONT_FAMILY, size=12),
                      fg_color="transparent", border_width=1, border_color=COLOR_ACCENT,
                      text_color=COLOR_ACCENT, hover_color=COLOR_BG,
                      command=lambda: self._download_template(
                          "email_template.docx", "قالب-ایمیل.docx", [("Word", "*.docx")])).pack(side="right", padx=(0, 8))

        row = ctk.CTkFrame(files_card.body, fg_color="transparent")
        row.pack(fill="x", pady=(8, 0))
        ctk.CTkLabel(row, text="موضوع ایمیل:", font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT).pack(side="right", padx=(8, 0))
        ctk.CTkEntry(row, textvariable=self.subject, height=34, corner_radius=10,
                     justify="right").pack(side="right", fill="x", expand=True, padx=(8, 0))

        # کارت حالت ارسال
        mode_card = Card(scroll, "📎 حالت ارسال اتچمنت")
        mode_card.pack(fill="x", pady=(0, 14))
        self.mode_segment = ctk.CTkSegmentedButton(
            mode_card.body,
            values=["بدون اتچمنت", "اتچمنت مشترک", "اتچمنت اختصاصی"],
            selected_color=COLOR_ACCENT, selected_hover_color=COLOR_ACCENT_HOVER,
            font=ctk.CTkFont(family=FONT_FAMILY, size=13),
            command=self._on_mode_change,
        )
        self.mode_segment.set(MODE_LABELS.get(self.mode.get(), "بدون اتچمنت"))
        self.mode_segment.pack(fill="x", pady=(0, 10))

        self.global_attachment_row = self._file_picker(
            mode_card.body, "اتچمنت مشترک:", self.global_attachment,
            filetypes=[("All files", "*.*")], pack_now=False)
        self.attachments_dir_row = self._dir_picker(
            mode_card.body, "پوشه اتچمنت‌های اختصاصی:", self.attachments_dir, pack_now=False)

        # کارت تنظیمات SMTP
        smtp_card = Card(scroll, "🔐 تنظیمات SMTP")
        smtp_card.pack(fill="x", pady=(0, 14))

        row = ctk.CTkFrame(smtp_card.body, fg_color="transparent")
        row.pack(fill="x", pady=4)
        ctk.CTkLabel(row, text="پورت:", font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT).pack(side="right", padx=(8, 0))
        ctk.CTkEntry(row, textvariable=self.smtp_port, height=34, width=90,
                     corner_radius=10, justify="center").pack(side="right", padx=(8, 0))
        ctk.CTkLabel(row, text="سرور SMTP:", font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT).pack(side="right", padx=(8, 0))
        ctk.CTkEntry(row, textvariable=self.smtp_server, height=34,
                     corner_radius=10, justify="right").pack(side="right", fill="x", expand=True)

        row2 = ctk.CTkFrame(smtp_card.body, fg_color="transparent")
        row2.pack(fill="x", pady=4)
        ctk.CTkLabel(row2, text="رمز عبور:", font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT).pack(side="right", padx=(8, 0))
        ctk.CTkEntry(row2, textvariable=self.smtp_pass, show="●", height=34,
                     corner_radius=10, justify="right").pack(side="right", fill="x", expand=True, padx=(8, 0))
        ctk.CTkLabel(row2, text="نام کاربری:", font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT).pack(side="right", padx=(8, 0))
        ctk.CTkEntry(row2, textvariable=self.smtp_user, height=34,
                     corner_radius=10, justify="right").pack(side="right", fill="x", expand=True)

        row3 = ctk.CTkFrame(smtp_card.body, fg_color="transparent")
        row3.pack(fill="x", pady=(10, 0))
        self._switch(row3, "استفاده از نام کاربری سیستم در صورت خالی بودن فیلد", self.use_system_username)
        self._switch(row3, "ذخیره امن رمز عبور (Windows Credential Manager)", self.save_cred)

        # کارت تنظیمات ارسال
        settings_card = Card(scroll, "⚙️ تنظیمات ارسال")
        settings_card.pack(fill="x", pady=(0, 14))
        top_row = ctk.CTkFrame(settings_card.body, fg_color="transparent")
        top_row.pack(fill="x")
        self._switch(top_row, "🧪 Dry Run (فقط شبیه‌سازی، بدون ارسال واقعی)", self.dry_run)

        delay_row = ctk.CTkFrame(settings_card.body, fg_color="transparent")
        delay_row.pack(fill="x", pady=(10, 0))
        ctk.CTkLabel(delay_row, text="تاخیر بین ایمیل‌ها (ثانیه):", font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT).pack(side="right", padx=(8, 0))
        ctk.CTkEntry(delay_row, textvariable=self.delay, height=34, width=90,
                     corner_radius=10, justify="center").pack(side="right")

        # دکمه‌های اکشن
        btns = ctk.CTkFrame(scroll, fg_color="transparent")
        btns.pack(fill="x", pady=(0, 10))
        self.send_btn = ctk.CTkButton(
            btns, text="🚀 شروع ارسال", height=42, corner_radius=12,
            font=ctk.CTkFont(family=FONT_FAMILY, size=14, weight="bold"),
            fg_color=COLOR_ACCENT, hover_color=COLOR_ACCENT_HOVER,
            command=self.start_sending)
        self.send_btn.pack(side="right", padx=(10, 0))
        self.test_btn = ctk.CTkButton(
            btns, text="🔌 تست اتصال SMTP", height=42, corner_radius=12,
            font=ctk.CTkFont(family=FONT_FAMILY, size=13),
            fg_color="transparent", border_width=1, border_color=COLOR_ACCENT,
            text_color=COLOR_ACCENT, hover_color=COLOR_BG,
            command=self.test_connection)
        self.test_btn.pack(side="right", padx=(10, 0))
        ctk.CTkButton(
            btns, text="خروج", height=42, corner_radius=12, width=100,
            font=ctk.CTkFont(family=FONT_FAMILY, size=14),
            fg_color="transparent", border_width=1, border_color=COLOR_CARD_BORDER,
            text_color=COLOR_TEXT, hover_color=COLOR_BG,
            command=self._on_close).pack(side="left")

        progress_row = ctk.CTkFrame(scroll, fg_color="transparent")
        progress_row.pack(fill="x", pady=(0, 14))
        self.progress = ctk.CTkProgressBar(progress_row, height=8, corner_radius=6,
                                            progress_color=COLOR_ACCENT)
        self.progress.set(0)
        self.progress.pack(fill="x")
        self.progress_label = ctk.CTkLabel(progress_row, text="", font=ctk.CTkFont(family=FONT_FAMILY, size=12),
                                            text_color=COLOR_TEXT_MUTED, anchor="e", justify="right")
        self.progress_label.pack(fill="x", pady=(4, 0))

        # کارت گزارش
        log_card = Card(scroll, "📋 گزارش ارسال")
        log_card.pack(fill="both", expand=True)
        log_header_row = ctk.CTkFrame(log_card.body, fg_color="transparent")
        log_header_row.pack(fill="x", pady=(0, 8))
        ctk.CTkButton(log_header_row, text="پاک کردن گزارش", width=120, height=28, corner_radius=8,
                      font=ctk.CTkFont(family=FONT_FAMILY, size=12),
                      fg_color="transparent", border_width=1, border_color=COLOR_CARD_BORDER,
                      text_color=COLOR_TEXT_MUTED, hover_color=COLOR_BG,
                      command=self.clear_log).pack(side="left")
        self.log = ctk.CTkTextbox(log_card.body, height=220, corner_radius=10,
                                   fg_color=COLOR_LOG_BG, font=ctk.CTkFont(family=FONT_FAMILY, size=12))
        self.log.pack(fill="both", expand=True)

        self._on_mode_change(self.mode_segment.get())

        # پیش‌نمایش زنده فایل‌ها بعد از انتخاب
        self.docx_path.trace_add("write", lambda *args: self._update_docx_preview())
        self.excel_path.trace_add("write", lambda *args: self._update_excel_preview())

    def _switch(self, parent, text, variable):
        sw = ctk.CTkSwitch(parent, text=text, variable=variable,
                            font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                            text_color=COLOR_TEXT, progress_color=COLOR_ACCENT,
                            onvalue=True, offvalue=False)
        sw.pack(anchor="e", pady=4)
        return sw

    def _file_picker(self, parent, label, var, filetypes, pack_now=True):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        ctk.CTkButton(row, text="انتخاب...", width=90, height=34, corner_radius=10,
                      font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                      fg_color="transparent", border_width=1, border_color=COLOR_CARD_BORDER,
                      text_color=COLOR_TEXT, hover_color=COLOR_BG,
                      command=lambda: self._choose_file(var, filetypes)).pack(side="left")
        ctk.CTkEntry(row, textvariable=var, height=34, corner_radius=10,
                     justify="right").pack(side="right", fill="x", expand=True, padx=8)
        ctk.CTkLabel(row, text=label, font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT, width=160, anchor="e").pack(side="right")
        if pack_now:
            row.pack(fill="x", pady=5)
        return row

    def _dir_picker(self, parent, label, var, pack_now=True):
        row = ctk.CTkFrame(parent, fg_color="transparent")
        ctk.CTkButton(row, text="انتخاب...", width=90, height=34, corner_radius=10,
                      font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                      fg_color="transparent", border_width=1, border_color=COLOR_CARD_BORDER,
                      text_color=COLOR_TEXT, hover_color=COLOR_BG,
                      command=lambda: self._choose_dir(var)).pack(side="left")
        ctk.CTkEntry(row, textvariable=var, height=34, corner_radius=10,
                     justify="right").pack(side="right", fill="x", expand=True, padx=8)
        ctk.CTkLabel(row, text=label, font=ctk.CTkFont(family=FONT_FAMILY, size=13),
                     text_color=COLOR_TEXT, width=160, anchor="e").pack(side="right")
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

    def _download_template(self, resource_name, default_name, filetypes):
        src = resource_path(os.path.join("assets", "templates", resource_name))
        if not os.path.isfile(src):
            messagebox.showerror("خطا", "فایل قالب در کنار برنامه پیدا نشد.")
            return
        dest = filedialog.asksaveasfilename(
            title="ذخیره قالب", initialfile=default_name,
            defaultextension=os.path.splitext(default_name)[1], filetypes=filetypes)
        if not dest:
            return
        try:
            shutil.copyfile(src, dest)
            messagebox.showinfo("ذخیره شد", f"قالب با موفقیت ذخیره شد:\n{dest}")
        except Exception as e:
            messagebox.showerror("خطا", f"ذخیره قالب ناموفق بود: {e}")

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
            return
        if not os.path.isfile(path):
            self.excel_status.configure(text="⚠️ فایل پیدا نشد", text_color=COLOR_DANGER)
            return
        try:
            df = load_recipients(path)
            self.excel_status.configure(text=f"✅ {len(df)} گیرنده شناسایی شد", text_color=COLOR_SUCCESS)
        except Exception as e:
            self.excel_status.configure(text=f"⚠️ {e}", text_color=COLOR_DANGER)

    def _on_mode_change(self, selected_value):
        self.mode.set(MODE_VALUES.get(selected_value, 1))
        self.global_attachment_row.pack_forget()
        self.attachments_dir_row.pack_forget()
        if self.mode.get() == 2:
            self.global_attachment_row.pack(fill="x", pady=4)
        elif self.mode.get() == 3:
            self.attachments_dir_row.pack(fill="x", pady=4)

    def log_line(self, text):
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.update_idletasks()

    def clear_log(self):
        self.log.delete("1.0", "end")

    def set_progress(self, done, total):
        fraction = (done / total) if total else 0.0
        self.progress.set(max(0.0, min(1.0, fraction)))
        self.progress_label.configure(text=f"{done} / {total} ارسال شد" if total else "")

    def _lookup_credentials(self):
        """نام کاربری/رمز را از فیلدها، نام‌کاربری سیستم و Credential Manager تعیین می‌کند (بدون ارسال خطا)."""
        username = self.smtp_user.get().strip()
        info_lines = []
        if not username and self.use_system_username.get():
            try:
                username = os.getlogin()
                info_lines.append(f"نام کاربری سیستم استفاده شد: {username}")
            except Exception:
                username = ""

        saved_pass = get_saved_password(username) if username else None
        if saved_pass:
            password = saved_pass
            info_lines.append("رمز از Windows Credential Manager خوانده شد.")
        else:
            password = self.smtp_pass.get().strip()

        return username, password, saved_pass, info_lines

    def validate_inputs(self):
        if not self.docx_path.get():
            return "فایل Word انتخاب نشده."
        if not self.excel_path.get():
            return "فایل Excel انتخاب نشده."
        if not self.subject.get().strip():
            return "موضوع ایمیل خالی است."
        if not os.path.isfile(self.docx_path.get()):
            return "مسیر فایل Word نامعتبر است."
        if not os.path.isfile(self.excel_path.get()):
            return "مسیر فایل Excel نامعتبر است."
        if self.mode.get() == 2:
            if not self.global_attachment.get():
                return "در حالت 2 باید اتچمنت مشترک انتخاب شود."
            if not os.path.isfile(self.global_attachment.get()):
                return "مسیر اتچمنت مشترک نامعتبر است."
        if self.mode.get() == 3:
            if not self.attachments_dir.get():
                return "در حالت 3 باید پوشه اتچمنت‌های اختصاصی انتخاب شود."
            if not os.path.isdir(self.attachments_dir.get()):
                return "مسیر پوشه اتچمنت‌های اختصاصی نامعتبر است."
        if not self.smtp_user.get().strip() and not self.use_system_username.get():
            return "نام کاربری SMTP وارد نشده و گزینه استفاده از نام کاربری سیستم غیرفعال است."
        if self.save_cred.get() and keyring is None:
            return "برای ذخیره رمز باید کتابخانه keyring نصب باشد (pip install keyring)."
        return ""

    def test_connection(self):
        if self._is_sending:
            return
        server_host = self.smtp_server.get().strip()
        try:
            server_port = int(self.smtp_port.get())
        except Exception:
            messagebox.showerror("خطا", "پورت SMTP نامعتبر است.")
            return
        username, password, _, info_lines = self._lookup_credentials()
        if not username:
            messagebox.showerror("خطا", "نام کاربری SMTP در دسترس نیست.")
            return
        if not password:
            messagebox.showerror("خطا", "رمز SMTP در دسترس نیست. آن را وارد کنید یا رمز ذخیره‌شده‌ای داشته باشید.")
            return
        for line in info_lines:
            self.log_line(line)
        self.test_btn.configure(state="disabled", text="در حال بررسی...")
        threading.Thread(target=self._test_connection_worker,
                          args=(server_host, server_port, username, password), daemon=True).start()

    def _test_connection_worker(self, server_host, server_port, username, password):
        try:
            context = ssl.create_default_context()
            with smtplib.SMTP(server_host, server_port, timeout=15) as server:
                server.ehlo()
                server.starttls(context=context)
                server.ehlo()
                server.login(username, password)
            self.after(0, lambda: self.log_line(f"✅ اتصال به {server_host}:{server_port} با نام کاربری «{username}» موفق بود."))
            self.after(0, lambda: messagebox.showinfo("اتصال موفق", "اتصال و ورود به سرور SMTP با موفقیت انجام شد."))
        except Exception as e:
            self.after(0, lambda e=e: self.log_line(f"❌ خطا در اتصال آزمایشی: {e}"))
            self.after(0, lambda e=e: messagebox.showerror("خطا در اتصال", str(e)))
        finally:
            self.after(0, lambda: self.test_btn.configure(state="normal", text="🔌 تست اتصال SMTP"))

    def start_sending(self):
        if self._is_sending:
            return
        err = self.validate_inputs()
        if err:
            messagebox.showerror("خطا", err)
            return
        self._is_sending = True
        self.send_btn.configure(state="disabled", text="در حال ارسال...")
        self.set_progress(0, 0)
        threading.Thread(target=self._send_worker, daemon=True).start()

    def _finish_sending(self):
        self._is_sending = False
        self.send_btn.configure(state="normal", text="🚀 شروع ارسال")

    def _send_worker(self):
        try:
            body_text = read_docx_body(self.docx_path.get())
            df = load_recipients(self.excel_path.get())
        except Exception as e:
            self.after(0, lambda: self.log_line(f"خطا در خواندن فایل‌ها: {e}"))
            self.after(0, lambda: messagebox.showerror("خطا", f"خطا در خواندن فایل‌ها: {e}"))
            self.after(0, self._finish_sending)
            return

        total = len(df)
        sent = 0
        errors = 0
        self.after(0, lambda: self.log_line(f"شروع ارسال ({total} گیرنده)... حالت: {self.mode.get()}"))

        server_host = self.smtp_server.get().strip()
        server_port = int(self.smtp_port.get())
        username, password, saved_pass, info_lines = self._lookup_credentials()
        for line in info_lines:
            self.after(0, lambda l=line: self.log_line(l))

        if not username:
            self.after(0, lambda: self.log_line("نام کاربری SMTP در دسترس نیست."))
            self.after(0, lambda: messagebox.showerror("خطا", "نام کاربری SMTP در دسترس نیست."))
            self.after(0, self._finish_sending)
            return
        if not password and not self.dry_run.get():
            self.after(0, lambda: self.log_line("رمز SMTP در دسترس نیست. یا وارد کنید یا Dry Run را فعال کنید."))
            self.after(0, lambda: messagebox.showerror("خطا", "رمز SMTP در دسترس نیست. یا وارد کنید یا Dry Run را فعال کنید."))
            self.after(0, self._finish_sending)
            return

        use_tls = True
        first_success_saved = False

        for idx, (_, row) in enumerate(df.iterrows(), start=1):
            to_email = row["email"]
            seller_id = row["seller id"]
            personalized_body = personalize_body(body_text, row)

            attachment_path = None
            if self.mode.get() == 2:
                attachment_path = self.global_attachment.get()
            elif self.mode.get() == 3:
                attachment_path = find_attachment_for_seller(self.attachments_dir.get(), seller_id)
                if not attachment_path:
                    self.after(0, lambda sid=seller_id: self.log_line(
                        f"هشدار: برای seller id='{sid}' فایل اختصاصی پیدا نشد؛ بدون اتچمنت ارسال می‌شود."))

            try:
                if self.dry_run.get():
                    msg = f"[DRY-RUN] به: {to_email} | موضوع: {self.subject.get()}"
                    if attachment_path:
                        msg += f" | اتچمنت: {os.path.basename(attachment_path)}"
                    self.after(0, lambda m=msg: self.log_line(m))
                    sent += 1
                else:
                    msg_obj = build_message(username, to_email, self.subject.get(), personalized_body, attachment_path)
                    send_via_smtp(server_host, server_port, username, password, msg_obj, use_tls=use_tls)
                    line = f"ارسال شد: {to_email}" + (f" | اتچمنت: {os.path.basename(attachment_path)}" if attachment_path else "")
                    self.after(0, lambda l=line: self.log_line(l))
                    sent += 1
                    if self.save_cred.get() and keyring is not None and not saved_pass and not first_success_saved:
                        try:
                            save_password(username, password)
                            self.after(0, lambda: self.log_line("رمز با موفقیت در Windows Credential Manager ذخیره شد."))
                            first_success_saved = True
                        except Exception as e:
                            self.after(0, lambda e=e: self.log_line(f"خطا در ذخیره رمز: {e}"))
            except Exception as e:
                errors += 1
                self.after(0, lambda em=to_email, e=e: self.log_line(f"خطا در ارسال به {em}: {e}"))

            self.after(0, lambda i=idx: self.set_progress(i, total))

            if self.delay.get() > 0:
                time.sleep(self.delay.get())

        summary = f"پایان. موفق: {sent} | خطا: {errors} از {total}"
        self.after(0, lambda: self.log_line(summary))
        self.after(0, lambda: messagebox.showinfo("پایان", f"ارسال کامل شد.\nموفق: {sent} | خطا: {errors} از {total}"))
        self.after(0, self._finish_sending)

    def _on_close(self):
        save_settings({
            "smtp_server": self.smtp_server.get(),
            "smtp_port": self.smtp_port.get(),
            "smtp_user": self.smtp_user.get(),
            "use_system_username": self.use_system_username.get(),
            "save_cred": self.save_cred.get(),
            "mode": self.mode.get(),
        })
        self.destroy()


if __name__ == "__main__":
    load_bundled_fonts()
    import atexit
    atexit.register(unload_bundled_fonts)
    app = EmailSenderApp()
    app.mainloop()
