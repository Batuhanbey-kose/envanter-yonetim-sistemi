# -*- coding: utf-8 -*-
import csv
import hashlib
import hmac
import json
import re
import secrets
import shutil
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageTk
except Exception:
    Image = ImageDraw = ImageFilter = ImageFont = ImageTk = None

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
except Exception:
    Workbook = load_workbook = None


APP_TITLE = "EYS Pro - Envanter Yönetim Sistemi"
APP_VERSION = "3.0"
BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "envanter_yonetim_pro.db"
ASSET_DIR = BASE_DIR / "assets"
PBKDF2_ITERATIONS = 180000
LOCK_MINUTES = 5
MAX_FAILED_LOGIN = 5


ASSET_SOURCES = [
    "Wikimedia Commons - Server Room, no known copyright restrictions: "
    "https://commons.wikimedia.org/wiki/File:Server_Room_-_DPLA_-_bcc07e65dc17d8acad1f6f5f1ae9e4a8.jpg",
    "Wikimedia Commons - Lock Icon.svg, public domain simple geometry: "
    "https://commons.wikimedia.org/wiki/File:Lock_Icon.svg",
    "Wikimedia Commons - Padlock.svg, CC0 public domain dedication: "
    "https://commons.wikimedia.org/wiki/File:Padlock.svg",
]


CATEGORIES = [
    ("1", "AĞ VE SİSTEMLER", "", True),
    ("1.1", "NETWORK CİHAZLARI", 30, False),
    ("1.2", "SUNUCU VE YEDEKLEME ÜNİTELERİ", 10, False),
    ("2", "UYGULAMALAR", "", True),
    ("2.1", "KRİTİK VERİ İŞLEYEN UYGULAMALAR", 5, False),
    ("2.2", "KRİTİK VERİ İŞLEMEYEN UYGULAMALAR", 12, False),
    ("2.3", "GELİŞTİRİLEN UYGULAMALAR", 5, False),
    ("3", "TAŞINABİLİR CİHAZ VE ORTAMLAR", "", True),
    ("3.1", "AKILLI TELEFON VE TABLETLER", 50, False),
    ("3.2", "DİZÜSTÜ VE MASAÜSTÜ BİLGİSAYARLAR", 20, False),
    ("4", "NESNELERİN İNTERNETİ (IOT) CİHAZLARI", "", True),
    ("4.1", "GÜVENLİK KAMERALARI", 5, False),
    ("4.2", "ACCESS POINTLER", 20, False),
    ("4.3", "TURNİKE, PDKS", 10, False),
    ("5", "PERSONEL", "", True),
    ("5.1", "ÜST YÖNETİCİLER", 5, False),
    ("5.2", "BİRİM SORUMLULARI", 2, False),
    ("5.3", "KRİTİK KULLANICILAR", 10, False),
    ("5.4", "SON KULLANICILAR", 20, False),
    ("6", "FİZİKSEL MEKANLAR", "", True),
    ("6.1", "ANA MERKEZ SUNUCU ODASI", 1, False),
    ("6.2", "FKM ODASI", 1, False),
    ("6.3", "NETWORK DAĞITIM NOKTALARI", 5, False),
    ("6.4", "CCTV ODASI", 1, False),
    ("6.5", "PERSONEL ODALARI", 50, False),
]


MODULES = {
    "DONANIM": {
        "title": "Donanım Envanteri",
        "accent": "#2563eb",
        "icon": "donanim.png",
        "fields": [
            "Donanım Adı",
            "Donanım Tipi",
            "Seri No",
            "Marka",
            "Model",
            "Stok Durumu",
            "Departman",
            "Varlık Sahibi",
            "Konum",
            "Risk Seviyesi",
            "Açıklama",
        ],
    },
    "YAZILIM": {
        "title": "Yazılım Envanteri",
        "accent": "#7c3aed",
        "icon": "yazilim.png",
        "fields": [
            "Yazılım Adı",
            "Üretici",
            "Versiyon",
            "Satıcı",
            "Satın Alma Fiyatı",
            "Satın Alma Tarihi",
            "Lisans Başlama Tarihi",
            "Lisans Bitiş Tarihi",
            "Lisans Tipi",
            "Departman",
            "Varlık Sorumlusu",
            "Risk Seviyesi",
            "Açıklama",
        ],
    },
    "PERSONEL": {
        "title": "Personel Envanteri",
        "accent": "#0891b2",
        "icon": "personel.png",
        "fields": [
            "Sicil No",
            "Personel Adı",
            "Personel Soyadı",
            "İşe Giriş Tarihi",
            "İşten Çıkış Tarihi",
            "Departman",
            "Görev",
            "Durumu",
            "Risk Seviyesi",
        ],
    },
    "SİSTEM": {
        "title": "Sistem Envanteri",
        "accent": "#16a34a",
        "icon": "sistem.png",
        "fields": [
            "Sistem Adı",
            "Departman",
            "Varlık Sorumlusu",
            "Kritiklik",
            "Yedekleme Durumu",
            "Sistem Açıklaması",
            "Risk Seviyesi",
        ],
    },
    "FİZİKSEL MEKAN": {
        "title": "Fiziksel Mekan Envanteri",
        "accent": "#ea580c",
        "icon": "mekan.png",
        "fields": [
            "Mekan Adı",
            "Departman",
            "Varlık Sorumlusu",
            "Adres/Konum",
            "Güvenlik Durumu",
            "Mekan Açıklaması",
            "Risk Seviyesi",
        ],
    },
}

CHOICES = {
    "Stok Durumu": ["Kullanımda", "Depoda", "Bakımda", "Hurda"],
    "Lisans Tipi": ["Lisanslı", "Lisanssız", "Demo", "Açık Kaynak"],
    "Durumu": ["Aktif", "Pasif", "İzinli", "Ayrıldı"],
    "Risk Seviyesi": ["Düşük", "Orta", "Yüksek", "Kritik"],
    "Kritiklik": ["Düşük", "Orta", "Yüksek", "Kritik"],
    "Yedekleme Durumu": ["Var", "Yok", "Planlandı"],
    "Güvenlik Durumu": ["Kontrollü", "Kamera Var", "Kartlı Geçiş", "Açık Alan"],
}

DATE_FIELDS = {
    "Satın Alma Tarihi",
    "Lisans Başlama Tarihi",
    "Lisans Bitiş Tarihi",
    "İşe Giriş Tarihi",
    "İşten Çıkış Tarihi",
}

ROLE_PERMISSIONS = {
    "Admin": {"crud", "report", "analysis", "import", "export", "security", "backup"},
    "Envanter Sorumlusu": {"crud", "report", "analysis", "import", "export", "backup"},
    "Yönetici": {"report", "analysis", "export"},
}


def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def connect_db():
    return sqlite3.connect(DB_PATH)


def hash_password(password, salt=None):
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt.encode("utf-8"),
        PBKDF2_ITERATIONS,
    ).hex()
    return salt, digest


def verify_password(password, salt, stored_hash):
    if not salt or not stored_hash:
        return False
    _salt, candidate = hash_password(password, salt)
    return hmac.compare_digest(candidate, stored_hash)


def has_permission(user, permission):
    return permission in ROLE_PERMISSIONS.get(user.get("role", ""), set())


def table_columns(cursor, table):
    cursor.execute(f"PRAGMA table_info({table})")
    return {row[1] for row in cursor.fetchall()}


def add_column_if_missing(cursor, table, column, definition):
    if column not in table_columns(cursor, table):
        cursor.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


def log_event(username, action, details=""):
    with connect_db() as conn:
        conn.execute(
            """
            INSERT INTO audit_log (username, action, details, created_at)
            VALUES (?, ?, ?, ?)
            """,
            (username or "system", action, details[:900], now_text()),
        )
        conn.commit()


def init_database():
    with connect_db() as conn:
        cursor = conn.cursor()
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT,
                username TEXT UNIQUE,
                password TEXT,
                role TEXT
            )
            """
        )
        add_column_if_missing(cursor, "users", "password_hash", "TEXT")
        add_column_if_missing(cursor, "users", "salt", "TEXT")
        add_column_if_missing(cursor, "users", "failed_attempts", "INTEGER DEFAULT 0")
        add_column_if_missing(cursor, "users", "locked_until", "TEXT")
        add_column_if_missing(cursor, "users", "last_login", "TEXT")
        add_column_if_missing(cursor, "users", "created_at", "TEXT")

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS categories (
                code TEXT PRIMARY KEY,
                name TEXT NOT NULL,
                target_count TEXT,
                is_group INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS inventory (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                module TEXT NOT NULL,
                group_code TEXT NOT NULL,
                group_name TEXT NOT NULL,
                asset_code TEXT NOT NULL UNIQUE,
                details TEXT NOT NULL,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL,
                action TEXT NOT NULL,
                details TEXT,
                created_at TEXT NOT NULL
            )
            """
        )

        cursor.executemany(
            """
            INSERT OR REPLACE INTO categories (code, name, target_count, is_group)
            VALUES (?, ?, ?, ?)
            """,
            [(code, name, str(count), int(is_group)) for code, name, count, is_group in CATEGORIES],
        )

        cursor.execute("SELECT id, username, password_hash, salt, password FROM users")
        rows = cursor.fetchall()
        if not rows:
            salt, digest = hash_password("1234")
            cursor.execute(
                """
                INSERT INTO users
                (full_name, username, password, role, password_hash, salt, failed_attempts, created_at)
                VALUES (?, ?, ?, ?, ?, ?, 0, ?)
                """,
                ("Sistem Yöneticisi", "admin", "", "Admin", digest, salt, now_text()),
            )
        else:
            for user_id, username, password_hash_value, salt_value, plain_password in rows:
                if not password_hash_value:
                    salt, digest = hash_password(plain_password or "1234")
                    cursor.execute(
                        """
                        UPDATE users
                        SET password_hash = ?, salt = ?, password = '', role = COALESCE(role, 'Admin'),
                            created_at = COALESCE(created_at, ?)
                        WHERE id = ?
                        """,
                        (digest, salt, now_text(), user_id),
                    )
        conn.commit()


def ensure_assets():
    ASSET_DIR.mkdir(exist_ok=True)
    (ASSET_DIR / "GORSEL_KAYNAKLAR.txt").write_text(
        "İnternet kaynakları araştırıldı. Çalışma alanında dış ağ indirmesi engellendiği için "
        "uygulamada kullanılan JPG/PNG görseller yerelde üretildi.\n\n"
        + "\n".join(f"- {source}" for source in ASSET_SOURCES)
        + "\n",
        encoding="utf-8",
    )
    if Image is None:
        return

    def font(size, bold=False):
        candidates = [
            "C:/Windows/Fonts/segoeuib.ttf" if bold else "C:/Windows/Fonts/segoeui.ttf",
            "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        ]
        for item in candidates:
            if Path(item).exists():
                return ImageFont.truetype(item, size)
        return ImageFont.load_default()

    hero = ASSET_DIR / "eys_hero_server_room.jpg"
    if not hero.exists():
        img = Image.new("RGB", (1280, 720), "#08111f")
        draw = ImageDraw.Draw(img)
        for y in range(720):
            ratio = y / 720
            r = int(8 + 12 * ratio)
            g = int(17 + 28 * ratio)
            b = int(31 + 46 * ratio)
            draw.line((0, y, 1280, y), fill=(r, g, b))
        for x in range(60, 1260, 120):
            draw.rounded_rectangle((x, 110, x + 70, 650), radius=10, fill="#101f33", outline="#31455f", width=2)
            for y in range(145, 615, 48):
                draw.rounded_rectangle((x + 12, y, x + 58, y + 18), radius=4, fill="#1d3553")
                draw.ellipse((x + 18, y + 5, x + 26, y + 13), fill="#22c55e")
                draw.ellipse((x + 34, y + 5, x + 42, y + 13), fill="#38bdf8")
        for i in range(0, 1280, 40):
            draw.line((i, 700, 640, 410), fill="#122640", width=1)
        draw.rounded_rectangle((70, 70, 620, 240), radius=24, fill="#0f172acc")
        draw.text((105, 105), "EYS PRO", fill="#ffffff", font=font(54, True))
        draw.text((108, 170), "Güvenli envanter takip paneli", fill="#bfdbfe", font=font(28))
        img = img.filter(ImageFilter.UnsharpMask(radius=1, percent=120))
        img.save(hero, quality=92)

    icon_specs = {
        "donanim.png": ("#2563eb", "HW"),
        "yazilim.png": ("#7c3aed", "SW"),
        "personel.png": ("#0891b2", "ID"),
        "sistem.png": ("#16a34a", "SYS"),
        "mekan.png": ("#ea580c", "LOC"),
        "lock_local.png": ("#334155", "SEC"),
        "report.png": ("#f59e0b", "RPT"),
    }
    for filename, (color, label) in icon_specs.items():
        path = ASSET_DIR / filename
        if path.exists():
            continue
        img = Image.new("RGBA", (160, 160), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        draw.rounded_rectangle((12, 12, 148, 148), radius=32, fill=color)
        draw.rounded_rectangle((30, 38, 130, 122), radius=18, fill="#ffffff22", outline="#ffffff55", width=2)
        draw.text((80, 80), label, fill="white", font=font(34, True), anchor="mm")
        img.save(path)


def fetch_categories(include_groups=False):
    with connect_db() as conn:
        cursor = conn.cursor()
        if include_groups:
            cursor.execute("SELECT code, name, target_count, is_group FROM categories ORDER BY code")
        else:
            cursor.execute(
                "SELECT code, name, target_count, is_group FROM categories WHERE is_group = 0 ORDER BY code"
            )
        return cursor.fetchall()


def category_name_by_code(code):
    with connect_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT name FROM categories WHERE code = ?", (code,))
        row = cursor.fetchone()
        return row[0] if row else ""


def validate_date(value, field_name):
    if not value:
        return True
    try:
        datetime.strptime(value, "%Y-%m-%d")
        return True
    except ValueError:
        messagebox.showwarning("Tarih Formatı", f"{field_name} alanı YYYY-AA-GG formatında olmalıdır.")
        return False


class LoginWindow:
    def __init__(self, root):
        self.root = root
        self.hero_image = None
        self.root.title("EYS Pro Giriş")
        self.root.geometry("920x560")
        self.root.minsize(820, 520)
        self.root.configure(bg="#0f172a")
        self.build()

    def load_hero(self):
        if ImageTk is None:
            return None
        path = ASSET_DIR / "eys_hero_server_room.jpg"
        if not path.exists():
            return None
        image = Image.open(path).resize((520, 560))
        overlay = Image.new("RGBA", image.size, "#02061766")
        image = Image.alpha_composite(image.convert("RGBA"), overlay)
        self.hero_image = ImageTk.PhotoImage(image)
        return self.hero_image

    def build(self):
        left = tk.Frame(self.root, bg="#f8fafc", padx=46, pady=46)
        left.pack(side="left", fill="both", expand=True)
        right = tk.Frame(self.root, bg="#0f172a", width=520)
        right.pack(side="left", fill="both")
        right.pack_propagate(False)

        hero = self.load_hero()
        if hero:
            label = tk.Label(right, image=hero, bd=0)
            label.place(x=0, y=0, relwidth=1, relheight=1)
        tk.Label(right, text="Varlıklar görünür,\nriskler yönetilir.", bg="#000000", fg="white",
                 font=("Segoe UI", 24, "bold"), justify="left").place(x=38, y=370)
        tk.Label(right, text="SQLite + güvenli giriş + raporlama + Excel", bg="#000000", fg="#bfdbfe",
                 font=("Segoe UI", 11)).place(x=40, y=452)

        tk.Label(left, text="EYS PRO", bg="#f8fafc", fg="#0f172a", font=("Segoe UI", 30, "bold")).pack(anchor="w")
        tk.Label(left, text="Envanter Yönetim Sistemi", bg="#f8fafc", fg="#475569", font=("Segoe UI", 13)).pack(anchor="w", pady=(0, 28))

        box = tk.Frame(left, bg="white", padx=22, pady=22, highlightthickness=1, highlightbackground="#e2e8f0")
        box.pack(fill="x")
        tk.Label(box, text="Kullanıcı Adı", bg="white", fg="#334155").pack(anchor="w")
        self.username = tk.Entry(box, font=("Segoe UI", 12), relief="solid", bd=1)
        self.username.pack(fill="x", ipady=8, pady=(5, 14))
        self.username.insert(0, "admin")

        tk.Label(box, text="Şifre", bg="white", fg="#334155").pack(anchor="w")
        self.password = tk.Entry(box, show="*", font=("Segoe UI", 12), relief="solid", bd=1)
        self.password.pack(fill="x", ipady=8, pady=(5, 16))
        self.password.insert(0, "1234")

        tk.Button(box, text="GÜVENLİ GİRİŞ", command=self.login, bg="#2563eb", fg="white",
                  activebackground="#1d4ed8", activeforeground="white", relief="flat",
                  font=("Segoe UI", 11, "bold"), pady=10).pack(fill="x")
        self.message = tk.Label(box, text="", bg="white", fg="#b91c1c", wraplength=310)
        self.message.pack(pady=(12, 0))

        info = "Varsayılan kullanıcı: admin / 1234\nİlk girişten sonra Güvenlik Merkezi'nden şifre değiştirin."
        tk.Label(left, text=info, bg="#f8fafc", fg="#64748b", justify="left").pack(anchor="w", pady=18)
        self.root.bind("<Return>", lambda _event: self.login())

    def login(self):
        username = self.username.get().strip()
        password = self.password.get().strip()
        if not username or not password:
            self.message.config(text="Kullanıcı adı ve şifre zorunludur.")
            return

        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                SELECT id, full_name, username, role, password_hash, salt, failed_attempts, locked_until
                FROM users
                WHERE username = ?
                """,
                (username,),
            )
            row = cursor.fetchone()

            if not row:
                log_event(username, "LOGIN_FAIL", "Bilinmeyen kullanıcı")
                self.message.config(text="Kullanıcı adı veya şifre yanlış.")
                return

            user_id, full_name, user_name, role, password_hash_value, salt, failed, locked_until = row
            if locked_until:
                locked_time = datetime.strptime(locked_until, "%Y-%m-%d %H:%M:%S")
                if locked_time > datetime.now():
                    self.message.config(text=f"Hesap geçici olarak kilitli. Açılış: {locked_until}")
                    log_event(username, "LOGIN_LOCKED", "Kilitli hesaba giriş denemesi")
                    return

            if not verify_password(password, salt, password_hash_value):
                failed = (failed or 0) + 1
                locked_value = None
                if failed >= MAX_FAILED_LOGIN:
                    locked_value = (datetime.now() + timedelta(minutes=LOCK_MINUTES)).strftime("%Y-%m-%d %H:%M:%S")
                    failed = 0
                cursor.execute(
                    "UPDATE users SET failed_attempts = ?, locked_until = ? WHERE id = ?",
                    (failed, locked_value, user_id),
                )
                conn.commit()
                log_event(username, "LOGIN_FAIL", "Hatalı şifre")
                self.message.config(text="Kullanıcı adı veya şifre yanlış.")
                return

            cursor.execute(
                "UPDATE users SET failed_attempts = 0, locked_until = NULL, last_login = ? WHERE id = ?",
                (now_text(), user_id),
            )
            conn.commit()

        log_event(username, "LOGIN_SUCCESS", "Başarılı giriş")
        self.root.destroy()
        app_root = tk.Tk()
        InventoryApp(app_root, {"username": user_name, "full_name": full_name, "role": role})
        app_root.mainloop()


class InventoryApp:
    def __init__(self, root, user):
        self.root = root
        self.user = user
        self.selected_module = None
        self.selected_record_id = None
        self.entries = {}
        self.image_refs = {}
        self.tree = None

        self.root.title(APP_TITLE)
        self.root.geometry("1280x780")
        self.root.minsize(1120, 700)
        self.root.configure(bg="#f1f5f9")
        self.setup_style()
        self.build_shell()
        self.show_dashboard()

    def setup_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("Treeview", rowheight=30, font=("Segoe UI", 9), borderwidth=0)
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#e2e8f0", foreground="#0f172a")
        style.map("Treeview", background=[("selected", "#bfdbfe")])
        style.configure("TCombobox", padding=5)

    def build_shell(self):
        self.sidebar = tk.Frame(self.root, width=238, bg="#0f172a")
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        brand = tk.Frame(self.sidebar, bg="#0f172a")
        brand.pack(fill="x", padx=18, pady=(22, 18))
        tk.Label(brand, text="EYS", bg="#0f172a", fg="white", font=("Segoe UI", 28, "bold")).pack(anchor="w")
        tk.Label(brand, text=f"PRO v{APP_VERSION}", bg="#0f172a", fg="#38bdf8", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Label(
            brand,
            text=f"{self.user['full_name']}\n{self.user['role']}",
            bg="#0f172a",
            fg="#cbd5e1",
            justify="left",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(10, 0))

        self.add_nav("Ana Panel", self.show_dashboard)
        for module in MODULES:
            self.add_nav(module, lambda item=module: self.show_module(item))
        self.add_nav("Raporlama", self.show_reports)
        if has_permission(self.user, "analysis"):
            self.add_nav("Risk Analizi", self.show_risk_analysis)
        if has_permission(self.user, "security"):
            self.add_nav("Güvenlik Merkezi", self.show_security)
        if has_permission(self.user, "backup"):
            self.add_nav("Yedekleme", self.backup_database)
        self.add_nav("Bilgi", self.show_info)

        tk.Button(
            self.sidebar,
            text="Çıkış",
            command=self.logout,
            bg="#1e293b",
            fg="#fca5a5",
            activebackground="#334155",
            activeforeground="white",
            relief="flat",
            anchor="w",
            padx=16,
            pady=10,
            font=("Segoe UI", 10, "bold"),
        ).pack(side="bottom", fill="x", padx=14, pady=18)

        self.content = tk.Frame(self.root, bg="#f1f5f9")
        self.content.pack(side="left", fill="both", expand=True)

    def add_nav(self, text, command):
        tk.Button(
            self.sidebar,
            text=text,
            command=command,
            bg="#0f172a",
            fg="#e2e8f0",
            activebackground="#1e293b",
            activeforeground="white",
            relief="flat",
            anchor="w",
            padx=18,
            pady=10,
            font=("Segoe UI", 10, "bold"),
        ).pack(fill="x", padx=10, pady=2)

    def logout(self):
        log_event(self.user["username"], "LOGOUT", "Oturum kapatıldı")
        self.root.destroy()
        root = tk.Tk()
        LoginWindow(root)
        root.mainloop()

    def clear(self):
        for widget in self.content.winfo_children():
            widget.destroy()

    def header(self, title, subtitle=""):
        top = tk.Frame(self.content, bg="#f1f5f9")
        top.pack(fill="x", padx=28, pady=(22, 12))
        tk.Label(top, text=title, bg="#f1f5f9", fg="#0f172a", font=("Segoe UI", 22, "bold")).pack(anchor="w")
        if subtitle:
            tk.Label(top, text=subtitle, bg="#f1f5f9", fg="#64748b", font=("Segoe UI", 10)).pack(anchor="w", pady=(3, 0))

    def card(self, parent, bg="white", padx=16, pady=14):
        frame = tk.Frame(parent, bg=bg, padx=padx, pady=pady, highlightthickness=1, highlightbackground="#e2e8f0")
        return frame

    def load_png(self, filename, size=(42, 42)):
        path = ASSET_DIR / filename
        if not path.exists():
            return None
        if ImageTk and Image:
            img = Image.open(path).resize(size)
            photo = ImageTk.PhotoImage(img)
        else:
            photo = tk.PhotoImage(file=str(path))
        self.image_refs[filename + str(size)] = photo
        return photo

    def metric_card(self, parent, title, value, accent, icon=None):
        frame = self.card(parent, padx=16, pady=13)
        frame.pack(side="left", fill="x", expand=True, padx=(0, 12))
        row = tk.Frame(frame, bg="white")
        row.pack(fill="x")
        if icon:
            photo = self.load_png(icon, (38, 38))
            if photo:
                tk.Label(row, image=photo, bg="white").pack(side="left", padx=(0, 10))
        text = tk.Frame(row, bg="white")
        text.pack(side="left", fill="x", expand=True)
        tk.Label(text, text=title, bg="white", fg="#64748b", font=("Segoe UI", 9)).pack(anchor="w")
        tk.Label(text, text=str(value), bg="white", fg=accent, font=("Segoe UI", 22, "bold")).pack(anchor="w")

    def show_dashboard(self):
        self.clear()
        self.header("Ana Panel", "Kategori hedefleri, kayıt sayıları, risk özeti ve hızlı durum görünümü.")

        metrics = tk.Frame(self.content, bg="#f1f5f9")
        metrics.pack(fill="x", padx=28, pady=(0, 14))
        total_records = self.scalar("SELECT COUNT(*) FROM inventory")
        target_total = sum(int(row[2]) for row in fetch_categories(False) if str(row[2]).isdigit())
        critical_count = self.count_by_detail_value("Risk Seviyesi", "Kritik")
        license_alerts = len(self.license_alert_rows())
        self.metric_card(metrics, "Kayıtlı Envanter", total_records, "#2563eb", "donanim.png")
        self.metric_card(metrics, "Hedef Envanter", target_total, "#16a34a", "report.png")
        self.metric_card(metrics, "Kritik Risk", critical_count, "#dc2626", "lock_local.png")
        self.metric_card(metrics, "Lisans Uyarısı", license_alerts, "#f59e0b", "yazilim.png")

        body = tk.Frame(self.content, bg="#f1f5f9")
        body.pack(fill="both", expand=True, padx=28, pady=(0, 20))

        left = self.card(body)
        left.pack(side="left", fill="both", expand=True, padx=(0, 12))
        tk.Label(left, text="Varlık Grubu Tablosu", bg="white", fg="#0f172a", font=("Segoe UI", 13, "bold")).pack(anchor="w", pady=(0, 10))
        columns = ("code", "name", "target", "actual", "gap")
        tree = ttk.Treeview(left, columns=columns, show="headings", height=16)
        tree.pack(fill="both", expand=True)
        headings = {
            "code": "Kod",
            "name": "Varlık Grubu Adı",
            "target": "Hedef",
            "actual": "Kayıtlı",
            "gap": "Fark",
        }
        for column, heading in headings.items():
            tree.heading(column, text=heading)
            tree.column(column, width=85 if column != "name" else 360, anchor="center" if column != "name" else "w")
        tree.tag_configure("group", background="#fef3c7", font=("Segoe UI", 9, "bold"))
        counts = self.count_records_by_group()
        for code, name, target, is_group in fetch_categories(True):
            actual = counts.get(code, "")
            gap = ""
            if not is_group and str(target).isdigit():
                gap = int(target) - int(actual or 0)
            tree.insert("", "end", values=(code, name, target, actual, gap), tags=("group" if is_group else "",))

        right = self.card(body)
        right.pack(side="left", fill="both", expand=False)
        right.configure(width=330)
        right.pack_propagate(False)
        tk.Label(right, text="Modül Özeti", bg="white", fg="#0f172a", font=("Segoe UI", 13, "bold")).pack(anchor="w")
        for module, config in MODULES.items():
            count = self.scalar("SELECT COUNT(*) FROM inventory WHERE module = ?", (module,))
            row = tk.Frame(right, bg="white")
            row.pack(fill="x", pady=8)
            photo = self.load_png(config["icon"], (34, 34))
            if photo:
                tk.Label(row, image=photo, bg="white").pack(side="left", padx=(0, 10))
            tk.Label(row, text=module, bg="white", fg="#334155", font=("Segoe UI", 10, "bold")).pack(side="left")
            tk.Label(row, text=str(count), bg="white", fg=config["accent"], font=("Segoe UI", 14, "bold")).pack(side="right")

        log_event(self.user["username"], "VIEW_DASHBOARD", "Ana panel görüntülendi")

    def scalar(self, query, params=()):
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute(query, params)
            row = cursor.fetchone()
            return row[0] if row else 0

    def count_records_by_group(self):
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT group_code, COUNT(*) FROM inventory GROUP BY group_code")
            return {code: count for code, count in cursor.fetchall()}

    def count_by_detail_value(self, key, value):
        total = 0
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT details FROM inventory")
            for (details_json,) in cursor.fetchall():
                details = json.loads(details_json)
                if details.get(key) == value:
                    total += 1
        return total

    def show_module(self, module):
        self.selected_module = module
        self.selected_record_id = None
        self.entries = {}
        self.clear()
        config = MODULES[module]
        self.header(config["title"], "Kayıt ekleme, silme, güncelleme, gelişmiş arama, Excel/CSV ve doğrulama.")

        main = tk.Frame(self.content, bg="#f1f5f9")
        main.pack(fill="both", expand=True, padx=28, pady=(0, 20))

        form = self.card(main, padx=16, pady=14)
        form.pack(side="left", fill="y", padx=(0, 14))
        form.configure(width=390)
        form.pack_propagate(False)

        head = tk.Frame(form, bg="white")
        head.pack(fill="x", pady=(0, 8))
        photo = self.load_png(config["icon"], (44, 44))
        if photo:
            tk.Label(head, image=photo, bg="white").pack(side="left", padx=(0, 10))
        tk.Label(head, text=module, bg="white", fg=config["accent"], font=("Segoe UI", 14, "bold")).pack(side="left")

        self.add_category_selector(form)
        self.add_field(form, "Varlık Kodu")
        for field in config["fields"]:
            self.add_field(form, field)

        buttons = tk.Frame(form, bg="white")
        buttons.pack(fill="x", pady=(12, 0))
        self.action(buttons, "EKLE", "#16a34a", self.add_record, "crud").grid(row=0, column=0, sticky="ew", padx=3, pady=3)
        self.action(buttons, "GÜNCELLE", "#f97316", self.update_record, "crud").grid(row=0, column=1, sticky="ew", padx=3, pady=3)
        self.action(buttons, "SİL", "#dc2626", self.delete_record, "crud").grid(row=1, column=0, sticky="ew", padx=3, pady=3)
        self.action(buttons, "TEMİZLE", "#64748b", self.clear_form).grid(row=1, column=1, sticky="ew", padx=3, pady=3)
        self.action(buttons, "CSV", "#2563eb", self.export_csv, "export").grid(row=2, column=0, sticky="ew", padx=3, pady=3)
        self.action(buttons, "EXCEL", "#7c3aed", self.export_xlsx, "export").grid(row=2, column=1, sticky="ew", padx=3, pady=3)
        self.action(buttons, "CSV AL", "#0891b2", self.import_csv, "import").grid(row=3, column=0, sticky="ew", padx=3, pady=3)
        self.action(buttons, "EXCEL AL", "#0d9488", self.import_xlsx, "import").grid(row=3, column=1, sticky="ew", padx=3, pady=3)
        self.action(buttons, "DETAY", "#334155", self.show_record_detail).grid(row=4, column=0, sticky="ew", padx=3, pady=3)
        self.action(buttons, "KOPYALA", "#0f766e", self.duplicate_record, "crud").grid(row=4, column=1, sticky="ew", padx=3, pady=3)
        for i in range(2):
            buttons.columnconfigure(i, weight=1)

        right = tk.Frame(main, bg="#f1f5f9")
        right.pack(side="left", fill="both", expand=True)

        search = self.card(right, padx=12, pady=10)
        search.pack(fill="x", pady=(0, 12))
        tk.Label(search, text="Arama", bg="white", fg="#334155").pack(side="left")
        self.search_var = tk.StringVar()
        tk.Entry(search, textvariable=self.search_var, font=("Segoe UI", 11), relief="solid", bd=1).pack(side="left", fill="x", expand=True, ipady=5, padx=8)
        self.search_var.trace_add("write", lambda *_args: self.refresh_records())
        tk.Button(search, text="ARA", command=self.refresh_records, bg="#2563eb", fg="white", relief="flat", padx=18, pady=6).pack(side="left")
        tk.Button(search, text="LİSTELE", command=lambda: self.refresh_records(reset=True), bg="#475569", fg="white", relief="flat", padx=18, pady=6).pack(side="left", padx=(8, 0))

        self.tree_columns = ["id", "group_code", "asset_code"] + config["fields"][:6]
        self.tree = ttk.Treeview(right, columns=self.tree_columns, show="headings")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", self.on_record_select)
        self.tree.tag_configure("risk_critical", background="#fee2e2")
        self.tree.tag_configure("risk_high", background="#ffedd5")
        self.tree.tag_configure("risk_medium", background="#fef9c3")
        for column in self.tree_columns:
            heading = {"id": "ID", "group_code": "Grup Kodu", "asset_code": "Varlık Kodu"}.get(column, column)
            self.tree.heading(column, text=heading)
            self.tree.column(column, width=65 if column == "id" else 135, anchor="center" if column in ("id", "group_code") else "w")
        self.refresh_records(reset=True)
        log_event(self.user["username"], "VIEW_MODULE", module)

    def action(self, parent, text, color, command, permission=None):
        state = "normal"
        if permission and not has_permission(self.user, permission):
            state = "disabled"
        return tk.Button(parent, text=text, command=command, bg=color, fg="white", disabledforeground="#cbd5e1",
                         relief="flat", height=2, state=state, font=("Segoe UI", 9, "bold"))

    def add_category_selector(self, parent):
        row = tk.Frame(parent, bg="white")
        row.pack(fill="x", pady=4)
        tk.Label(row, text="Varlık Grubu", bg="white", fg="#334155", width=17, anchor="w").pack(side="left")
        values = [f"{code} - {name}" for code, name, _count, _is_group in fetch_categories(False)]
        self.category_var = tk.StringVar()
        combo = ttk.Combobox(row, textvariable=self.category_var, values=values, width=31, state="readonly")
        combo.pack(side="left", fill="x", expand=True)
        combo.bind("<<ComboboxSelected>>", lambda _event: self.update_category_name())
        name_var = tk.StringVar()
        self.entries["Varlık Grubu Adı"] = name_var
        tk.Label(parent, textvariable=name_var, bg="white", fg="#64748b", wraplength=340, justify="left").pack(anchor="w", pady=(0, 6))

    def add_field(self, parent, label):
        row = tk.Frame(parent, bg="white")
        row.pack(fill="x", pady=3)
        tk.Label(row, text=label, bg="white", fg="#334155", width=17, anchor="w").pack(side="left")
        var = tk.StringVar()
        if label in CHOICES:
            widget = ttk.Combobox(row, textvariable=var, values=CHOICES[label], width=31, state="readonly")
        else:
            widget = tk.Entry(row, textvariable=var, width=34, relief="solid", bd=1)
        widget.pack(side="left", fill="x", expand=True, ipady=4)
        self.entries[label] = var

    def update_category_name(self):
        code = self.selected_category_code()
        self.entries["Varlık Grubu Adı"].set(category_name_by_code(code))

    def selected_category_code(self):
        raw = self.category_var.get().strip()
        return raw.split(" - ", 1)[0] if " - " in raw else raw

    def collect_form(self):
        group_code = self.selected_category_code()
        group_name = self.entries["Varlık Grubu Adı"].get().strip()
        asset_code = self.entries["Varlık Kodu"].get().strip()
        if not group_code:
            messagebox.showwarning("Eksik Bilgi", "Varlık grubu seçmelisiniz.")
            return None
        if not re.match(r"^[A-Za-z0-9_.-]{2,40}$", asset_code):
            messagebox.showwarning(
                "Varlık Kodu",
                "Varlık kodu 2-40 karakter olmalı; harf, sayı, nokta, tire ve alt çizgi içermelidir.",
            )
            return None
        details = {field: self.entries[field].get().strip() for field in MODULES[self.selected_module]["fields"]}
        for field in DATE_FIELDS:
            if field in details and not validate_date(details[field], field):
                return None
        return group_code, group_name, asset_code, details

    def add_record(self):
        data = self.collect_form()
        if not data:
            return
        group_code, group_name, asset_code, details = data
        try:
            with connect_db() as conn:
                conn.execute(
                    """
                    INSERT INTO inventory (module, group_code, group_name, asset_code, details, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (self.selected_module, group_code, group_name, asset_code, json.dumps(details, ensure_ascii=False), now_text(), now_text()),
                )
                conn.commit()
        except sqlite3.IntegrityError:
            messagebox.showerror("Kayıt Hatası", "Bu varlık kodu zaten kayıtlı.")
            return
        log_event(self.user["username"], "ADD_RECORD", f"{self.selected_module} / {asset_code}")
        self.clear_form()
        self.refresh_records(reset=True)
        messagebox.showinfo("Başarılı", "Kayıt eklendi.")

    def update_record(self):
        if not self.selected_record_id:
            messagebox.showwarning("Seçim Yok", "Güncellenecek kaydı listeden seçmelisiniz.")
            return
        data = self.collect_form()
        if not data:
            return
        group_code, group_name, asset_code, details = data
        try:
            with connect_db() as conn:
                conn.execute(
                    """
                    UPDATE inventory
                    SET group_code = ?, group_name = ?, asset_code = ?, details = ?, updated_at = ?
                    WHERE id = ?
                    """,
                    (group_code, group_name, asset_code, json.dumps(details, ensure_ascii=False), now_text(), self.selected_record_id),
                )
                conn.commit()
        except sqlite3.IntegrityError:
            messagebox.showerror("Kayıt Hatası", "Bu varlık kodu başka kayıtta kullanılıyor.")
            return
        log_event(self.user["username"], "UPDATE_RECORD", f"ID {self.selected_record_id} / {asset_code}")
        self.refresh_records(reset=True)
        messagebox.showinfo("Başarılı", "Kayıt güncellendi.")

    def delete_record(self):
        if not self.selected_record_id:
            messagebox.showwarning("Seçim Yok", "Silinecek kaydı listeden seçmelisiniz.")
            return
        if not messagebox.askyesno("Silme Onayı", "Seçili kayıt silinsin mi?"):
            return
        with connect_db() as conn:
            conn.execute("DELETE FROM inventory WHERE id = ?", (self.selected_record_id,))
            conn.commit()
        log_event(self.user["username"], "DELETE_RECORD", f"ID {self.selected_record_id}")
        self.clear_form()
        self.refresh_records(reset=True)
        messagebox.showinfo("Başarılı", "Kayıt silindi.")

    def clear_form(self):
        self.selected_record_id = None
        self.category_var.set("")
        for value in self.entries.values():
            value.set("")
        if self.tree:
            for item in self.tree.selection():
                self.tree.selection_remove(item)

    def load_module_records(self, module):
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                SELECT id, group_code, group_name, asset_code, details, created_at, updated_at
                FROM inventory
                WHERE module = ?
                ORDER BY id DESC
                """,
                (module,),
            )
            return cursor.fetchall()

    def refresh_records(self, reset=False):
        if reset and hasattr(self, "search_var"):
            self.search_var.set("")
        query = self.search_var.get().strip().lower() if hasattr(self, "search_var") else ""
        for item in self.tree.get_children():
            self.tree.delete(item)
        for row in self.load_module_records(self.selected_module):
            record_id, group_code, _group_name, asset_code, details_json, _created, _updated = row
            details = json.loads(details_json)
            searchable = f"{group_code} {asset_code} {json.dumps(details, ensure_ascii=False)}".lower()
            if query and query not in searchable:
                continue
            values = [record_id, group_code, asset_code]
            for field in MODULES[self.selected_module]["fields"][:6]:
                values.append(details.get(field, ""))
            risk = details.get("Risk Seviyesi", "")
            tag = ""
            if risk == "Kritik":
                tag = "risk_critical"
            elif risk == "Yüksek":
                tag = "risk_high"
            elif risk == "Orta":
                tag = "risk_medium"
            self.tree.insert("", "end", values=values, tags=(tag,) if tag else ())

    def on_record_select(self, _event):
        selected = self.tree.selection()
        if not selected:
            return
        record_id = self.tree.item(selected[0], "values")[0]
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                SELECT group_code, group_name, asset_code, details
                FROM inventory WHERE id = ?
                """,
                (record_id,),
            )
            row = cursor.fetchone()
        if not row:
            return
        group_code, group_name, asset_code, details_json = row
        details = json.loads(details_json)
        self.selected_record_id = record_id
        self.category_var.set(f"{group_code} - {group_name}")
        self.entries["Varlık Grubu Adı"].set(group_name)
        self.entries["Varlık Kodu"].set(asset_code)
        for field in MODULES[self.selected_module]["fields"]:
            self.entries[field].set(details.get(field, ""))

    def selected_record_payload(self):
        if not self.selected_record_id:
            return None
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                SELECT module, group_code, group_name, asset_code, details, created_at, updated_at
                FROM inventory WHERE id = ?
                """,
                (self.selected_record_id,),
            )
            row = cursor.fetchone()
        if not row:
            return None
        module, group_code, group_name, asset_code, details_json, created_at, updated_at = row
        return {
            "module": module,
            "group_code": group_code,
            "group_name": group_name,
            "asset_code": asset_code,
            "details": json.loads(details_json),
            "created_at": created_at,
            "updated_at": updated_at,
        }

    def show_record_detail(self):
        payload = self.selected_record_payload()
        if not payload:
            messagebox.showwarning("Seçim Yok", "Detay görmek için listeden kayıt seçmelisiniz.")
            return
        win = tk.Toplevel(self.root)
        win.title(f"Kayıt Detayı - {payload['asset_code']}")
        win.geometry("720x560")
        win.configure(bg="#f8fafc")
        frame = self.card(win, padx=18, pady=18)
        frame.pack(fill="both", expand=True, padx=18, pady=18)
        tk.Label(frame, text=payload["asset_code"], bg="white", fg="#0f172a", font=("Segoe UI", 18, "bold")).pack(anchor="w")
        tk.Label(frame, text=f"{payload['module']} | {payload['group_code']} - {payload['group_name']}", bg="white", fg="#64748b").pack(anchor="w", pady=(2, 12))
        text = tk.Text(frame, wrap="word", relief="flat", bg="#f8fafc", fg="#0f172a", font=("Segoe UI", 10))
        text.pack(fill="both", expand=True)
        text.insert("end", f"Oluşturma: {payload['created_at']}\nGüncelleme: {payload['updated_at']}\n\n")
        for key, value in payload["details"].items():
            text.insert("end", f"{key}: {value}\n")
        text.configure(state="disabled")
        log_event(self.user["username"], "VIEW_RECORD_DETAIL", payload["asset_code"])

    def duplicate_record(self):
        payload = self.selected_record_payload()
        if not payload:
            messagebox.showwarning("Seçim Yok", "Kopyalamak için listeden kayıt seçmelisiniz.")
            return
        base = payload["asset_code"]
        with connect_db() as conn:
            cursor = conn.cursor()
            index = 1
            while True:
                new_code = f"{base}-KOPYA{index}"
                cursor.execute("SELECT id FROM inventory WHERE asset_code = ?", (new_code,))
                if not cursor.fetchone():
                    break
                index += 1
            cursor.execute(
                """
                INSERT INTO inventory (module, group_code, group_name, asset_code, details, created_at, updated_at)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    payload["module"],
                    payload["group_code"],
                    payload["group_name"],
                    new_code,
                    json.dumps(payload["details"], ensure_ascii=False),
                    now_text(),
                    now_text(),
                ),
            )
            conn.commit()
        log_event(self.user["username"], "DUPLICATE_RECORD", f"{base} -> {new_code}")
        self.refresh_records(reset=True)
        messagebox.showinfo("Başarılı", f"Kayıt kopyalandı: {new_code}")

    def export_csv(self):
        records = self.load_module_records(self.selected_module)
        if not records:
            messagebox.showinfo("Bilgi", "Dışa aktarılacak kayıt yok.")
            return
        path = filedialog.asksaveasfilename(
            title="CSV Dışa Aktar",
            defaultextension=".csv",
            filetypes=[("CSV Dosyası", "*.csv")],
            initialfile=f"{self.selected_module.lower()}_envanter.csv",
        )
        if not path:
            return
        fields = MODULES[self.selected_module]["fields"]
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(["ID", "Modül", "Varlık Grubu Kodu", "Varlık Grubu Adı", "Varlık Kodu", "Oluşturma", "Güncelleme"] + fields)
            for record_id, group_code, group_name, asset_code, details_json, created_at, updated_at in records:
                details = json.loads(details_json)
                writer.writerow([record_id, self.selected_module, group_code, group_name, asset_code, created_at, updated_at] + [details.get(field, "") for field in fields])
        log_event(self.user["username"], "EXPORT_CSV", self.selected_module)
        messagebox.showinfo("Başarılı", "CSV dosyası oluşturuldu.")

    def export_xlsx(self):
        if Workbook is None:
            messagebox.showerror("Excel", "openpyxl paketi bulunamadı. CSV dışa aktarımı kullanabilirsiniz.")
            return
        records = self.load_module_records(self.selected_module)
        if not records:
            messagebox.showinfo("Bilgi", "Dışa aktarılacak kayıt yok.")
            return
        path = filedialog.asksaveasfilename(
            title="Excel Dışa Aktar",
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
            initialfile=f"{self.selected_module.lower()}_envanter.xlsx",
        )
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = self.selected_module[:31]
        fields = MODULES[self.selected_module]["fields"]
        headers = ["ID", "Modül", "Varlık Grubu Kodu", "Varlık Grubu Adı", "Varlık Kodu", "Oluşturma", "Güncelleme"] + fields
        ws.append(headers)
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1E3A8A")
            cell.alignment = Alignment(horizontal="center")
        for record_id, group_code, group_name, asset_code, details_json, created_at, updated_at in records:
            details = json.loads(details_json)
            ws.append([record_id, self.selected_module, group_code, group_name, asset_code, created_at, updated_at] + [details.get(field, "") for field in fields])
        thin = Side(border_style="thin", color="CBD5E1")
        for row in ws.iter_rows():
            for cell in row:
                cell.border = Border(top=thin, left=thin, right=thin, bottom=thin)
        for column_cells in ws.columns:
            max_length = max(len(str(cell.value or "")) for cell in column_cells)
            ws.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, 12), 35)
        wb.save(path)
        log_event(self.user["username"], "EXPORT_XLSX", self.selected_module)
        messagebox.showinfo("Başarılı", "Excel dosyası oluşturuldu.")

    def import_csv(self):
        path = filedialog.askopenfilename(title="CSV İçeri Al", filetypes=[("CSV Dosyası", "*.csv")])
        if path:
            self.import_rows_from_dicts(list(csv.DictReader(open(path, "r", newline="", encoding="utf-8-sig"))))

    def import_xlsx(self):
        if load_workbook is None:
            messagebox.showerror("Excel", "openpyxl paketi bulunamadı.")
            return
        path = filedialog.askopenfilename(title="Excel İçeri Al", filetypes=[("Excel Dosyası", "*.xlsx")])
        if not path:
            return
        wb = load_workbook(path)
        ws = wb.active
        headers = [cell.value for cell in ws[1]]
        rows = []
        for values in ws.iter_rows(min_row=2, values_only=True):
            rows.append({headers[index]: "" if value is None else str(value) for index, value in enumerate(values)})
        self.import_rows_from_dicts(rows)

    def import_rows_from_dicts(self, rows):
        fields = MODULES[self.selected_module]["fields"]
        added = updated = skipped = 0
        with connect_db() as conn:
            cursor = conn.cursor()
            for row in rows:
                group_code = str(row.get("Varlık Grubu Kodu", "")).strip()
                group_name = str(row.get("Varlık Grubu Adı", "")).strip() or category_name_by_code(group_code)
                asset_code = str(row.get("Varlık Kodu", "")).strip()
                if not group_code or not re.match(r"^[A-Za-z0-9_.-]{2,40}$", asset_code):
                    skipped += 1
                    continue
                details = {field: str(row.get(field, "") or "").strip() for field in fields}
                cursor.execute("SELECT id FROM inventory WHERE asset_code = ?", (asset_code,))
                existing = cursor.fetchone()
                if existing:
                    cursor.execute(
                        """
                        UPDATE inventory
                        SET module = ?, group_code = ?, group_name = ?, details = ?, updated_at = ?
                        WHERE asset_code = ?
                        """,
                        (self.selected_module, group_code, group_name, json.dumps(details, ensure_ascii=False), now_text(), asset_code),
                    )
                    updated += 1
                else:
                    cursor.execute(
                        """
                        INSERT INTO inventory (module, group_code, group_name, asset_code, details, created_at, updated_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (self.selected_module, group_code, group_name, asset_code, json.dumps(details, ensure_ascii=False), now_text(), now_text()),
                    )
                    added += 1
            conn.commit()
        log_event(self.user["username"], "IMPORT_ROWS", f"{self.selected_module} eklenen={added}, güncellenen={updated}, atlanan={skipped}")
        self.refresh_records(reset=True)
        messagebox.showinfo("İçeri Aktarma", f"Eklenen: {added}\nGüncellenen: {updated}\nAtlanan: {skipped}")

    def license_alert_rows(self):
        rows = []
        today = datetime.now().date()
        limit = today + timedelta(days=30)
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT asset_code, details FROM inventory WHERE module = 'YAZILIM'")
            for asset_code, details_json in cursor.fetchall():
                details = json.loads(details_json)
                raw = details.get("Lisans Bitiş Tarihi", "")
                if not raw:
                    continue
                try:
                    end_date = datetime.strptime(raw, "%Y-%m-%d").date()
                except ValueError:
                    continue
                if today <= end_date <= limit:
                    rows.append((asset_code, details.get("Yazılım Adı", ""), raw, (end_date - today).days))
        return rows

    def report_rows(self):
        filter_code = self.report_filter_code() if hasattr(self, "report_filter") else ""
        query = "SELECT module, group_code, group_name, COUNT(*) FROM inventory"
        params = []
        if filter_code:
            query += " WHERE group_code = ?"
            params.append(filter_code)
        query += " GROUP BY module, group_code, group_name ORDER BY module, group_code"
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute(query, params)
            return cursor.fetchall()

    def show_reports(self):
        self.clear()
        self.header("Raporlama", "Kategori bazlı rapor, lisans uyarıları ve Excel rapor çıktısı.")
        wrapper = tk.Frame(self.content, bg="#f1f5f9")
        wrapper.pack(fill="both", expand=True, padx=28, pady=(0, 20))
        controls = self.card(wrapper, padx=12, pady=10)
        controls.pack(fill="x", pady=(0, 12))
        tk.Label(controls, text="Kategori", bg="white").pack(side="left")
        values = ["Tümü"] + [f"{code} - {name}" for code, name, _count, _is_group in fetch_categories(False)]
        self.report_filter = tk.StringVar(value="Tümü")
        ttk.Combobox(controls, textvariable=self.report_filter, values=values, width=42, state="readonly").pack(side="left", padx=8)
        tk.Button(controls, text="GÖSTER", command=self.refresh_report, bg="#2563eb", fg="white", relief="flat", padx=18, pady=6).pack(side="left")
        tk.Button(controls, text="EXCEL RAPOR", command=self.export_report_xlsx, bg="#16a34a", fg="white", relief="flat", padx=18, pady=6).pack(side="left", padx=8)
        tk.Button(controls, text="ÖRNEK VERİ", command=self.seed_demo_data, bg="#7c3aed", fg="white", relief="flat", padx=18, pady=6).pack(side="left")

        notebook = ttk.Notebook(wrapper)
        notebook.pack(fill="both", expand=True)
        page1 = tk.Frame(notebook, bg="white", padx=12, pady=12)
        page2 = tk.Frame(notebook, bg="white", padx=12, pady=12)
        notebook.add(page1, text="Genel Rapor")
        notebook.add(page2, text="Lisans Uyarıları")

        columns = ("module", "group_code", "group_name", "count")
        self.report_tree = ttk.Treeview(page1, columns=columns, show="headings")
        self.report_tree.pack(fill="both", expand=True)
        for column, heading in {
            "module": "Modül",
            "group_code": "Grup Kodu",
            "group_name": "Varlık Grubu Adı",
            "count": "Kayıt Sayısı",
        }.items():
            self.report_tree.heading(column, text=heading)
            self.report_tree.column(column, width=155 if column != "group_name" else 440)

        alert_columns = ("asset_code", "name", "date", "days")
        self.license_tree = ttk.Treeview(page2, columns=alert_columns, show="headings")
        self.license_tree.pack(fill="both", expand=True)
        for column, heading in {
            "asset_code": "Varlık Kodu",
            "name": "Yazılım Adı",
            "date": "Lisans Bitiş",
            "days": "Kalan Gün",
        }.items():
            self.license_tree.heading(column, text=heading)
            self.license_tree.column(column, width=180)
        self.refresh_report()
        log_event(self.user["username"], "VIEW_REPORTS", "Raporlama görüntülendi")

    def report_filter_code(self):
        raw = self.report_filter.get()
        return "" if raw == "Tümü" else raw.split(" - ", 1)[0]

    def refresh_report(self):
        for item in self.report_tree.get_children():
            self.report_tree.delete(item)
        for row in self.report_rows():
            self.report_tree.insert("", "end", values=row)
        for item in self.license_tree.get_children():
            self.license_tree.delete(item)
        for row in self.license_alert_rows():
            self.license_tree.insert("", "end", values=row)

    def export_report_xlsx(self):
        if Workbook is None:
            messagebox.showerror("Excel", "openpyxl paketi bulunamadı.")
            return
        rows = self.report_rows()
        path = filedialog.asksaveasfilename(
            title="Rapor Excel Dışa Aktar",
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")],
            initialfile="envanter_raporu.xlsx",
        )
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "Genel Rapor"
        ws.append(["Modül", "Varlık Grubu Kodu", "Varlık Grubu Adı", "Kayıt Sayısı"])
        for row in rows:
            ws.append(list(row))
        ws2 = wb.create_sheet("Lisans Uyarıları")
        ws2.append(["Varlık Kodu", "Yazılım Adı", "Lisans Bitiş", "Kalan Gün"])
        for row in self.license_alert_rows():
            ws2.append(list(row))
        for ws_item in wb.worksheets:
            for cell in ws_item[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="0F172A")
            for column_cells in ws_item.columns:
                max_length = max(len(str(cell.value or "")) for cell in column_cells)
                ws_item.column_dimensions[column_cells[0].column_letter].width = min(max(max_length + 2, 12), 38)
        wb.save(path)
        log_event(self.user["username"], "EXPORT_REPORT", "Excel rapor")
        messagebox.showinfo("Başarılı", "Rapor Excel olarak oluşturuldu.")

    def seed_demo_data(self):
        if not has_permission(self.user, "crud"):
            messagebox.showwarning("Yetki", "Örnek veri ekleme yetkiniz yok.")
            return
        samples = [
            ("DONANIM", "3.2", "DNB-001", {"Donanım Adı": "Muhasebe Laptop", "Donanım Tipi": "Dizüstü", "Seri No": "SN-7781", "Marka": "Lenovo", "Model": "ThinkPad", "Stok Durumu": "Kullanımda", "Departman": "Muhasebe", "Varlık Sahibi": "Ayşe Yılmaz", "Konum": "Kat 2", "Risk Seviyesi": "Orta", "Açıklama": "Aktif kullanım"}),
            ("YAZILIM", "2.1", "YZL-ERP-001", {"Yazılım Adı": "ERP", "Üretici": "Kurumsal Yazılım", "Versiyon": "2026", "Satıcı": "ABC", "Satın Alma Fiyatı": "50000", "Satın Alma Tarihi": "2026-01-10", "Lisans Başlama Tarihi": "2026-01-10", "Lisans Bitiş Tarihi": (datetime.now() + timedelta(days=20)).strftime("%Y-%m-%d"), "Lisans Tipi": "Lisanslı", "Departman": "Tüm Kurum", "Varlık Sorumlusu": "Bilgi İşlem", "Risk Seviyesi": "Kritik", "Açıklama": "Kritik veri işleyen uygulama"}),
            ("PERSONEL", "5.4", "PRS-001", {"Sicil No": "1001", "Personel Adı": "Mehmet", "Personel Soyadı": "Kara", "İşe Giriş Tarihi": "2025-09-01", "İşten Çıkış Tarihi": "", "Departman": "Bilgi İşlem", "Görev": "Destek Uzmanı", "Durumu": "Aktif", "Risk Seviyesi": "Düşük"}),
            ("SİSTEM", "1.2", "SYS-BCK-001", {"Sistem Adı": "Yedekleme Sunucusu", "Departman": "Bilgi İşlem", "Varlık Sorumlusu": "Sistem Ekibi", "Kritiklik": "Yüksek", "Yedekleme Durumu": "Var", "Sistem Açıklaması": "Günlük yedek alır", "Risk Seviyesi": "Yüksek"}),
            ("FİZİKSEL MEKAN", "6.1", "MKN-SRV-001", {"Mekan Adı": "Ana Sunucu Odası", "Departman": "Bilgi İşlem", "Varlık Sorumlusu": "Sistem Ekibi", "Adres/Konum": "Zemin Kat", "Güvenlik Durumu": "Kartlı Geçiş", "Mekan Açıklaması": "İklimlendirme var", "Risk Seviyesi": "Kritik"}),
        ]
        added = 0
        with connect_db() as conn:
            cursor = conn.cursor()
            for module, group_code, asset_code, details in samples:
                cursor.execute("SELECT id FROM inventory WHERE asset_code = ?", (asset_code,))
                if cursor.fetchone():
                    continue
                cursor.execute(
                    """
                    INSERT INTO inventory (module, group_code, group_name, asset_code, details, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (module, group_code, category_name_by_code(group_code), asset_code, json.dumps(details, ensure_ascii=False), now_text(), now_text()),
                )
                added += 1
            conn.commit()
        log_event(self.user["username"], "SEED_DEMO", f"{added} örnek kayıt")
        self.refresh_report()
        messagebox.showinfo("Örnek Veri", f"{added} örnek kayıt eklendi.")

    def inventory_payloads(self):
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                SELECT id, module, group_code, group_name, asset_code, details, created_at, updated_at
                FROM inventory ORDER BY module, group_code, asset_code
                """
            )
            rows = []
            for record_id, module, group_code, group_name, asset_code, details_json, created_at, updated_at in cursor.fetchall():
                rows.append({
                    "id": record_id,
                    "module": module,
                    "group_code": group_code,
                    "group_name": group_name,
                    "asset_code": asset_code,
                    "details": json.loads(details_json),
                    "created_at": created_at,
                    "updated_at": updated_at,
                })
            return rows

    def analyze_inventory(self):
        rows = self.inventory_payloads()
        counts = self.count_records_by_group()
        target_gaps = []
        for code, name, target, is_group in fetch_categories(False):
            if str(target).isdigit():
                actual = int(counts.get(code, 0))
                gap = int(target) - actual
                if gap > 0:
                    target_gaps.append((code, name, int(target), actual, gap))

        risk_counts = {"Kritik": 0, "Yüksek": 0, "Orta": 0, "Düşük": 0, "Boş": 0}
        missing_rows = []
        risk_rows = []
        for row in rows:
            details = row["details"]
            risk = details.get("Risk Seviyesi") or "Boş"
            risk_counts[risk] = risk_counts.get(risk, 0) + 1
            missing = [field for field in MODULES[row["module"]]["fields"] if not details.get(field, "").strip()]
            if missing:
                missing_rows.append((row["asset_code"], row["module"], ", ".join(missing[:5])))
            if risk in ("Kritik", "Yüksek"):
                risk_rows.append((row["asset_code"], row["module"], row["group_name"], risk))

        today = datetime.now().date()
        expired = []
        for row in rows:
            if row["module"] != "YAZILIM":
                continue
            raw = row["details"].get("Lisans Bitiş Tarihi", "")
            if not raw:
                continue
            try:
                end_date = datetime.strptime(raw, "%Y-%m-%d").date()
            except ValueError:
                continue
            if end_date < today:
                expired.append((row["asset_code"], row["details"].get("Yazılım Adı", ""), raw, (today - end_date).days))

        score = 100
        score -= risk_counts.get("Kritik", 0) * 8
        score -= risk_counts.get("Yüksek", 0) * 5
        score -= min(len(missing_rows), 10) * 2
        score -= min(len(expired), 10) * 4
        score -= min(len(target_gaps), 10)
        score = max(0, min(100, score))
        return {
            "score": score,
            "total": len(rows),
            "risk_counts": risk_counts,
            "target_gaps": target_gaps,
            "missing_rows": missing_rows,
            "risk_rows": risk_rows,
            "expired": expired,
        }

    def show_risk_analysis(self):
        self.clear()
        self.header("Risk Analizi", "Eksik bilgi, kritik risk, lisans süresi ve hedef envanter farklarını tek ekranda izleyin.")
        data = self.analyze_inventory()
        wrapper = tk.Frame(self.content, bg="#f1f5f9")
        wrapper.pack(fill="both", expand=True, padx=28, pady=(0, 20))

        metrics = tk.Frame(wrapper, bg="#f1f5f9")
        metrics.pack(fill="x", pady=(0, 12))
        score_color = "#16a34a" if data["score"] >= 80 else "#f97316" if data["score"] >= 55 else "#dc2626"
        self.metric_card(metrics, "Uyumluluk Skoru", f"{data['score']}/100", score_color, "report.png")
        self.metric_card(metrics, "Toplam Kayıt", data["total"], "#2563eb", "donanim.png")
        self.metric_card(metrics, "Eksik Bilgili", len(data["missing_rows"]), "#f59e0b", "lock_local.png")
        self.metric_card(metrics, "Süresi Geçen Lisans", len(data["expired"]), "#dc2626", "yazilim.png")

        controls = self.card(wrapper, padx=12, pady=10)
        controls.pack(fill="x", pady=(0, 12))
        tk.Button(controls, text="YENİLE", command=self.show_risk_analysis, bg="#2563eb", fg="white", relief="flat", padx=18, pady=6).pack(side="left")
        tk.Button(controls, text="HTML RAPOR", command=self.export_analysis_html, bg="#16a34a", fg="white", relief="flat", padx=18, pady=6).pack(side="left", padx=8)
        tk.Label(controls, text="Kırmızı: kritik/yüksek risk ve geçmiş lisanslar, sarı: eksik bilgiler ve hedef açıkları", bg="white", fg="#64748b").pack(side="left", padx=8)

        notebook = ttk.Notebook(wrapper)
        notebook.pack(fill="both", expand=True)
        pages = {}
        for title in ("Risk Dağılımı", "Hedef Açıkları", "Eksik Bilgiler", "Geçen Lisanslar"):
            page = tk.Frame(notebook, bg="white", padx=12, pady=12)
            pages[title] = page
            notebook.add(page, text=title)

        self.build_simple_tree(pages["Risk Dağılımı"], ("risk", "count"), {"risk": "Risk Seviyesi", "count": "Kayıt Sayısı"}, list(data["risk_counts"].items()))
        self.build_simple_tree(pages["Hedef Açıkları"], ("code", "name", "target", "actual", "gap"), {"code": "Kod", "name": "Varlık Grubu", "target": "Hedef", "actual": "Kayıtlı", "gap": "Açık"}, data["target_gaps"])
        self.build_simple_tree(pages["Eksik Bilgiler"], ("asset", "module", "missing"), {"asset": "Varlık Kodu", "module": "Modül", "missing": "Eksik Alanlar"}, data["missing_rows"][:300])
        self.build_simple_tree(pages["Geçen Lisanslar"], ("asset", "name", "date", "days"), {"asset": "Varlık Kodu", "name": "Yazılım", "date": "Bitiş", "days": "Geçen Gün"}, data["expired"])
        log_event(self.user["username"], "VIEW_RISK_ANALYSIS", f"Skor={data['score']}")

    def build_simple_tree(self, parent, columns, headings, rows):
        tree = ttk.Treeview(parent, columns=columns, show="headings")
        tree.pack(fill="both", expand=True)
        for column in columns:
            tree.heading(column, text=headings[column])
            tree.column(column, width=160 if column != "missing" else 420)
        for row in rows:
            tree.insert("", "end", values=row)
        return tree

    def export_analysis_html(self):
        data = self.analyze_inventory()
        path = filedialog.asksaveasfilename(
            title="Risk Analizi HTML Dışa Aktar",
            defaultextension=".html",
            filetypes=[("HTML Dosyası", "*.html")],
            initialfile="eys_risk_analizi.html",
        )
        if not path:
            return

        def table(headers, rows):
            head = "".join(f"<th>{item}</th>" for item in headers)
            body = "".join("<tr>" + "".join(f"<td>{cell}</td>" for cell in row) + "</tr>" for row in rows)
            return f"<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>"

        html = f"""<!doctype html>
<html lang="tr"><head><meta charset="utf-8"><title>EYS Risk Analizi</title>
<style>body{{font-family:Segoe UI,Arial,sans-serif;background:#f8fafc;color:#0f172a;padding:28px}}h1{{color:#1d4ed8}}.card{{background:white;border:1px solid #e2e8f0;border-radius:14px;padding:18px;margin:14px 0}}table{{border-collapse:collapse;width:100%;background:white}}th,td{{border:1px solid #cbd5e1;padding:8px;text-align:left}}th{{background:#0f172a;color:white}}.score{{font-size:34px;font-weight:700}}</style></head>
<body><h1>EYS Pro Risk Analizi</h1><div class="card"><div class="score">Uyumluluk Skoru: {data['score']}/100</div><p>Toplam kayıt: {data['total']} | Oluşturma: {now_text()}</p></div>
<div class="card"><h2>Risk Dağılımı</h2>{table(['Risk', 'Kayıt Sayısı'], list(data['risk_counts'].items()))}</div>
<div class="card"><h2>Hedef Açıkları</h2>{table(['Kod', 'Varlık Grubu', 'Hedef', 'Kayıtlı', 'Açık'], data['target_gaps'])}</div>
<div class="card"><h2>Eksik Bilgiler</h2>{table(['Varlık Kodu', 'Modül', 'Eksik Alanlar'], data['missing_rows'][:500])}</div>
<div class="card"><h2>Süresi Geçen Lisanslar</h2>{table(['Varlık Kodu', 'Yazılım', 'Bitiş', 'Geçen Gün'], data['expired'])}</div>
</body></html>"""
        Path(path).write_text(html, encoding="utf-8")
        log_event(self.user["username"], "EXPORT_ANALYSIS_HTML", Path(path).name)
        messagebox.showinfo("Başarılı", "Risk analizi HTML raporu oluşturuldu.")

    def show_security(self):
        self.clear()
        self.header("Güvenlik Merkezi", "Şifre değiştirme, kullanıcı ekleme ve işlem kayıtları.")
        body = tk.Frame(self.content, bg="#f1f5f9")
        body.pack(fill="both", expand=True, padx=28, pady=(0, 20))

        left = self.card(body)
        left.pack(side="left", fill="y", padx=(0, 12))
        tk.Label(left, text="Şifre Değiştir", bg="white", fg="#0f172a", font=("Segoe UI", 13, "bold")).pack(anchor="w", pady=(0, 8))
        self.old_pass = tk.StringVar()
        self.new_pass = tk.StringVar()
        self.new_pass2 = tk.StringVar()
        self.security_entry(left, "Mevcut Şifre", self.old_pass, show="*")
        self.security_entry(left, "Yeni Şifre", self.new_pass, show="*")
        self.security_entry(left, "Yeni Şifre Tekrar", self.new_pass2, show="*")
        tk.Button(left, text="ŞİFREYİ GÜNCELLE", command=self.change_password, bg="#2563eb", fg="white", relief="flat", pady=8).pack(fill="x", pady=(4, 18))

        tk.Label(left, text="Yeni Kullanıcı", bg="white", fg="#0f172a", font=("Segoe UI", 13, "bold")).pack(anchor="w", pady=(0, 8))
        self.new_user_full = tk.StringVar()
        self.new_user_name = tk.StringVar()
        self.new_user_pass = tk.StringVar()
        self.new_user_role = tk.StringVar(value="Envanter Sorumlusu")
        self.security_entry(left, "Ad Soyad", self.new_user_full)
        self.security_entry(left, "Kullanıcı Adı", self.new_user_name)
        self.security_entry(left, "Şifre", self.new_user_pass, show="*")
        ttk.Combobox(left, textvariable=self.new_user_role, values=list(ROLE_PERMISSIONS.keys()), state="readonly").pack(fill="x", pady=4)
        tk.Button(left, text="KULLANICI EKLE", command=self.add_user, bg="#16a34a", fg="white", relief="flat", pady=8).pack(fill="x", pady=(8, 0))

        right = self.card(body)
        right.pack(side="left", fill="both", expand=True)
        tk.Label(right, text="İşlem Logları", bg="white", fg="#0f172a", font=("Segoe UI", 13, "bold")).pack(anchor="w", pady=(0, 10))
        columns = ("date", "user", "action", "details")
        self.log_tree = ttk.Treeview(right, columns=columns, show="headings")
        self.log_tree.pack(fill="both", expand=True)
        for column, heading in {"date": "Tarih", "user": "Kullanıcı", "action": "İşlem", "details": "Detay"}.items():
            self.log_tree.heading(column, text=heading)
            self.log_tree.column(column, width=160 if column != "details" else 320)
        self.refresh_logs()

    def security_entry(self, parent, label, variable, show=None):
        tk.Label(parent, text=label, bg="white", fg="#334155").pack(anchor="w")
        tk.Entry(parent, textvariable=variable, show=show, relief="solid", bd=1).pack(fill="x", ipady=5, pady=(3, 8))

    def change_password(self):
        if self.new_pass.get() != self.new_pass2.get():
            messagebox.showwarning("Şifre", "Yeni şifreler aynı değil.")
            return
        if len(self.new_pass.get()) < 6:
            messagebox.showwarning("Şifre", "Yeni şifre en az 6 karakter olmalıdır.")
            return
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT password_hash, salt FROM users WHERE username = ?", (self.user["username"],))
            row = cursor.fetchone()
            if not row or not verify_password(self.old_pass.get(), row[1], row[0]):
                messagebox.showerror("Şifre", "Mevcut şifre yanlış.")
                return
            salt, digest = hash_password(self.new_pass.get())
            cursor.execute("UPDATE users SET password_hash = ?, salt = ? WHERE username = ?", (digest, salt, self.user["username"]))
            conn.commit()
        log_event(self.user["username"], "CHANGE_PASSWORD", "Şifre değiştirildi")
        messagebox.showinfo("Başarılı", "Şifre güncellendi.")

    def add_user(self):
        username = self.new_user_name.get().strip()
        password = self.new_user_pass.get().strip()
        full_name = self.new_user_full.get().strip() or username
        if not re.match(r"^[A-Za-z0-9_.-]{3,30}$", username):
            messagebox.showwarning("Kullanıcı", "Kullanıcı adı 3-30 karakter olmalı.")
            return
        if len(password) < 6:
            messagebox.showwarning("Şifre", "Şifre en az 6 karakter olmalıdır.")
            return
        salt, digest = hash_password(password)
        try:
            with connect_db() as conn:
                conn.execute(
                    """
                    INSERT INTO users
                    (full_name, username, password, role, password_hash, salt, failed_attempts, created_at)
                    VALUES (?, ?, '', ?, ?, ?, 0, ?)
                    """,
                    (full_name, username, self.new_user_role.get(), digest, salt, now_text()),
                )
                conn.commit()
        except sqlite3.IntegrityError:
            messagebox.showerror("Kullanıcı", "Bu kullanıcı adı zaten var.")
            return
        log_event(self.user["username"], "ADD_USER", username)
        messagebox.showinfo("Başarılı", "Kullanıcı eklendi.")

    def refresh_logs(self):
        for item in self.log_tree.get_children():
            self.log_tree.delete(item)
        with connect_db() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT created_at, username, action, details FROM audit_log ORDER BY id DESC LIMIT 200")
            for row in cursor.fetchall():
                self.log_tree.insert("", "end", values=row)

    def backup_database(self):
        if not DB_PATH.exists():
            messagebox.showinfo("Bilgi", "Henüz veritabanı oluşmadı.")
            return
        path = filedialog.asksaveasfilename(
            title="Veritabanı Yedekle",
            defaultextension=".db",
            filetypes=[("SQLite Veritabanı", "*.db")],
            initialfile=f"envanter_yedek_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db",
        )
        if not path:
            return
        shutil.copy2(DB_PATH, path)
        log_event(self.user["username"], "BACKUP_DB", Path(path).name)
        messagebox.showinfo("Başarılı", "Veritabanı yedeği oluşturuldu.")

    def show_info(self):
        self.clear()
        self.header("Proje Bilgileri", "Teslim için kısa açıklama, özellikler ve güvenlik önlemleri.")
        info = self.card(self.content, padx=18, pady=18)
        info.pack(fill="both", expand=True, padx=28, pady=(0, 20))
        text = tk.Text(info, wrap="word", bg="white", fg="#0f172a", relief="flat", font=("Segoe UI", 11))
        text.pack(fill="both", expand=True)
        content = f"""EYS Pro - Envanter Yönetim Sistemi v{APP_VERSION}

Giriş Bilgileri
Kullanıcı adı: admin
Şifre: 1234

Ana Özellikler
- Donanım, Yazılım, Personel, Sistem ve Fiziksel Mekan modülleri
- Varlık grubu kodu/adı seçimi ve hocanın verdiği hedef envanter tablosu
- Ekle, sil, güncelle, temizle, arama ve listeleme
- Excel XLSX dışa/içe aktarma ve CSV dışa/içe aktarma
- Kategori bazlı raporlama ve 30 gün içinde bitecek yazılım lisansı uyarıları
- Risk Analizi ekranı: uyumluluk skoru, hedef açıkları, eksik alanlar, geçen lisanslar
- Seçili kaydı detay penceresinde görüntüleme ve hızlı kopyalama
- Risk seviyesine göre renkli tablo satırları ve canlı arama
- Risk Analizi HTML raporu dışa aktarma
- Örnek veri üretme, veritabanı yedekleme ve işlem logları

Güvenlik Önlemleri
- Şifreler düz metin tutulmaz; PBKDF2-HMAC-SHA256 ile salt'lı hash saklanır
- SQL sorguları parametreli çalışır
- 5 hatalı girişten sonra hesap geçici olarak kilitlenir
- Rol bazlı yetki vardır: Admin, Envanter Sorumlusu, Yönetici
- Ekleme, silme, güncelleme, giriş ve rapor işlemleri loglanır
- Varlık kodu ve tarih alanları doğrulanır
- Eksik alanlar, kritik riskler ve geçmiş lisanslar ayrıca analiz edilir

Görsel Bilgisi
İnternet görsel indirme isteği denendi; çalışma alanında dış ağ indirme kapalı olduğu için doğrudan indirme yapılamadı.
Uygulamada kullanılan JPG/PNG görseller assets klasöründe yerel olarak üretildi.
Araştırılan güvenli görsel kaynakları:
{chr(10).join('- ' + source for source in ASSET_SOURCES)}
"""
        text.insert("1.0", content)
        text.configure(state="disabled")
        log_event(self.user["username"], "VIEW_INFO", "Bilgi ekranı")


def write_readme():
    readme = BASE_DIR / "TESLIM_BILGILERI_EYS_PRO.txt"
    readme.write_text(
        f"""EYS PRO - ENVANTER YÖNETİM SİSTEMİ

Çalıştırma:
1. envanteri_baslat_gelismis.bat dosyasına çift tıklayın.
2. Giriş bilgileri: admin / 1234
3. İlk girişten sonra Güvenlik Merkezi ekranından şifreyi değiştirin.

Final dosyaları:
- envanter_yonetim_sistemi_pro.py
- envanteri_baslat_gelismis.bat
- envanter_yonetim_pro.db
- assets klasörü

Özellikler:
- Modern masaüstü arayüz
- 5 modül: Donanım, Yazılım, Personel, Sistem, Fiziksel Mekan
- Ekle, sil, güncelle, ara, listele
- Excel XLSX ve CSV içe/dışa aktarma
- Kategori bazlı rapor ve lisans bitiş uyarıları
- Risk Analizi paneli, uyumluluk skoru ve HTML rapor çıktısı
- Kayıt detay penceresi, kayıt kopyalama, canlı arama ve risk renkleri
- Veritabanı yedekleme
- İşlem logları ve kullanıcı yönetimi

Güvenlik:
- Salt'lı PBKDF2-HMAC-SHA256 şifre hashleme
- Parametreli SQL sorguları
- Hatalı giriş sayacı ve hesap kilitleme
- Rol bazlı yetkilendirme
- Audit log kaydı
- Tarih ve varlık kodu doğrulama

Görseller:
İnternet görsel indirme denendi fakat bu çalışma alanında dış ağ indirmesi engellendi.
Bu nedenle uygulama için yerelde JPG/PNG görseller üretildi.
Araştırılan kaynaklar:
{chr(10).join('- ' + source for source in ASSET_SOURCES)}
""",
        encoding="utf-8",
    )


def main():
    ensure_assets()
    init_database()
    write_readme()
    root = tk.Tk()
    LoginWindow(root)
    root.mainloop()


if __name__ == "__main__":
    main()
