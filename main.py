import sys
import os
import re
import shutil
import sqlite3
from datetime import datetime
import pandas as pd

from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QComboBox, QFileDialog,
    QMessageBox, QScrollArea, QFrame, QTreeWidget, QTreeWidgetItem,
    QHeaderView, QDialog, QFormLayout, QSpinBox
)
from PySide6.QtCore import Qt, QSize
from PySide6.QtGui import QPixmap, QFont, QColor, QIcon

# =====================================================================
# 1. KONFIGURATSIYA VA LUG'ATLAR
# =====================================================================
APP_TITLE = "RIO va RIATM Samarqand filiali — Pullik xizmat Buxgalteriya"
FIXED_LOGIN = "coderjurayev"
FIXED_PASS = "Jurayev7277@"

BASE_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
DB_PATH = os.path.join(BASE_DIR, "kassa_arxiv.db")
BACKUP_DIR = os.path.join(BASE_DIR, "Zaxira_nusxalar")
LOGO_PATH = os.path.join(BASE_DIR, "logo.png")

OYLAR = {
    1: "Yanvar", 2: "Fevral", 3: "Mart", 4: "Aprel",
    5: "May", 6: "Iyun", 7: "Iyul", 8: "Avgust",
    9: "Sentabr", 10: "Oktabr", 11: "Noyabr", 12: "Dekabr"
}

# Krillcha va har xil yozilgan xizmat nomlarini birxillashtirish
SERVICE_NORMALIZE_MAP = {
    "Гистологик текширув": "Gistologik tekshiruv",
    "Gistalogik tekshiruv": "Gistologik tekshiruv",
    "Бачадон танаси экстрапацияси": "Bachadon tanasi ekstripatsiyasi",
    "Гемитиреоидэктомия": "Gemitireoidektomiya",
    "Жаг ости сулак бези экстирпацияси": "Jag' osti so'lak bezi ekstripatsiyasi",
    "Кистубоварио эктомия": "Kisttubovarioektomiya",
    "Мочевина": "Mochevina",
    "Пастки жаг сегментар резекцияси": "Pastki jag' segmentar rezektsiyasi",
    "УЗИ жигар ут копи": "UZI jigar va o't qopi",
    "A L T": "ALT",
    "A S T": "AST",
    "PSA o'simta belgisi": "PSA",
}

def normalize_service_name(name: str) -> str:
    if not isinstance(name, str):
        return "Noma'lum xizmat"
    clean = re.sub(r'\s+', ' ', name.strip())
    return SERVICE_NORMALIZE_MAP.get(clean, clean)

def format_money(val: float) -> str:
    return f"{int(round(val)):,}".replace(",", " ") + " so'm"

def format_int(val: float) -> str:
    return f"{int(round(val)):,}".replace(",", " ")

# =====================================================================
# 2. MA'LUMOTLAR BAZASI (SQLite — 10 yillik lokal arxiv)
# =====================================================================
def init_db():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS uploads (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            filename TEXT,
            uploaded_at TEXT,
            total_qty INTEGER,
            total_sum REAL,
            UNIQUE(year, month)
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            doctor TEXT NOT NULL,
            specialty TEXT NOT NULL,
            service_name TEXT NOT NULL,
            qty INTEGER NOT NULL,
            amount REAL NOT NULL
        )
    """)
    cur.execute("CREATE INDEX IF NOT EXISTS idx_ym ON records(year, month)")
    conn.commit()
    conn.close()

def backup_database(year: int, month: int):
    if os.path.exists(DB_PATH):
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        dst = os.path.join(BACKUP_DIR, f"arxiv_{year}_{month:02d}_{ts}.db")
        shutil.copy2(DB_PATH, dst)

# =====================================================================
# 3. EXCEL FAYLNI PARSING VA TOZALASH DVIGATELI
# =====================================================================
def parse_excel_file(filepath: str) -> pd.DataFrame:
    xls = pd.ExcelFile(filepath)
    df = pd.read_excel(filepath, sheet_name=xls.sheet_names[0])

    required_cols = ['Ijrochi FIOsi', 'Mutaxassislik', 'Xizmat nomi', 'Miqdori', 'Toʻlangan']
    # Ustun nomlaridagi apostrof farqlarini moslashtirish
    col_map = {}
    for c in df.columns:
        c_norm = str(c).replace("'", "ʻ").replace("’", "ʻ").strip()
        if c_norm == "Toʻlangan":
            col_map[c] = "Toʻlangan"
    df.rename(columns=col_map, inplace=True)

    for col in required_cols:
        if col not in df.columns:
            raise ValueError(f"Excel faylda '{col}' ustuni topilmadi!")

    # 1. Apteka va sarflov materiallarini chiqarib tashlash:
    # Barcha tibbiy xizmatlarda 'Xizmat guruhi' yoki 'Xizmat toifasi' to'ldirilgan bo'ladi.
    has_group = df['Xizmat guruhi'].notna() if 'Xizmat guruhi' in df.columns else True
    has_cat = df['Xizmat toifasi'].notna() if 'Xizmat toifasi' in df.columns else True
    df = df[has_group | has_cat].copy()

    # 2. Koyka fondi / Servis / Ovqat bilan qolish qatorlarini chiqarib tashlash
    if 'Xizmat guruhi' in df.columns:
        df = df[df['Xizmat guruhi'].astype(str).str.strip().str.lower() != 'беременным'].copy()
    df = df[~df['Xizmat nomi'].astype(str).str.contains(
        r'сервис|da qolish|ovqat bilan|koyka', case=False, na=False
    )].copy()

    # 3. Ijrochi FIOsi bo'sh bo'lgan istisno qatorlarni filtrlash
    df['Ijrochi FIOsi'] = df['Ijrochi FIOsi'].fillna("Ijrochi ko'rsatilmagan").astype(str).str.strip()

    # 4. Shifokorning boshqa qatorlarda mutaxassisligi bo'lsa, bo'sh qatorlariga ham o'shani berish
    known_spec = (
        df[df['Mutaxassislik'].notna()]
        .groupby('Ijrochi FIOsi')['Mutaxassislik']
        .agg(lambda s: s.mode().iloc[0] if not s.mode().empty else s.iloc[0])
        .to_dict()
    )

    def resolve_specialty(row):
        spec = row['Mutaxassislik']
        if pd.notna(spec) and str(spec).strip() != "":
            s = str(spec).strip()
            return s[0].upper() + s[1:]  # Masalan 'onkojarroh' -> 'Onkojarroh'
        doc = row['Ijrochi FIOsi']
        if doc in known_spec:
            s = str(known_spec[doc]).strip()
            return s[0].upper() + s[1:]
        # Mutaxassisligi ko'rsatilmagan xodimlarni Laborant guruhiga qo'shish
        return "Laborant"

    df['Mutaxassislik_Clean'] = df.apply(resolve_specialty, axis=1)
    df['Xizmat_Clean'] = df['Xizmat nomi'].apply(normalize_service_name)
    df['Miqdori_Clean'] = pd.to_numeric(df['Miqdori'], errors='coerce').fillna(1).astype(int)
    df['Tolangan_Clean'] = pd.to_numeric(df['Toʻlangan'], errors='coerce').fillna(0.0)

    grouped = (
        df.groupby(['Mutaxassislik_Clean', 'Ijrochi FIOsi', 'Xizmat_Clean'], as_index=False)
        .agg(qty=('Miqdori_Clean', 'sum'), amount=('Tolangan_Clean', 'sum'))
    )
    return grouped

def save_month_data(year: int, month: int, filename: str, grouped_df: pd.DataFrame):
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()
    cur.execute("DELETE FROM records WHERE year=? AND month=?", (year, month))
    cur.execute("DELETE FROM uploads WHERE year=? AND month=?", (year, month))

    rows = [
        (year, month, r['Ijrochi FIOsi'], r['Mutaxassislik_Clean'],
         r['Xizmat_Clean'], int(r['qty']), float(r['amount']))
        for _, r in grouped_df.iterrows()
    ]
    cur.executemany("""
        INSERT INTO records (year, month, doctor, specialty, service_name, qty, amount)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, rows)

    total_qty = int(grouped_df['qty'].sum())
    total_sum = float(grouped_df['amount'].sum())
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M")

    cur.execute("""
        INSERT INTO uploads (year, month, filename, uploaded_at, total_qty, total_sum)
        VALUES (?, ?, ?, ?, ?, ?)
    """, (year, month, os.path.basename(filename), now_str, total_qty, total_sum))

    conn.commit()
    conn.close()
    backup_database(year, month)

# =====================================================================
# 4. KIRISH OYNASI (LOGIN)
# =====================================================================
class LoginWindow(QDialog):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Tizimga kirish — RIO va RIATM")
        self.setFixedSize(440, 480)
        self.setStyleSheet("""
            QDialog { background-color: #F4F7FA; }
            QLabel#title { font-size: 16px; font-weight: bold; color: #0F2C59; }
            QLabel#sub { font-size: 13px; color: #4A607A; }
            QLineEdit {
                padding: 10px 12px; border: 1px solid #CBD5E1; border-radius: 6px;
                background: #FFFFFF; font-size: 14px; color: #1E293B;
            }
            QLineEdit:focus { border: 1.5px solid #0284C7; }
            QPushButton {
                background-color: #0F2C59; color: white; font-size: 14px;
                font-weight: bold; padding: 11px; border-radius: 6px;
            }
            QPushButton:hover { background-color: #1A4384; }
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(36, 28, 36, 28)
        layout.setSpacing(14)

        logo_lbl = QLabel()
        logo_lbl.setAlignment(Qt.AlignCenter)
        if os.path.exists(LOGO_PATH):
            pix = QPixmap(LOGO_PATH).scaled(115, 115, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            logo_lbl.setPixmap(pix)
        layout.addWidget(logo_lbl)

        title = QLabel("RIO va RIATM Samarqand filiali\nPullik xizmat Buxgalteriya")
        title.setObjectName("title")
        title.setAlignment(Qt.AlignCenter)
        layout.addWidget(title)

        sub = QLabel("Hisobotlar va arxiv bazasiga kirish")
        sub.setObjectName("sub")
        sub.setAlignment(Qt.AlignCenter)
        layout.addWidget(sub)

        layout.addSpacing(8)
        self.login_input = QLineEdit()
        self.login_input.setPlaceholderText("Login")
        layout.addWidget(self.login_input)

        self.pass_input = QLineEdit()
        self.pass_input.setPlaceholderText("Parol")
        self.pass_input.setEchoMode(QLineEdit.Password)
        self.pass_input.returnPressed.connect(self.check_login)
        layout.addWidget(self.pass_input)

        self.btn_login = QPushButton("Tizimga kirish")
        self.btn_login.clicked.connect(self.check_login)
        layout.addWidget(self.btn_login)

    def check_login(self):
        if self.login_input.text().strip() == FIXED_LOGIN and self.pass_input.text() == FIXED_PASS:
            self.accept()
        else:
            QMessageBox.warning(self, "Xatolik", "Login yoki parol noto‘g‘ri kiritildi!")

# =====================================================================
# 5. YIL VA OYNI TASDIQLASH DIALOGI (FAYL YUKLASHDA)
# =====================================================================
class UploadConfirmDialog(QDialog):
    def __init__(self, filename: str, detected_year: int, detected_month: int, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Yuklanayotgan oy ma'lumotlari")
        self.setFixedSize(400, 220)
        layout = QFormLayout(self)
        layout.setContentsMargins(24, 24, 24, 24)
        layout.setSpacing(14)

        lbl_file = QLabel(os.path.basename(filename))
        lbl_file.setWordWrap(True)
        lbl_file.setStyleSheet("font-weight: bold; color: #0F2C59;")
        layout.addRow("Fayl:", lbl_file)

        self.year_spin = QSpinBox()
        self.year_spin.setRange(2020, 2050)
        self.year_spin.setValue(detected_year)
        layout.addRow("Yilni tanlang:", self.year_spin)

        self.month_combo = QComboBox()
        for m_num, m_name in OYLAR.items():
            self.month_combo.addItem(f"{m_num} - {m_name}", m_num)
        self.month_combo.setCurrentIndex(detected_month - 1)
        layout.addRow("Oyni tanlang:", self.month_combo)

        btn_box = QHBoxLayout()
        btn_ok = QPushButton("Bazaga saqlash")
        btn_ok.setStyleSheet("background:#0F766E; color:white; padding:8px 16px; font-weight:bold; border-radius:5px;")
        btn_ok.clicked.connect(self.accept)
        btn_cancel = QPushButton("Bekor qilish")
        btn_cancel.clicked.connect(self.reject)
        btn_box.addWidget(btn_cancel)
        btn_box.addWidget(btn_ok)
        layout.addRow(btn_box)

# =====================================================================
# 6. ASOSIY BUXGALTERIYA OYNASI
# =====================================================================
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(1280, 820)
        self.current_year = datetime.now().year
        self.current_mode = "month"   # 'month', '6m', '9m', '12m'
        self.current_month = datetime.now().month

        self.setStyleSheet("""
            QMainWindow { background-color: #F1F5F9; }
            QFrame#header { background-color: #0F2C59; border-bottom: 3px solid #0284C7; }
            QLabel#headerTitle { color: white; font-size: 18px; font-weight: bold; }
            QLabel#headerSub { color: #CBD5E1; font-size: 12px; }
            QFrame#controlPanel { background-color: white; border-radius: 8px; border: 1px solid #E2E8F0; }
            QPushButton#monthBtn {
                background-color: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 5px;
                padding: 7px 10px; font-size: 12px; color: #334155; font-weight: 600;
            }
            QPushButton#monthBtn:hover { background-color: #E0F2FE; border-color: #0284C7; }
            QPushButton#periodBtn {
                background-color: #EFF6FF; border: 1px solid #93C5FD; border-radius: 5px;
                padding: 8px 14px; font-size: 13px; color: #1E3A8A; font-weight: bold;
            }
            QPushButton#periodBtn:hover { background-color: #DBEAFE; }
            QPushButton#uploadBtn {
                background-color: #0F766E; color: white; border-radius: 6px;
                padding: 9px 16px; font-size: 13px; font-weight: bold;
            }
            QPushButton#uploadBtn:hover { background-color: #115E59; }
            QPushButton#exportBtn {
                background-color: #1D4ED8; color: white; border-radius: 6px;
                padding: 9px 16px; font-size: 13px; font-weight: bold;
            }
            QPushButton#exportBtn:hover { background-color: #1E40AF; }
            QTreeWidget {
                background-color: white; border: 1px solid #CBD5E1; border-radius: 8px;
                font-size: 13px; color: #0F172A;
            }
            QHeaderView::section {
                background-color: #E2E8F0; color: #0F172A; font-weight: bold;
                padding: 9px; border: none; border-right: 1px solid #CBD5E1;
            }
        """)

        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 12)
        main_layout.setSpacing(10)

        # --- YUQORI HEADER ---
        header = QFrame()
        header.setObjectName("header")
        header.setFixedHeight(74)
        h_layout = QHBoxLayout(header)
        h_layout.setContentsMargins(20, 8, 20, 8)

        logo_lbl = QLabel()
        if os.path.exists(LOGO_PATH):
            logo_lbl.setPixmap(QPixmap(LOGO_PATH).scaled(54, 54, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        h_layout.addWidget(logo_lbl)

        title_box = QVBoxLayout()
        t1 = QLabel("RIO va RIATM Samarqand filiali")
        t1.setObjectName("headerTitle")
        t2 = QLabel("Pullik xizmatlar va operatsiyalar bo‘yicha Buxgalteriya tahlil tizimi")
        t2.setObjectName("headerSub")
        title_box.addWidget(t1)
        title_box.addWidget(t2)
        h_layout.addLayout(title_box)
        h_layout.addStretch()

        self.btn_upload = QPushButton("+ Excel fayl yuklash")
        self.btn_upload.setObjectName("uploadBtn")
        self.btn_upload.clicked.connect(self.handle_upload)
        h_layout.addWidget(self.btn_upload)

        self.btn_export = QPushButton("Hisobotni Excelga yuklash")
        self.btn_export.setObjectName("exportBtn")
        self.btn_export.clicked.connect(self.export_current_report)
        h_layout.addWidget(self.btn_export)

        main_layout.addWidget(header)

        # --- BOSHQARUV PANELI (YIL, OYLAR, 6/9/12 OYLIK) ---
        ctrl_container = QWidget()
        ctrl_outer = QVBoxLayout(ctrl_container)
        ctrl_outer.setContentsMargins(16, 4, 16, 0)

        ctrl_panel = QFrame()
        ctrl_panel.setObjectName("controlPanel")
        cp_layout = QVBoxLayout(ctrl_panel)
        cp_layout.setContentsMargins(14, 12, 14, 12)
        cp_layout.setSpacing(10)

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("<b>Arxiv yili:</b>"))
        self.year_combo = QComboBox()
        self.year_combo.setMinimumWidth(100)
        self.year_combo.setStyleSheet("padding: 6px; font-size: 13px; font-weight: bold;")
        for y in range(2024, 2036):
            self.year_combo.addItem(str(y), y)
        self.year_combo.setCurrentText(str(self.current_year))
        self.year_combo.currentIndexChanged.connect(self.on_year_changed)
        row1.addWidget(self.year_combo)

        row1.addSpacing(20)
        self.btn_6m = QPushButton("6 oylik (Yanvar–Iyun)")
        self.btn_6m.setObjectName("periodBtn")
        self.btn_6m.clicked.connect(lambda: self.select_period("6m"))

        self.btn_9m = QPushButton("9 oylik (Yanvar–Sentabr)")
        self.btn_9m.setObjectName("periodBtn")
        self.btn_9m.clicked.connect(lambda: self.select_period("9m"))

        self.btn_12m = QPushButton("Yillik (12 oylik jamlanma)")
        self.btn_12m.setObjectName("periodBtn")
        self.btn_12m.clicked.connect(lambda: self.select_period("12m"))

        row1.addWidget(self.btn_6m)
        row1.addWidget(self.btn_9m)
        row1.addWidget(self.btn_12m)
        row1.addStretch()

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("Shifokor FIOsi yoki xizmat bo'yicha qidirish...")
        self.search_input.setMinimumWidth(280)
        self.search_input.setStyleSheet("padding: 7px 10px; border: 1px solid #CBD5E1; border-radius: 5px;")
        self.search_input.textChanged.connect(self.filter_tree)
        row1.addWidget(self.search_input)
        cp_layout.addLayout(row1)

        # 12 ta oy tugmalari
        row2 = QHBoxLayout()
        self.month_buttons = {}
        for m_num, m_name in OYLAR.items():
            btn = QPushButton(m_name)
            btn.setObjectName("monthBtn")
            btn.clicked.connect(lambda checked, m=m_num: self.select_month(m))
            self.month_buttons[m_num] = btn
            row2.addWidget(btn)
        cp_layout.addLayout(row2)
        ctrl_outer.addWidget(ctrl_panel)

        # --- UMUMIY STATISTIKA SATRI ---
        self.summary_lbl = QLabel()
        self.summary_lbl.setStyleSheet("""
            background-color: #FFFFFF; border-left: 5px solid #0284C7;
            padding: 10px 14px; border-radius: 6px; font-size: 14px; color: #0F172A;
        """)
        ctrl_outer.addWidget(self.summary_lbl)

        # --- ASOSIY HISOBOT DARAXTI (MUTAXASSISLIK -> SHIFOKOR -> XIZMATLAR) ---
        self.tree = QTreeWidget()
        self.tree.setColumnCount(3)
        self.tree.setHeaderLabels([
            "Mutaxassislik / Shifokor FIOsi / Ko‘rik (Xizmat) nomi",
            "Bajarilgan soni (Miqdori)",
            "Jami to‘langan summa"
        ])
        self.tree.header().setSectionResizeMode(0, QHeaderView.Stretch)
        self.tree.header().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tree.header().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.tree.setAlternatingRowColors(True)
        ctrl_outer.addWidget(self.tree)

        main_layout.addWidget(ctrl_container)

        self.refresh_month_buttons()
        self.load_report()

    def get_uploaded_months(self, year: int) -> set:
        conn = sqlite3.connect(DB_PATH)
        cur = conn.cursor()
        cur.execute("SELECT month FROM uploads WHERE year=?", (year,))
        res = {r[0] for r in cur.fetchall()}
        conn.close()
        return res

    def refresh_month_buttons(self):
        uploaded = self.get_uploaded_months(self.current_year)
        for m_num, btn in self.month_buttons.items():
            is_selected = (self.current_mode == "month" and self.current_month == m_num)
            has_data = m_num in uploaded
            label = f"✓ {OYLAR[m_num]}" if has_data else OYLAR[m_num]
            btn.setText(label)
            if is_selected:
                btn.setStyleSheet("background:#0F2C59; color:white; border:1px solid #0F2C59; border-radius:5px; padding:7px; font-weight:bold;")
            elif has_data:
                btn.setStyleSheet("background:#DCFCE7; color:#166534; border:1px solid #86EFAC; border-radius:5px; padding:7px; font-weight:bold;")
            else:
                btn.setStyleSheet("background:#F8FAFC; color:#64748B; border:1px solid #CBD5E1; border-radius:5px; padding:7px;")

    def on_year_changed(self):
        self.current_year = self.year_combo.currentData()
        self.refresh_month_buttons()
        self.load_report()

    def select_month(self, month: int):
        self.current_mode = "month"
        self.current_month = month
        self.refresh_month_buttons()
        self.load_report()

    def select_period(self, mode: str):
        self.current_mode = mode
        self.refresh_month_buttons()
        self.load_report()

    def handle_upload(self):
        filepath, _ = QFileDialog.getOpenFileName(
            self, "Kassa Excel faylini tanlang", "", "Excel fayllar (*.xlsx *.xls)"
        )
        if not filepath:
            return

        # Fayl nomidan yil va oyni avtomatik aniqlash (masalan: 2026-10-01)
        fname = os.path.basename(filepath)
        m = re.search(r'(20\d{2})[-_.](\d{2})', fname)
        det_year = int(m.group(1)) if m else self.current_year
        det_month = int(m.group(2)) if m else self.current_month

        dlg = UploadConfirmDialog(filepath, det_year, det_month, self)
        if dlg.exec() != QDialog.Accepted:
            return

        sel_year = dlg.year_spin.value()
        sel_month = dlg.month_combo.currentData()

        try:
            grouped_df = parse_excel_file(filepath)
            save_month_data(sel_year, sel_month, filepath, grouped_df)
            self.year_combo.setCurrentText(str(sel_year))
            self.current_year = sel_year
            self.select_month(sel_month)
            QMessageBox.information(
                self, "Muvaffaqiyatli saqlandi",
                f"{sel_year}-yil {OYLAR[sel_month]} oyi ma'lumotlari tozalandi va bazaga saqlandi!"
            )
        except Exception as e:
            QMessageBox.critical(self, "Faylni o‘qishda xatolik", str(e))

    def load_report(self):
        self.tree.clear()
        conn = sqlite3.connect(DB_PATH)
        cur = conn.cursor()

        if self.current_mode == "month":
            months = [self.current_month]
            period_title = f"{self.current_year}-yil {OYLAR[self.current_month]} oyi hisoboti"
        elif self.current_mode == "6m":
            months = list(range(1, 7))
            period_title = f"{self.current_year}-yil 6 oylik (Yanvar–Iyun) jamlanma hisoboti"
        elif self.current_mode == "9m":
            months = list(range(1, 10))
            period_title = f"{self.current_year}-yil 9 oylik (Yanvar–Sentabr) jamlanma hisoboti"
        else:
            months = list(range(1, 13))
            period_title = f"{self.current_year}-yil YILLIK (12 oylik) jamlanma hisoboti"

        placeholders = ",".join("?" for _ in months)
        query = f"""
            SELECT specialty, doctor, service_name, SUM(qty) as total_qty, SUM(amount) as total_amount
            FROM records
            WHERE year = ? AND month IN ({placeholders})
            GROUP BY specialty, doctor, service_name
        """
        cur.execute(query, [self.current_year] + months)
        rows = cur.fetchall()
        conn.close()

        if not rows:
            self.summary_lbl.setText(f"<b>{period_title}:</b> Ushbu davr uchun hali ma'lumot yuklanmagan.")
            return

        df = pd.DataFrame(rows, columns=['specialty', 'doctor', 'service_name', 'qty', 'amount'])
        grand_qty = df['qty'].sum()
        grand_sum = df['amount'].sum()
        doc_count = df['doctor'].nunique()

        self.summary_lbl.setText(
            f"<b>{period_title}</b> &nbsp;|&nbsp; "
            f"Shifokorlar: <b>{doc_count} nafar</b> &nbsp;|&nbsp; "
            f"Jami ko‘rik va operatsiyalar: <b>{format_int(grand_qty)} ta</b> &nbsp;|&nbsp; "
            f"Umumiy tushum: <b style='color:#0F766E;'>{format_money(grand_sum)}</b>"
        )

        # Mutaxassisliklar bo'yicha tartiblash (tushum yoki soni bo'yicha)
        spec_groups = (
            df.groupby('specialty', as_index=False)
            .agg(qty=('qty', 'sum'), amount=('amount', 'sum'))
            .sort_values('amount', ascending=False)
        )

        bold_spec = QFont("Segoe UI", 10, QFont.Bold)
        bold_doc = QFont("Segoe UI", 10, QFont.DemiBold)

        for _, s_row in spec_groups.iterrows():
            spec_name = s_row['specialty']
            spec_item = QTreeWidgetItem([
                f"📁  {spec_name.upper()}",
                f"{format_int(s_row['qty'])} ta",
                format_money(s_row['amount'])
            ])
            spec_item.setFont(0, bold_spec)
            spec_item.setFont(1, bold_spec)
            spec_item.setFont(2, bold_spec)
            spec_item.setBackground(0, QColor("#E2E8F0"))
            spec_item.setBackground(1, QColor("#E2E8F0"))
            spec_item.setBackground(2, QColor("#E2E8F0"))
            spec_item.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
            spec_item.setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)
            self.tree.addTopLevelItem(spec_item)
            spec_item.setExpanded(True)

            sub_df = df[df['specialty'] == spec_name]
            doc_groups = (
                sub_df.groupby('doctor', as_index=False)
                .agg(qty=('qty', 'sum'), amount=('amount', 'sum'))
                .sort_values('amount', ascending=False)
            )

            for _, d_row in doc_groups.iterrows():
                doc_name = d_row['doctor']
                doc_item = QTreeWidgetItem([
                    f"👨‍⚕️  {doc_name}   (Ko‘riklarni ko‘rish uchun bosing ▶)",
                    f"{format_int(d_row['qty'])} ta",
                    format_money(d_row['amount'])
                ])
                doc_item.setFont(0, bold_doc)
                doc_item.setFont(1, bold_doc)
                doc_item.setFont(2, bold_doc)
                doc_item.setBackground(0, QColor("#F8FAFC"))
                doc_item.setBackground(1, QColor("#F8FAFC"))
                doc_item.setBackground(2, QColor("#F8FAFC"))
                doc_item.setForeground(2, QColor("#0F2C59"))
                doc_item.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
                doc_item.setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)
                spec_item.addChild(doc_item)

                srv_df = (
                    sub_df[sub_df['doctor'] == doc_name]
                    .sort_values('qty', ascending=False)
                )
                for _, srv_row in srv_df.iterrows():
                    srv_item = QTreeWidgetItem([
                        f"      •  {srv_row['service_name']}",
                        f"{format_int(srv_row['qty'])} ta",
                        format_money(srv_row['amount'])
                    ])
                    srv_item.setTextAlignment(1, Qt.AlignRight | Qt.AlignVCenter)
                    srv_item.setTextAlignment(2, Qt.AlignRight | Qt.AlignVCenter)
                    doc_item.addChild(srv_item)

    def filter_tree(self, text: str):
        q = text.strip().lower()
        for i in range(self.tree.topLevelItemCount()):
            spec_item = self.tree.topLevelItem(i)
            spec_match = q in spec_item.text(0).lower()
            any_doc_visible = False

            for j in range(spec_item.childCount()):
                doc_item = spec_item.child(j)
                doc_match = q in doc_item.text(0).lower()
                any_srv_visible = False

                for k in range(doc_item.childCount()):
                    srv_item = doc_item.child(k)
                    srv_match = q in srv_item.text(0).lower()
                    srv_visible = (q == "") or spec_match or doc_match or srv_match
                    srv_item.setHidden(not srv_visible)
                    if srv_visible:
                        any_srv_visible = True

                doc_visible = (q == "") or spec_match or doc_match or any_srv_visible
                doc_item.setHidden(not doc_visible)
                if doc_visible:
                    any_doc_visible = True
                    if q != "":
                        doc_item.setExpanded(True)

            spec_item.setHidden(not ((q == "") or spec_match or any_doc_visible))

    def export_current_report(self):
        conn = sqlite3.connect(DB_PATH)
        if self.current_mode == "month":
            months = [self.current_month]
            tag = f"{self.current_year}_{OYLAR[self.current_month]}"
        elif self.current_mode == "6m":
            months = list(range(1, 7))
            tag = f"{self.current_year}_6_oylik"
        elif self.current_mode == "9m":
            months = list(range(1, 10))
            tag = f"{self.current_year}_9_oylik"
        else:
            months = list(range(1, 13))
            tag = f"{self.current_year}_Yillik"

        placeholders = ",".join("?" for _ in months)
        df = pd.read_sql_query(f"""
            SELECT specialty as Mutaxassislik,
                   doctor as "Ijrochi FIOsi",
                   service_name as "Xizmat nomi",
                   SUM(qty) as "Soni (Miqdori)",
                   SUM(amount) as "Jami summa (so'm)"
            FROM records
            WHERE year = ? AND month IN ({placeholders})
            GROUP BY specialty, doctor, service_name
            ORDER BY specialty, "Ijrochi FIOsi", "Soni (Miqdori)" DESC
        """, conn, params=[self.current_year] + months)
        conn.close()

        if df.empty:
            QMessageBox.warning(self, "Ma'lumot yo'q", "Eksport qilish uchun ma'lumot mavjud emas.")
            return

        save_path, _ = QFileDialog.getSaveFileName(
            self, "Hisobotni saqlash", f"RIO_RIATM_Hisobot_{tag}.xlsx", "Excel fayl (*.xlsx)"
        )
        if save_path:
            df.to_excel(save_path, index=False)
            QMessageBox.information(self, "Tayyor", f"Hisobot saqlandi:\n{save_path}")

if __name__ == "__main__":
    init_db()
    app = QApplication(sys.argv)
    app.setFont(QFont("Segoe UI", 10))

    login = LoginWindow()
    if login.exec() == QDialog.Accepted:
        win = MainWindow()
        win.show()
        sys.exit(app.exec())