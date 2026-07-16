import os
import sys
import time
import json
import sqlite3
import logging
import subprocess
from datetime import datetime

from PySide6.QtWidgets import (
    QMainWindow, QWidget, QHBoxLayout, QVBoxLayout, QFrame,
    QPushButton, QLabel, QStackedWidget, QTableWidget, QTableWidgetItem,
    QProgressBar, QLineEdit, QFileDialog, QCheckBox, QComboBox,
    QGroupBox, QFormLayout, QMessageBox, QApplication, QHeaderView,
    QAbstractItemView, QButtonGroup
)
from PySide6.QtCore import Qt, Signal, QThread, Slot, QSize
from PySide6.QtGui import QIcon, QFont, QPalette, QColor

# Import DragDropWidget
from ui.drag_drop_widget import DragDropWidget

# Import Converters
from converters.word_converter import convert_word_to_pdf
from converters.powerpoint_converter import convert_powerpoint_to_pdf
from converters.excel_converter import convert_excel_to_pdf
from converters.pdf_merge import merge_pdfs

logger = logging.getLogger(__name__)

# Directory for user settings and DB
APP_DIR = os.path.join(os.path.expanduser("~"), ".office_converter_pro")
os.makedirs(APP_DIR, exist_ok=True)
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
DB_PATH = os.path.join(APP_DIR, "history.db")

# ----------------- Database Manager -----------------
class HistoryManager:
    @staticmethod
    def initialize():
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                timestamp TEXT,
                filename TEXT,
                action_type TEXT,
                status TEXT,
                details TEXT
            )
        """)
        conn.commit()
        conn.close()

    @staticmethod
    def add_log(filename: str, action_type: str, status: str, details: str):
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cursor.execute(
            "INSERT INTO history (timestamp, filename, action_type, status, details) VALUES (?, ?, ?, ?, ?)",
            (timestamp, filename, action_type, status, details)
        )
        conn.commit()
        conn.close()

    @staticmethod
    def get_logs():
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT timestamp, filename, action_type, status, details FROM history ORDER BY id DESC")
        logs = cursor.fetchall()
        conn.close()
        return logs

    @staticmethod
    def clear_logs():
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("DELETE FROM history")
        conn.commit()
        conn.close()

# Initialize DB
HistoryManager.initialize()


# ----------------- Settings Manager -----------------
class SettingsManager:
    DEFAULT_SETTINGS = {
        "theme": "Dark",
        "language": "en",
        "default_output_folder": os.path.join(os.path.expanduser("~"), "Documents"),
        "remember_last_folder": True,
        "last_output_folder": "",
        "auto_open_folder": True
    }

    @classmethod
    def load(cls) -> dict:
        if os.path.exists(CONFIG_PATH):
            try:
                with open(CONFIG_PATH, "r") as f:
                    settings = json.load(f)
                    # Merge with default settings to ensure all keys exist
                    for k, v in cls.DEFAULT_SETTINGS.items():
                        if k not in settings:
                            settings[k] = v
                    return settings
            except Exception as e:
                logger.error(f"Error loading config: {e}")
        return cls.DEFAULT_SETTINGS.copy()

    @classmethod
    def save(cls, settings: dict):
        try:
            with open(CONFIG_PATH, "w") as f:
                json.dump(settings, f, indent=4)
        except Exception as e:
            logger.error(f"Error saving config: {e}")


# ----------------- Dynamic Translation Dictionary -----------------
TRANSLATIONS = {
    "en": {
        "app_title": "OfficeConverterPro",
        "btn_converter": "Document Converter",
        "btn_merger": "PDF Merger",
        "btn_history": "History & Logs",
        "btn_settings": "Settings",
        
        "tab_converter_title": "Document Converter",
        "tab_converter_subtitle": "Convert Word (.docx, .doc), PowerPoint (.pptx, .ppt), and Excel (.xlsx, .xls) files to PDF.",
        "drag_instructions_conv": "Drag & drop Office files here or click to browse",
        "drag_sub_conv": "Supported formats: .docx, .doc, .pptx, .ppt, .xlsx, .xls",
        "col_name": "File Name",
        "col_type": "Type",
        "col_size": "Size",
        "col_status": "Status",
        "col_actions": "Actions",
        "col_time": "Timestamp",
        "col_action_type": "Action",
        "col_details": "Details",
        
        "lbl_output_folder": "Output Folder:",
        "btn_browse": "Browse",
        "btn_clear": "Clear Queue",
        "btn_convert": "Convert",
        "chk_remember": "Remember last output folder",
        
        "tab_merger_title": "PDF Merger",
        "tab_merger_subtitle": "Merge multiple PDF documents into a single PDF file.",
        "drag_instructions_merge": "Drag & drop PDF files here or click to browse",
        "drag_sub_merge": "Supported format: .pdf only",
        "btn_move_up": "Move Up 🔼",
        "btn_move_down": "Move Down 🔽",
        "btn_merge": "Merge PDFs",
        
        "tab_history_title": "Conversion History",
        "tab_history_subtitle": "A database of all conversions performed by OfficeConverterPro.",
        "btn_clear_history": "Clear History",
        "btn_export_history": "Export to CSV",
        
        "tab_settings_title": "Application Settings",
        "tab_settings_subtitle": "Customize themes, languages, and conversion paths.",
        "grp_appearance": "Appearance & Language",
        "lbl_theme": "Theme Mode:",
        "lbl_language": "App Language:",
        "grp_defaults": "Path Configurations",
        "lbl_def_out": "Default Output Folder:",
        "chk_auto_open": "Auto-open output folder on completion",
        "grp_office_status": "MS Office COM Status",
        "lbl_office_desc": "Checking compatibility with Microsoft Office local installation...",
        "btn_save_settings": "Save Settings",
        
        "status_pending": "Pending",
        "status_converting": "Converting...",
        "status_merging": "Merging...",
        "status_completed": "Completed",
        "status_failed": "Failed",
        
        "msg_select_files": "Please add files to the queue first.",
        "msg_select_output": "Please select a valid output folder.",
        "msg_office_not_installed": "Warning: MS Office might not be fully installed. Office COM automation is required for conversions.",
        "msg_conversion_finished": "Conversion completed! Success: {}, Failed: {}",
        "msg_merge_finished": "PDF merge completed successfully!",
        "msg_merge_failed": "PDF merge failed: {}",
        "msg_com_error": "COM Error: Microsoft Office is required to run conversions.",
        
        "dialog_confirm": "Confirm",
        "dialog_clear_logs": "Are you sure you want to clear the conversion history?",
        "dialog_success": "Success",
        "dialog_error": "Error",
        "dialog_warning": "Warning",
        "dialog_info": "Information"
    },
    "ar": {
        "app_title": "أوفيس كونفرتر برو",
        "btn_converter": "محول المستندات",
        "btn_merger": "دمج ملفات PDF",
        "btn_history": "السجل والتقارير",
        "btn_settings": "الإعدادات",
        
        "tab_converter_title": "محول المستندات",
        "tab_converter_subtitle": "تحويل ملفات وورد (.docx, .doc)، بوربوينت (.pptx, .ppt)، وإكسل (.xlsx, .xls) إلى PDF.",
        "drag_instructions_conv": "اسحب وأسقط ملفات أوفيس هنا أو انقر للتصفح",
        "drag_sub_conv": "الصيغ المدعومة: .docx, .doc, .pptx, .ppt, .xlsx, .xls",
        "col_name": "اسم الملف",
        "col_type": "النوع",
        "col_size": "الحجم",
        "col_status": "الحالة",
        "col_actions": "الإجراءات",
        "col_time": "الوقت والتاريخ",
        "col_action_type": "العملية",
        "col_details": "التفاصيل",
        
        "lbl_output_folder": "مجلد المخرجات:",
        "btn_browse": "تصفح",
        "btn_clear": "مسح القائمة",
        "btn_convert": "بدء التحويل",
        "chk_remember": "تذكر آخر مجلد مخرجات",
        
        "tab_merger_title": "دمج ملفات PDF",
        "tab_merger_subtitle": "دمج ملفات PDF متعددة في ملف PDF واحد.",
        "drag_instructions_merge": "اسحب وأسقط ملفات PDF هنا أو انقر للتصفح",
        "drag_sub_merge": "الصيغة المدعومة: .pdf فقط",
        "btn_move_up": "نقل لأعلى 🔼",
        "btn_move_down": "نقل لأسفل 🔽",
        "btn_merge": "دمج الملفات",
        
        "tab_history_title": "سجل التحويلات",
        "tab_history_subtitle": "قاعدة بيانات لجميع عمليات التحويل التي تمت باستخدام البرنامج.",
        "btn_clear_history": "مسح السجل",
        "btn_export_history": "تصدير إلى CSV",
        
        "tab_settings_title": "إعدادات التطبيق",
        "tab_settings_subtitle": "تخصيص المظهر، اللغة، ومسارات المخرجات.",
        "grp_appearance": "المظهر واللغة",
        "lbl_theme": "وضع المظهر:",
        "lbl_language": "لغة التطبيق:",
        "grp_defaults": "تكوينات المسار",
        "lbl_def_out": "مجلد المخرجات الافتراضي:",
        "chk_auto_open": "فتح مجلد المخرجات تلقائياً عند الاكتمال",
        "grp_office_status": "حالة حزمة مايكروسوفت أوفيس COM",
        "lbl_office_desc": "جاري التحقق من تكامل حزمة مايكروسوفت أوفيس المثبتة...",
        "btn_save_settings": "حفظ الإعدادات",
        
        "status_pending": "قيد الانتظار",
        "status_converting": "جاري التحويل...",
        "status_merging": "جاري الدمج...",
        "status_completed": "اكتمل",
        "status_failed": "فشل",
        
        "msg_select_files": "يرجى إضافة ملفات إلى القائمة أولاً.",
        "msg_select_output": "يرجى اختيار مجلد مخرجات صالح.",
        "msg_office_not_installed": "تحذير: حزمة مايكروسوفت أوفيس قد لا تكون مثبتة بشكل كامل. تتطلب التحويلات تقنية COM لأوفيس.",
        "msg_conversion_finished": "اكتمل التحويل! نجح: {}، فشل: {}",
        "msg_merge_finished": "اكتمل دمج ملفات PDF بنجاح!",
        "msg_merge_failed": "فشل دمج ملفات PDF: {}",
        "msg_com_error": "خطأ COM: يجب تثبيت حزمة مايكروسوفت أوفيس للقيام بالتحويل.",
        
        "dialog_confirm": "تأكيد",
        "dialog_clear_logs": "هل أنت متأكد من رغبتك في مسح سجل التحويلات بالكامل؟",
        "dialog_success": "نجاح",
        "dialog_error": "خطأ",
        "dialog_warning": "تحذير",
        "dialog_info": "معلومات"
    }
}


# ----------------- Thread Workers -----------------

class ConversionWorker(QThread):
    progress_updated = Signal(int, int, str)       # current, total, file_name
    file_converted = Signal(str, str, str)        # file_name, status ("Completed", "Failed"), error_msg
    all_completed = Signal(int, int)              # success_count, fail_count

    def __init__(self, queue: list, output_folder: str):
        super().__init__()
        self.queue = queue
        self.output_folder = output_folder
        self.is_running = True

    def run(self):
        success_count = 0
        fail_count = 0
        total = len(self.queue)
        
        for idx, file_data in enumerate(self.queue):
            if not self.is_running:
                break
                
            file_path = file_data["path"]
            file_name = os.path.basename(file_path)
            self.progress_updated.emit(idx, total, file_name)
            
            ext = os.path.splitext(file_name)[1].lower()
            base_name = os.path.splitext(file_name)[0]
            output_pdf = os.path.join(self.output_folder, f"{base_name}.pdf")
            
            # Prevent overwriting an existing PDF file with itself
            if os.path.abspath(file_path) == os.path.abspath(output_pdf):
                output_pdf = os.path.join(self.output_folder, f"{base_name}_converted.pdf")
                
            try:
                start_time = time.time()
                if ext in [".docx", ".doc"]:
                    convert_word_to_pdf(file_path, output_pdf)
                elif ext in [".pptx", ".ppt"]:
                    convert_powerpoint_to_pdf(file_path, output_pdf)
                elif ext in [".xlsx", ".xls"]:
                    convert_excel_to_pdf(file_path, output_pdf)
                else:
                    raise ValueError(f"Unsupported file format: {ext}")
                
                duration = time.time() - start_time
                success_count += 1
                self.file_converted.emit(file_name, "Completed", f"Took {duration:.2f}s")
                HistoryManager.add_log(file_name, f"Convert ({ext.upper()})", "Completed", f"Converted to PDF in {duration:.2f}s")
                
            except Exception as e:
                fail_count += 1
                err_msg = str(e)
                self.file_converted.emit(file_name, "Failed", err_msg)
                HistoryManager.add_log(file_name, f"Convert ({ext.upper()})", "Failed", err_msg)
                
            # Allow a tiny pause between conversions
            time.sleep(0.5)
            
        self.progress_updated.emit(total, total, "")
        self.all_completed.emit(success_count, fail_count)

    def stop(self):
        self.is_running = False


class MergeWorker(QThread):
    merge_completed = Signal(bool, str)  # success, message

    def __init__(self, pdf_paths: list, output_path: str):
        super().__init__()
        self.pdf_paths = pdf_paths
        self.output_path = output_path

    def run(self):
        try:
            start_time = time.time()
            merge_pdfs(self.pdf_paths, self.output_path)
            duration = time.time() - start_time
            
            output_name = os.path.basename(self.output_path)
            details = f"Merged {len(self.pdf_paths)} files in {duration:.2f}s"
            HistoryManager.add_log(output_name, "Merge PDFs", "Completed", details)
            self.merge_completed.emit(True, details)
        except Exception as e:
            err_msg = str(e)
            HistoryManager.add_log("Merged PDF", "Merge PDFs", "Failed", err_msg)
            self.merge_completed.emit(False, err_msg)


# ----------------- Theme Style Palette Definitions -----------------
THEMES = {
    "Dark": {
        "{{BG_COLOR}}": "#1c1c1e",
        "{{SIDEBAR_BG}}": "#121214",
        "{{CARD_BG}}": "#2c2c2e",
        "{{BORDER_COLOR}}": "#3a3a3c",
        "{{TEXT_COLOR}}": "#ffffff",
        "{{TEXT_COLOR_SECONDARY}}": "#aeaeaf",
        "{{INPUT_BG}}": "#252528",
        "{{HOVER_BG}}": "#3a3a3c",
        "{{ACCENT_COLOR}}": "#0078d4",
        "{{ACCENT_HOVER}}": "#1084e3",
        "{{ACCENT_PRESSED}}": "#006cc0",
        "{{DANGER_COLOR}}": "#e81123",
        "{{DANGER_HOVER}}": "#f13e4b",
        "{{DRAG_DROP_BG}}": "#202022",
        "{{DRAG_DROP_BORDER}}": "#5a5a5d",
        "{{DRAG_DROP_HOVER_BG}}": "#272729"
    },
    "Light": {
        "{{BG_COLOR}}": "#f3f3f7",
        "{{SIDEBAR_BG}}": "#ffffff",
        "{{CARD_BG}}": "#ffffff",
        "{{BORDER_COLOR}}": "#e5e5ea",
        "{{TEXT_COLOR}}": "#000000",
        "{{TEXT_COLOR_SECONDARY}}": "#8e8e93",
        "{{INPUT_BG}}": "#fcfcfd",
        "{{HOVER_BG}}": "#f2f2f7",
        "{{ACCENT_COLOR}}": "#0078d4",
        "{{ACCENT_HOVER}}": "#006cc0",
        "{{ACCENT_PRESSED}}": "#005a9e",
        "{{DANGER_COLOR}}": "#d83b01",
        "{{DANGER_HOVER}}": "#b83201",
        "{{DRAG_DROP_BG}}": "#f9f9fb",
        "{{DRAG_DROP_BORDER}}": "#c8c8c8",
        "{{DRAG_DROP_HOVER_BG}}": "#f0f0f3"
    }
}


# ----------------- Main Window -----------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        
        # Load user settings
        self.settings = SettingsManager.load()
        self.lang = self.settings.get("language", "en")
        
        # Setup window properties
        self.setWindowTitle(TRANSLATIONS[self.lang]["app_title"])
        self.resize(1000, 680)
        self.setMinimumSize(900, 600)
        
        # Queues for conversions and merging
        self.conversion_queue = []
        self.merge_queue = []
        self.active_worker = None
        
        # Style sheet content
        self.style_template = ""
        self.load_styles_template()
        
        self.init_ui()
        self.apply_theme()
        self.apply_language()
        
        # Check COM objects compatibility asynchronously or on demand
        self.check_office_com_compatibility()

    def load_styles_template(self):
        try:
            qss_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "ui", "styles.qss")
            if os.path.exists(qss_path):
                with open(qss_path, "r", encoding="utf-8") as f:
                    self.style_template = f.read()
            else:
                logger.error("QSS template file not found.")
        except Exception as e:
            logger.error(f"Error loading styles: {e}")

    def apply_theme(self):
        theme_name = self.settings.get("theme", "Dark")
        if theme_name == "System":
            # Auto fallback to Dark/Light depending on system. Let's default to Dark for now.
            theme_name = "Dark"
            
        palette_map = THEMES.get(theme_name, THEMES["Dark"])
        
        # Substitute placeholders in QSS
        qss = self.style_template
        for placeholder, value in palette_map.items():
            qss = qss.replace(placeholder, value)
            
        self.setStyleSheet(qss)

    def apply_language(self):
        """Applies EN/AR language, triggers text translations, and flips layout directions."""
        self.lang = self.settings.get("language", "en")
        
        # Right-to-Left for Arabic
        if self.lang == "ar":
            QApplication.setLayoutDirection(Qt.RightToLeft)
        else:
            QApplication.setLayoutDirection(Qt.LeftToRight)
            
        t = TRANSLATIONS[self.lang]
        
        # Update Window title
        self.setWindowTitle(t["app_title"])
        
        # Update Sidebar button texts
        self.btn_conv.setText(f"🔄  {t['btn_converter']}")
        self.btn_merge.setText(f"🔗  {t['btn_merger']}")
        self.btn_hist.setText(f"📜  {t['btn_history']}")
        self.btn_sett.setText(f"⚙️  {t['btn_settings']}")
        self.sidebar_title.setText(t["app_title"])
        
        # Update Tab headers
        self.tab_conv_title.setText(t["tab_converter_title"])
        self.tab_conv_subtitle.setText(t["tab_converter_subtitle"])
        
        self.tab_merge_title.setText(t["tab_merger_title"])
        self.tab_merge_subtitle.setText(t["tab_merger_subtitle"])
        
        self.tab_hist_title.setText(t["tab_history_title"])
        self.tab_hist_subtitle.setText(t["tab_history_subtitle"])
        
        self.tab_sett_title.setText(t["tab_settings_title"])
        self.tab_sett_subtitle.setText(t["tab_settings_subtitle"])
        
        # Update Converter Tab Widgets
        self.conv_drag_drop.update_texts(t["drag_instructions_conv"], t["drag_sub_conv"])
        self.lbl_conv_output.setText(t["lbl_output_folder"])
        self.btn_conv_browse.setText(t["btn_browse"])
        self.btn_conv_clear.setText(t["btn_clear"])
        self.btn_conv_action.setText(t["btn_convert"])
        self.chk_conv_remember.setText(t["chk_remember"])
        
        headers_conv = [t["col_name"], t["col_type"], t["col_size"], t["col_status"], t["col_actions"]]
        self.table_conv.setHorizontalHeaderLabels(headers_conv)
        
        # Update Merger Tab Widgets
        self.merge_drag_drop.update_texts(t["drag_instructions_merge"], t["drag_sub_merge"])
        self.lbl_merge_output.setText(t["lbl_output_folder"])
        self.btn_merge_browse.setText(t["btn_browse"])
        self.btn_merge_clear.setText(t["btn_clear"])
        self.btn_merge_action.setText(t["btn_merge"])
        self.btn_move_up.setText(t["btn_move_up"])
        self.btn_move_down.setText(t["btn_move_down"])
        
        headers_merge = [t["col_name"], t["col_size"], t["col_actions"]]
        self.table_merge.setHorizontalHeaderLabels(headers_merge)
        
        # Update History Tab Widgets
        self.btn_clear_history.setText(t["btn_clear_history"])
        self.btn_export_history.setText(t["btn_export_history"])
        headers_hist = [t["col_time"], t["col_name"], t["col_action_type"], t["col_status"], t["col_details"]]
        self.table_hist.setHorizontalHeaderLabels(headers_hist)
        self.refresh_history_table()
        
        # Update Settings Tab Widgets
        self.grp_appearance.setTitle(t["grp_appearance"])
        self.lbl_theme.setText(t["lbl_theme"])
        self.lbl_language.setText(t["lbl_language"])
        
        self.grp_defaults.setTitle(t["grp_defaults"])
        self.lbl_def_out.setText(t["lbl_def_out"])
        self.btn_sett_browse.setText(t["btn_browse"])
        self.chk_auto_open.setText(t["chk_auto_open"])
        
        self.grp_office_status.setTitle(t["grp_office_status"])
        self.btn_save_settings.setText(t["btn_save_settings"])
        
        # Refill Combos with translated names
        self.combo_theme.clear()
        self.combo_theme.addItems(["Dark", "Light"])
        self.combo_theme.setCurrentText(self.settings.get("theme", "Dark"))
        
        self.combo_lang.clear()
        self.combo_lang.addItems(["English", "العربية"])
        self.combo_lang.setCurrentIndex(0 if self.lang == "en" else 1)

    def init_ui(self):
        """Initializes the main layout structures."""
        central_widget = QWidget(self)
        self.setCentralWidget(central_widget)
        
        main_layout = QHBoxLayout(central_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)
        
        # ----------------- SIDEBAR -----------------
        self.sidebar = QFrame(self)
        self.sidebar.setObjectName("SidebarFrame")
        sidebar_layout = QVBoxLayout(self.sidebar)
        sidebar_layout.setContentsMargins(0, 0, 0, 0)
        sidebar_layout.setSpacing(0)
        
        # Logo and Title
        logo_area = QVBoxLayout()
        logo_area.setContentsMargins(15, 15, 15, 10)
        logo_area.setAlignment(Qt.AlignCenter)
        
        self.logo_icon = QLabel("📄✨", self.sidebar)
        self.logo_icon.setObjectName("SidebarLogoLabel")
        self.logo_icon.setStyleSheet("font-size: 40px;")
        self.logo_icon.setAlignment(Qt.AlignCenter)
        logo_area.addWidget(self.logo_icon)
        
        self.sidebar_title = QLabel("OfficeConverterPro", self.sidebar)
        self.sidebar_title.setObjectName("SidebarTitleLabel")
        self.sidebar_title.setAlignment(Qt.AlignCenter)
        logo_area.addWidget(self.sidebar_title)
        
        sidebar_layout.addLayout(logo_area)
        
        # Navigation Buttons Group
        self.nav_group = QButtonGroup(self)
        self.nav_group.setExclusive(True)
        
        self.btn_conv = QPushButton(self.sidebar)
        self.btn_conv.setObjectName("btn_conv")
        self.btn_conv.setCheckable(True)
        self.btn_conv.setChecked(True)
        self.btn_conv.setMinimumHeight(45)
        self.btn_conv.setProperty("class", "SidebarBtn")
        self.nav_group.addButton(self.btn_conv, 0)
        sidebar_layout.addWidget(self.btn_conv)
        
        self.btn_merge = QPushButton(self.sidebar)
        self.btn_merge.setObjectName("btn_merge")
        self.btn_merge.setCheckable(True)
        self.btn_merge.setMinimumHeight(45)
        self.btn_merge.setProperty("class", "SidebarBtn")
        self.nav_group.addButton(self.btn_merge, 1)
        sidebar_layout.addWidget(self.btn_merge)
        
        self.btn_hist = QPushButton(self.sidebar)
        self.btn_hist.setObjectName("btn_hist")
        self.btn_hist.setCheckable(True)
        self.btn_hist.setMinimumHeight(45)
        self.btn_hist.setProperty("class", "SidebarBtn")
        self.nav_group.addButton(self.btn_hist, 2)
        sidebar_layout.addWidget(self.btn_hist)
        
        self.btn_sett = QPushButton(self.sidebar)
        self.btn_sett.setObjectName("btn_sett")
        self.btn_sett.setCheckable(True)
        self.btn_sett.setMinimumHeight(45)
        self.btn_sett.setProperty("class", "SidebarBtn")
        self.nav_group.addButton(self.btn_sett, 3)
        sidebar_layout.addWidget(self.btn_sett)
        
        sidebar_layout.addStretch()
        main_layout.addWidget(self.sidebar)
        
        # ----------------- CONTENT CONTAINER -----------------
        self.content_container = QFrame(self)
        self.content_container.setObjectName("ContentFrame")
        self.content_layout = QVBoxLayout(self.content_container)
        self.content_layout.setContentsMargins(15, 15, 15, 15)
        
        self.stacked_widget = QStackedWidget(self.content_container)
        self.content_layout.addWidget(self.stacked_widget)
        
        main_layout.addWidget(self.content_container)
        
        # Connect buttons to tab switching
        self.nav_group.idClicked.connect(self.switch_tab)
        
        # Add Pages
        self.setup_converter_tab()
        self.setup_merger_tab()
        self.setup_history_tab()
        self.setup_settings_tab()

    @Slot(int)
    def switch_tab(self, index: int):
        self.stacked_widget.setCurrentIndex(index)
        if index == 2:
            self.refresh_history_table()

    # ==========================================
    #             CONVERTER TAB SETUP
    # ==========================================
    def setup_converter_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # Header Info Card
        header_card = QFrame()
        header_card.setProperty("class", "CardFrame")
        header_layout = QVBoxLayout(header_card)
        self.tab_conv_title = QLabel("Document Converter", header_card)
        self.tab_conv_title.setProperty("class", "HeaderLabel")
        self.tab_conv_subtitle = QLabel("Convert Office documents directly to PDF", header_card)
        self.tab_conv_subtitle.setProperty("class", "SubHeaderLabel")
        header_layout.addWidget(self.tab_conv_title)
        header_layout.addWidget(self.tab_conv_subtitle)
        layout.addWidget(header_card)
        
        # Drag Drop widget
        self.conv_drag_drop = DragDropWidget(self, allowed_extensions=["docx", "doc", "pptx", "ppt", "xlsx", "xls"])
        self.conv_drag_drop.filesDropped.connect(self.add_files_to_converter_queue)
        self.conv_drag_drop.clicked.connect(self.browse_converter_files)
        layout.addWidget(self.conv_drag_drop)
        
        # Table queue list
        self.table_conv = QTableWidget(0, 5)
        self.table_conv.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_conv.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_conv.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_conv.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table_conv.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table_conv.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        layout.addWidget(self.table_conv)
        
        # Output folder row
        out_folder_card = QFrame()
        out_folder_card.setProperty("class", "CardFrame")
        out_folder_layout = QHBoxLayout(out_folder_card)
        out_folder_layout.setContentsMargins(10, 10, 10, 10)
        
        self.lbl_conv_output = QLabel("Output Folder:", out_folder_card)
        self.txt_conv_output = QLineEdit(out_folder_card)
        
        # Set default/last saved folder
        initial_folder = self.settings.get("last_output_folder") or self.settings.get("default_output_folder")
        if not initial_folder:
            initial_folder = os.path.join(os.path.expanduser("~"), "Documents")
        self.txt_conv_output.setText(initial_folder)
        
        self.btn_conv_browse = QPushButton("Browse", out_folder_card)
        self.btn_conv_browse.setProperty("class", "SecondaryBtn")
        self.btn_conv_browse.clicked.connect(self.browse_conv_output_folder)
        
        out_folder_layout.addWidget(self.lbl_conv_output)
        out_folder_layout.addWidget(self.txt_conv_output, 1)
        out_folder_layout.addWidget(self.btn_conv_browse)
        layout.addWidget(out_folder_card)
        
        # Footer Action Row
        action_layout = QHBoxLayout()
        self.chk_conv_remember = QCheckBox("Remember output folder")
        self.chk_conv_remember.setChecked(self.settings.get("remember_last_folder", True))
        self.chk_conv_remember.toggled.connect(self.save_remember_checkbox_state)
        
        self.btn_conv_clear = QPushButton("Clear Queue")
        self.btn_conv_clear.setProperty("class", "DangerBtn")
        self.btn_conv_clear.clicked.connect(self.clear_converter_queue)
        
        self.btn_conv_action = QPushButton("Convert")
        self.btn_conv_action.setProperty("class", "PrimaryBtn")
        self.btn_conv_action.setMinimumWidth(120)
        self.btn_conv_action.clicked.connect(self.start_conversion)
        
        action_layout.addWidget(self.chk_conv_remember)
        action_layout.addStretch()
        action_layout.addWidget(self.btn_conv_clear)
        action_layout.addWidget(self.btn_conv_action)
        layout.addLayout(action_layout)
        
        # Progress indicator
        self.progress_conv = QProgressBar()
        self.progress_conv.setValue(0)
        self.progress_conv.setVisible(False)
        layout.addWidget(self.progress_conv)
        
        self.stacked_widget.addWidget(page)

    # ==========================================
    #             PDF MERGER TAB SETUP
    # ==========================================
    def setup_merger_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # Header Info Card
        header_card = QFrame()
        header_card.setProperty("class", "CardFrame")
        header_layout = QVBoxLayout(header_card)
        self.tab_merge_title = QLabel("PDF Merger", header_card)
        self.tab_merge_title.setProperty("class", "HeaderLabel")
        self.tab_merge_subtitle = QLabel("Merge multiple PDF documents together", header_card)
        self.tab_merge_subtitle.setProperty("class", "SubHeaderLabel")
        header_layout.addWidget(self.tab_merge_title)
        header_layout.addWidget(self.tab_merge_subtitle)
        layout.addWidget(header_card)
        
        # Drag Drop widget
        self.merge_drag_drop = DragDropWidget(self, allowed_extensions=["pdf"])
        self.merge_drag_drop.filesDropped.connect(self.add_files_to_merge_queue)
        self.merge_drag_drop.clicked.connect(self.browse_merge_files)
        layout.addWidget(self.merge_drag_drop)
        
        # Middle Layout with table + ordering controls
        middle_layout = QHBoxLayout()
        self.table_merge = QTableWidget(0, 3)
        self.table_merge.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_merge.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_merge.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_merge.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.table_merge.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        middle_layout.addWidget(self.table_merge, 1)
        
        # Reorder buttons sidebar
        reorder_layout = QVBoxLayout()
        self.btn_move_up = QPushButton("Move Up 🔼")
        self.btn_move_up.setProperty("class", "SecondaryBtn")
        self.btn_move_up.clicked.connect(self.move_merge_item_up)
        
        self.btn_move_down = QPushButton("Move Down 🔽")
        self.btn_move_down.setProperty("class", "SecondaryBtn")
        self.btn_move_down.clicked.connect(self.move_merge_item_down)
        
        reorder_layout.addWidget(self.btn_move_up)
        reorder_layout.addWidget(self.btn_move_down)
        reorder_layout.addStretch()
        middle_layout.addLayout(reorder_layout)
        layout.addLayout(middle_layout)
        
        # Output folder row
        out_folder_card = QFrame()
        out_folder_card.setProperty("class", "CardFrame")
        out_folder_layout = QHBoxLayout(out_folder_card)
        out_folder_layout.setContentsMargins(10, 10, 10, 10)
        
        self.lbl_merge_output = QLabel("Output PDF Path:", out_folder_card)
        self.txt_merge_output = QLineEdit(out_folder_card)
        
        initial_folder = self.settings.get("last_output_folder") or self.settings.get("default_output_folder")
        if not initial_folder:
            initial_folder = os.path.join(os.path.expanduser("~"), "Documents")
        self.txt_merge_output.setText(os.path.join(initial_folder, "merged_document.pdf"))
        
        self.btn_merge_browse = QPushButton("Browse", out_folder_card)
        self.btn_merge_browse.setProperty("class", "SecondaryBtn")
        self.btn_merge_browse.clicked.connect(self.browse_merge_output_file)
        
        out_folder_layout.addWidget(self.lbl_merge_output)
        out_folder_layout.addWidget(self.txt_merge_output, 1)
        out_folder_layout.addWidget(self.btn_merge_browse)
        layout.addWidget(out_folder_card)
        
        # Footer Action Row
        action_layout = QHBoxLayout()
        self.btn_merge_clear = QPushButton("Clear Queue")
        self.btn_merge_clear.setProperty("class", "DangerBtn")
        self.btn_merge_clear.clicked.connect(self.clear_merge_queue)
        
        self.btn_merge_action = QPushButton("Merge PDFs")
        self.btn_merge_action.setProperty("class", "PrimaryBtn")
        self.btn_merge_action.setMinimumWidth(120)
        self.btn_merge_action.clicked.connect(self.start_merging)
        
        action_layout.addStretch()
        action_layout.addWidget(self.btn_merge_clear)
        action_layout.addWidget(self.btn_merge_action)
        layout.addLayout(action_layout)
        
        # Progress indicator
        self.progress_merge = QProgressBar()
        self.progress_merge.setValue(0)
        self.progress_merge.setVisible(False)
        layout.addWidget(self.progress_merge)
        
        self.stacked_widget.addWidget(page)

    # ==========================================
    #             HISTORY TAB SETUP
    # ==========================================
    def setup_history_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # Header Info Card
        header_card = QFrame()
        header_card.setProperty("class", "CardFrame")
        header_layout = QVBoxLayout(header_card)
        self.tab_hist_title = QLabel("Conversion History", header_card)
        self.tab_hist_title.setProperty("class", "HeaderLabel")
        self.tab_hist_subtitle = QLabel("Database showing past conversions logs and audits", header_card)
        self.tab_hist_subtitle.setProperty("class", "SubHeaderLabel")
        header_layout.addWidget(self.tab_hist_title)
        header_layout.addWidget(self.tab_hist_subtitle)
        layout.addWidget(header_card)
        
        # History Table
        self.table_hist = QTableWidget(0, 5)
        self.table_hist.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table_hist.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table_hist.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table_hist.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table_hist.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table_hist.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        layout.addWidget(self.table_hist)
        
        # Buttons Row
        btn_layout = QHBoxLayout()
        self.btn_clear_history = QPushButton("Clear History")
        self.btn_clear_history.setProperty("class", "DangerBtn")
        self.btn_clear_history.clicked.connect(self.clear_history)
        
        self.btn_export_history = QPushButton("Export to CSV")
        self.btn_export_history.setProperty("class", "SecondaryBtn")
        self.btn_export_history.clicked.connect(self.export_history_to_csv)
        
        btn_layout.addWidget(self.btn_clear_history)
        btn_layout.addStretch()
        btn_layout.addWidget(self.btn_export_history)
        layout.addLayout(btn_layout)
        
        self.stacked_widget.addWidget(page)

    # ==========================================
    #             SETTINGS TAB SETUP
    # ==========================================
    def setup_settings_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(0, 0, 0, 0)
        
        # Header Info Card
        header_card = QFrame()
        header_card.setProperty("class", "CardFrame")
        header_layout = QVBoxLayout(header_card)
        self.tab_sett_title = QLabel("Settings", header_card)
        self.tab_sett_title.setProperty("class", "HeaderLabel")
        self.tab_sett_subtitle = QLabel("Configure theme, language, and other preferences", header_card)
        self.tab_sett_subtitle.setProperty("class", "SubHeaderLabel")
        header_layout.addWidget(self.tab_sett_title)
        header_layout.addWidget(self.tab_sett_subtitle)
        layout.addWidget(header_card)
        
        # Form Content
        form_scroll = QFrame()
        form_scroll.setProperty("class", "CardFrame")
        form_layout = QVBoxLayout(form_scroll)
        
        # Group Box: Appearance & Language
        self.grp_appearance = QGroupBox("Appearance & Language", form_scroll)
        appearance_form = QFormLayout(self.grp_appearance)
        
        self.lbl_theme = QLabel("Theme Mode:", self.grp_appearance)
        self.combo_theme = QComboBox(self.grp_appearance)
        self.combo_theme.addItems(["Dark", "Light"])
        self.combo_theme.setCurrentText(self.settings.get("theme", "Dark"))
        appearance_form.addRow(self.lbl_theme, self.combo_theme)
        
        self.lbl_language = QLabel("App Language:", self.grp_appearance)
        self.combo_lang = QComboBox(self.grp_appearance)
        self.combo_lang.addItems(["English", "العربية"])
        self.combo_lang.setCurrentIndex(0 if self.lang == "en" else 1)
        appearance_form.addRow(self.lbl_language, self.combo_lang)
        
        form_layout.addWidget(self.grp_appearance)
        
        # Group Box: Defaults
        self.grp_defaults = QGroupBox("Path Configurations", form_scroll)
        defaults_form = QFormLayout(self.grp_defaults)
        
        self.lbl_def_out = QLabel("Default Output Folder:", self.grp_defaults)
        self.txt_def_out = QLineEdit(self.grp_defaults)
        self.txt_def_out.setText(self.settings.get("default_output_folder", ""))
        
        self.btn_sett_browse = QPushButton("Browse", self.grp_defaults)
        self.btn_sett_browse.setProperty("class", "SecondaryBtn")
        self.btn_sett_browse.clicked.connect(self.browse_default_output_folder)
        
        path_layout = QHBoxLayout()
        path_layout.addWidget(self.txt_def_out, 1)
        path_layout.addWidget(self.btn_sett_browse)
        defaults_form.addRow(self.lbl_def_out, path_layout)
        
        self.chk_auto_open = QCheckBox("Auto-open output folder on completion", self.grp_defaults)
        self.chk_auto_open.setChecked(self.settings.get("auto_open_folder", True))
        defaults_form.addRow(self.chk_auto_open)
        
        form_layout.addWidget(self.grp_defaults)
        
        # Group Box: System Info/COM Status
        self.grp_office_status = QGroupBox("MS Office COM Status", form_scroll)
        office_layout = QVBoxLayout(self.grp_office_status)
        self.lbl_word_status = QLabel("Word COM: Checking...", self.grp_office_status)
        self.lbl_ppt_status = QLabel("PowerPoint COM: Checking...", self.grp_office_status)
        self.lbl_excel_status = QLabel("Excel COM: Checking...", self.grp_office_status)
        office_layout.addWidget(self.lbl_word_status)
        office_layout.addWidget(self.lbl_ppt_status)
        office_layout.addWidget(self.lbl_excel_status)
        
        form_layout.addWidget(self.grp_office_status)
        form_layout.addStretch()
        layout.addWidget(form_scroll)
        
        # Save button
        self.btn_save_settings = QPushButton("Save Settings")
        self.btn_save_settings.setProperty("class", "PrimaryBtn")
        self.btn_save_settings.setMinimumHeight(40)
        self.btn_save_settings.clicked.connect(self.save_settings)
        layout.addWidget(self.btn_save_settings)
        
        self.stacked_widget.addWidget(page)

    # ==========================================
    #            LOGIC & EVENT HANDLING
    # ==========================================
    
    def check_office_com_compatibility(self):
        """Asynchronously tests if MS Office is installed and loaded."""
        # Simple windows registry checks or quick win32com test
        if sys.platform != "win32":
            self.lbl_word_status.setText("Word COM: Unsupported Platform")
            self.lbl_ppt_status.setText("PPT COM: Unsupported Platform")
            self.lbl_excel_status.setText("Excel COM: Unsupported Platform")
            return
            
        import win32com.client
        
        # Word Check
        try:
            word = win32com.client.Dispatch("Word.Application")
            word.Quit()
            self.lbl_word_status.setText("Word COM: ✅ Available")
            self.lbl_word_status.setStyleSheet("color: #107c41;")
        except Exception:
            self.lbl_word_status.setText("Word COM: ❌ Missing/Error")
            self.lbl_word_status.setStyleSheet("color: #e81123;")
            
        # PPT Check
        try:
            ppt = win32com.client.Dispatch("PowerPoint.Application")
            ppt.Quit()
            self.lbl_ppt_status.setText("PowerPoint COM: ✅ Available")
            self.lbl_ppt_status.setStyleSheet("color: #107c41;")
        except Exception:
            self.lbl_ppt_status.setText("PowerPoint COM: ❌ Missing/Error")
            self.lbl_ppt_status.setStyleSheet("color: #e81123;")
            
        # Excel Check
        try:
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Quit()
            self.lbl_excel_status.setText("Excel COM: ✅ Available")
            self.lbl_excel_status.setStyleSheet("color: #107c41;")
        except Exception:
            self.lbl_excel_status.setText("Excel COM: ❌ Missing/Error")
            self.lbl_excel_status.setStyleSheet("color: #e81123;")

    # --- Converter Tab logic ---
    def add_files_to_converter_queue(self, files: list):
        for path in files:
            # Check if file is already in queue
            if any(item["path"] == path for item in self.conversion_queue):
                continue
                
            file_name = os.path.basename(path)
            ext = os.path.splitext(file_name)[1].lower()
            
            # Format size nicely
            size_bytes = os.path.getsize(path)
            size_str = self.format_file_size(size_bytes)
            
            self.conversion_queue.append({
                "path": path,
                "type": ext.upper().lstrip('.'),
                "size": size_str,
                "status": TRANSLATIONS[self.lang]["status_pending"]
            })
            
        self.refresh_converter_table()

    def browse_converter_files(self):
        t = TRANSLATIONS[self.lang]
        files, _ = QFileDialog.getOpenFileNames(
            self,
            t["drag_instructions_conv"],
            "",
            "Office Documents (*.docx *.doc *.pptx *.ppt *.xlsx *.xls)"
        )
        if files:
            self.add_files_to_converter_queue(files)

    def refresh_converter_table(self):
        self.table_conv.setRowCount(0)
        for idx, item in enumerate(self.conversion_queue):
            row = self.table_conv.rowCount()
            self.table_conv.insertRow(row)
            
            # Filename
            self.table_conv.setItem(row, 0, QTableWidgetItem(os.path.basename(item["path"])))
            
            # Type
            item_type = QTableWidgetItem(item["type"])
            item_type.setTextAlignment(Qt.AlignCenter)
            self.table_conv.setItem(row, 1, item_type)
            
            # Size
            item_size = QTableWidgetItem(item["size"])
            item_size.setTextAlignment(Qt.AlignCenter)
            self.table_conv.setItem(row, 2, item_size)
            
            # Status
            status_item = QTableWidgetItem(item["status"])
            status_item.setTextAlignment(Qt.AlignCenter)
            if item["status"] == TRANSLATIONS[self.lang]["status_completed"]:
                status_item.setForeground(QColor("#107c41"))
            elif item["status"] == TRANSLATIONS[self.lang]["status_failed"]:
                status_item.setForeground(QColor("#e81123"))
            self.table_conv.setItem(row, 3, status_item)
            
            # Actions: Remove button
            remove_btn = QPushButton("❌")
            remove_btn.setToolTip("Remove from queue")
            remove_btn.setFlat(True)
            # Safe binding in loop
            remove_btn.clicked.connect(lambda checked=False, index=idx: self.remove_converter_item(index))
            self.table_conv.setCellWidget(row, 4, remove_btn)

    def remove_converter_item(self, index: int):
        if 0 <= index < len(self.conversion_queue):
            self.conversion_queue.pop(index)
            self.refresh_converter_table()

    def clear_converter_queue(self):
        self.conversion_queue.clear()
        self.refresh_converter_table()
        self.progress_conv.setValue(0)
        self.progress_conv.setVisible(False)

    def browse_conv_output_folder(self):
        folder = QFileDialog.getExistingDirectory(self, TRANSLATIONS[self.lang]["lbl_output_folder"])
        if folder:
            self.txt_conv_output.setText(folder)
            if self.chk_conv_remember.isChecked():
                self.settings["last_output_folder"] = folder
                SettingsManager.save(self.settings)

    def save_remember_checkbox_state(self, checked: bool):
        self.settings["remember_last_folder"] = checked
        if checked:
            self.settings["last_output_folder"] = self.txt_conv_output.text()
        else:
            self.settings["last_output_folder"] = ""
        SettingsManager.save(self.settings)

    def start_conversion(self):
        t = TRANSLATIONS[self.lang]
        if not self.conversion_queue:
            QMessageBox.warning(self, t["dialog_warning"], t["msg_select_files"])
            return
            
        output_folder = self.txt_conv_output.text().strip()
        if not output_folder or not os.path.exists(output_folder):
            QMessageBox.warning(self, t["dialog_warning"], t["msg_select_output"])
            return
            
        # Set up UI state
        self.btn_conv_action.setEnabled(False)
        self.btn_conv_clear.setEnabled(False)
        self.progress_conv.setValue(0)
        self.progress_conv.setVisible(True)
        
        # Reset statuses
        for item in self.conversion_queue:
            item["status"] = t["status_pending"]
        self.refresh_converter_table()
        
        # Spawn thread
        self.active_worker = ConversionWorker(self.conversion_queue, output_folder)
        self.active_worker.progress_updated.connect(self.on_conv_progress)
        self.active_worker.file_converted.connect(self.on_file_converted)
        self.active_worker.all_completed.connect(self.on_conv_all_completed)
        self.active_worker.start()

    @Slot(int, int, str)
    def on_conv_progress(self, current: int, total: int, file_name: str):
        t = TRANSLATIONS[self.lang]
        if total > 0:
            percentage = int((current / total) * 100)
            self.progress_conv.setValue(percentage)
            
        # Update current file status in queue to Converting
        if file_name:
            for item in self.conversion_queue:
                if os.path.basename(item["path"]) == file_name:
                    item["status"] = t["status_converting"]
                    break
            self.refresh_converter_table()

    @Slot(str, str, str)
    def on_file_converted(self, file_name: str, status: str, error_msg: str):
        t = TRANSLATIONS[self.lang]
        status_text = t["status_completed"] if status == "Completed" else t["status_failed"]
        
        for item in self.conversion_queue:
            if os.path.basename(item["path"]) == file_name:
                item["status"] = status_text
                break
        self.refresh_converter_table()

    @Slot(int, int)
    def on_conv_all_completed(self, success: int, fail: int):
        t = TRANSLATIONS[self.lang]
        self.btn_conv_action.setEnabled(True)
        self.btn_conv_clear.setEnabled(True)
        
        # Open folder on complete if setting is checked
        if self.settings.get("auto_open_folder", True) and success > 0:
            try:
                os.startfile(self.txt_conv_output.text())
            except Exception as e:
                logger.error(f"Error opening folder: {e}")
                
        QMessageBox.information(
            self,
            t["dialog_success"] if fail == 0 else t["dialog_warning"],
            t["msg_conversion_finished"].format(success, fail)
        )

    # --- PDF Merger Tab logic ---
    def add_files_to_merge_queue(self, files: list):
        for path in files:
            # Check if file is already in queue
            if any(item["path"] == path for item in self.merge_queue):
                continue
                
            file_name = os.path.basename(path)
            size_bytes = os.path.getsize(path)
            size_str = self.format_file_size(size_bytes)
            
            self.merge_queue.append({
                "path": path,
                "size": size_str
            })
            
        self.refresh_merge_table()

    def browse_merge_files(self):
        t = TRANSLATIONS[self.lang]
        files, _ = QFileDialog.getOpenFileNames(
            self,
            t["drag_instructions_merge"],
            "",
            "PDF Files (*.pdf)"
        )
        if files:
            self.add_files_to_merge_queue(files)

    def refresh_merge_table(self):
        self.table_merge.setRowCount(0)
        for idx, item in enumerate(self.merge_queue):
            row = self.table_merge.rowCount()
            self.table_merge.insertRow(row)
            
            # Filename
            self.table_merge.setItem(row, 0, QTableWidgetItem(os.path.basename(item["path"])))
            
            # Size
            item_size = QTableWidgetItem(item["size"])
            item_size.setTextAlignment(Qt.AlignCenter)
            self.table_merge.setItem(row, 1, item_size)
            
            # Remove Button
            remove_btn = QPushButton("❌")
            remove_btn.setToolTip("Remove from queue")
            remove_btn.setFlat(True)
            remove_btn.clicked.connect(lambda checked=False, index=idx: self.remove_merge_item(index))
            self.table_merge.setCellWidget(row, 2, remove_btn)

    def remove_merge_item(self, index: int):
        if 0 <= index < len(self.merge_queue):
            self.merge_queue.pop(index)
            self.refresh_merge_table()

    def clear_merge_queue(self):
        self.merge_queue.clear()
        self.refresh_merge_table()
        self.progress_merge.setValue(0)
        self.progress_merge.setVisible(False)

    def move_merge_item_up(self):
        row = self.table_merge.currentRow()
        if row > 0:
            self.merge_queue[row], self.merge_queue[row - 1] = self.merge_queue[row - 1], self.merge_queue[row]
            self.refresh_merge_table()
            self.table_merge.setCurrentCell(row - 1, 0)

    def move_merge_item_down(self):
        row = self.table_merge.currentRow()
        if 0 <= row < len(self.merge_queue) - 1:
            self.merge_queue[row], self.merge_queue[row + 1] = self.merge_queue[row + 1], self.merge_queue[row]
            self.refresh_merge_table()
            self.table_merge.setCurrentCell(row + 1, 0)

    def browse_merge_output_file(self):
        t = TRANSLATIONS[self.lang]
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            t["lbl_output_folder"],
            self.txt_merge_output.text(),
            "PDF Files (*.pdf)"
        )
        if file_path:
            self.txt_merge_output.setText(file_path)

    def start_merging(self):
        t = TRANSLATIONS[self.lang]
        if len(self.merge_queue) < 2:
            QMessageBox.warning(self, t["dialog_warning"], t["msg_select_files"])
            return
            
        output_path = self.txt_merge_output.text().strip()
        if not output_path:
            QMessageBox.warning(self, t["dialog_warning"], t["msg_select_output"])
            return
            
        # Ensure output folder directory exists
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        
        # Update UI state
        self.btn_merge_action.setEnabled(False)
        self.btn_merge_clear.setEnabled(False)
        self.progress_merge.setValue(50)  # Standard intermediate progress
        self.progress_merge.setVisible(True)
        
        pdf_paths = [item["path"] for item in self.merge_queue]
        
        self.active_worker = MergeWorker(pdf_paths, output_path)
        self.active_worker.merge_completed.connect(self.on_merge_completed)
        self.active_worker.start()

    @Slot(bool, str)
    def on_merge_completed(self, success: bool, msg: str):
        t = TRANSLATIONS[self.lang]
        self.btn_merge_action.setEnabled(True)
        self.btn_merge_clear.setEnabled(True)
        self.progress_merge.setValue(100)
        
        if success:
            if self.settings.get("auto_open_folder", True):
                try:
                    os.startfile(os.path.dirname(self.txt_merge_output.text()))
                except Exception as e:
                    logger.error(f"Error opening folder: {e}")
            QMessageBox.information(self, t["dialog_success"], t["msg_merge_finished"])
        else:
            QMessageBox.critical(self, t["dialog_error"], t["msg_merge_failed"].format(msg))

    # --- History Tab logic ---
    def refresh_history_table(self):
        self.table_hist.setRowCount(0)
        logs = HistoryManager.get_logs()
        
        for log in logs:
            row = self.table_hist.rowCount()
            self.table_hist.insertRow(row)
            
            timestamp, filename, action, status, details = log
            
            self.table_hist.setItem(row, 0, QTableWidgetItem(timestamp))
            self.table_hist.setItem(row, 1, QTableWidgetItem(filename))
            
            act_item = QTableWidgetItem(action)
            act_item.setTextAlignment(Qt.AlignCenter)
            self.table_hist.setItem(row, 2, act_item)
            
            stat_item = QTableWidgetItem(status)
            stat_item.setTextAlignment(Qt.AlignCenter)
            if status == "Completed":
                stat_item.setForeground(QColor("#107c41"))
            elif status == "Failed":
                stat_item.setForeground(QColor("#e81123"))
            self.table_hist.setItem(row, 3, stat_item)
            
            self.table_hist.setItem(row, 4, QTableWidgetItem(details))

    def clear_history(self):
        t = TRANSLATIONS[self.lang]
        confirm = QMessageBox.question(
            self,
            t["dialog_confirm"],
            t["dialog_clear_logs"],
            QMessageBox.Yes | QMessageBox.No
        )
        if confirm == QMessageBox.Yes:
            HistoryManager.clear_logs()
            self.refresh_history_table()

    def export_history_to_csv(self):
        t = TRANSLATIONS[self.lang]
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            t["btn_export_history"],
            os.path.join(os.path.expanduser("~"), "Documents", "conversion_history.csv"),
            "CSV Files (*.csv)"
        )
        if file_path:
            try:
                import csv
                logs = HistoryManager.get_logs()
                with open(file_path, "w", newline="", encoding="utf-8-sig") as f:
                    writer = csv.writer(f)
                    writer.writerow(["Timestamp", "File Name", "Action Type", "Status", "Details"])
                    for log in logs:
                        writer.writerow(log)
                QMessageBox.information(self, t["dialog_success"], t["dialog_success"])
            except Exception as e:
                QMessageBox.critical(self, t["dialog_error"], str(e))

    # --- Settings Tab logic ---
    def browse_default_output_folder(self):
        folder = QFileDialog.getExistingDirectory(self, TRANSLATIONS[self.lang]["lbl_def_out"])
        if folder:
            self.txt_def_out.setText(folder)

    def save_settings(self):
        t = TRANSLATIONS[self.lang]
        
        # Save fields to dict
        theme = self.combo_theme.currentText()
        lang_idx = self.combo_lang.currentIndex()
        lang_code = "en" if lang_idx == 0 else "ar"
        
        def_out = self.txt_def_out.text().strip()
        if def_out and not os.path.exists(def_out):
            QMessageBox.warning(self, t["dialog_warning"], t["msg_select_output"])
            return
            
        self.settings["theme"] = theme
        self.settings["language"] = lang_code
        self.settings["default_output_folder"] = def_out
        self.settings["auto_open_folder"] = self.chk_auto_open.isChecked()
        
        SettingsManager.save(self.settings)
        
        # Refresh current states
        self.apply_theme()
        self.apply_language()
        
        QMessageBox.information(self, t["dialog_success"], t["dialog_success"])

    # --- Utilities ---
    @staticmethod
    def format_file_size(size_bytes: int) -> str:
        if size_bytes < 1024:
            return f"{size_bytes} B"
        elif size_bytes < 1024 * 1024:
            return f"{size_bytes / 1024:.1f} KB"
        else:
            return f"{size_bytes / (1024 * 1024):.1f} MB"
            
    def closeEvent(self, event):
        """Clean up workers on close."""
        if self.active_worker and self.active_worker.isRunning():
            self.active_worker.terminate()
            self.active_worker.wait()
        event.accept()
