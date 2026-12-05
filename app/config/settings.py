# MailCraft — Dual-Mode Mass Mail & Invitation Label Automation
# Created by Danang Satria (https://github.com/Smurffahh/mailcraft)

__author__ = "Danang Satria"

import json
import math
import os
from pathlib import Path
import shutil
import sys
from typing import Any
from pydantic import BaseModel, Field

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
    BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", BASE_DIR))
    if not (BUNDLE_DIR / "app" / "assets").exists() and (BASE_DIR / "app" / "assets").exists():
        BUNDLE_DIR = BASE_DIR
else:
    BASE_DIR = Path(__file__).resolve().parent.parent.parent
    BUNDLE_DIR = BASE_DIR

ASSETS_DIR = BUNDLE_DIR / "app" / "assets"
FONTS_DIR = ASSETS_DIR / "fonts"
APP_ICON_ICO = ASSETS_DIR / "mailcraft.ico" if (ASSETS_DIR / "mailcraft.ico").exists() else ASSETS_DIR / "votermail.ico"
APP_ICON_PNG = ASSETS_DIR / "mailcraft.png" if (ASSETS_DIR / "mailcraft.png").exists() else ASSETS_DIR / "votermail.png"

DATA_DIR = BASE_DIR / "data"
TEMPLATES_DIR = DATA_DIR / "templates"
OUTPUT_DIR = DATA_DIR / "output"
TEMP_DIR = DATA_DIR / "temp"
LOGS_DIR = BASE_DIR / "logs"
CONFIG_FILE_PATH = BASE_DIR / "config.json"

for d in [DATA_DIR, TEMPLATES_DIR, OUTPUT_DIR, TEMP_DIR, LOGS_DIR]:
    d.mkdir(parents=True, exist_ok=True)

def get_default_word_path() -> str:
    real_doc = TEMPLATES_DIR / "SURAT PANGGILAN.doc"
    if real_doc.exists():
        return str(real_doc.resolve())
    sample_doc = TEMPLATES_DIR / "SAMPLE_SURAT_DUMMY.docx"
    if sample_doc.exists():
        return str(sample_doc.resolve())
    return ""

ADDRESS_FORMAT_FULL = "Lengkap (Alamat, RT / RW)"
ADDRESS_FORMAT_DUSUN_PATENT = "Dusun, RT / RW, Desa Karangjengkol"
ADDRESS_FORMAT_SHORT = "Ringkas (Hanya Alamat / Dusun)"

ADDRESS_FORMAT_OPTIONS = [
    ADDRESS_FORMAT_FULL,
    ADDRESS_FORMAT_DUSUN_PATENT,
    ADDRESS_FORMAT_SHORT,
]
DEFAULT_ADDRESS_FORMAT = ADDRESS_FORMAT_FULL
PATENTED_VILLAGE_NAME = "Desa Karangjengkol"

FILTER_MODE_ALL = "Semua Pemilih (Standar)"
FILTER_MODE_NUMBER = "Nomor Urut Tertentu"
FILTER_MODE_RT = "Khusus RT Tertentu"
FILTER_MODE_NAME = "Cari Nama Pemilih"

FILTER_MODE_OPTIONS = [
    FILTER_MODE_ALL,
    FILTER_MODE_NUMBER,
    FILTER_MODE_RT,
    FILTER_MODE_NAME,
]
DEFAULT_FILTER_MODE = FILTER_MODE_ALL

APP_MODE_MAILING = "Surat Massal"
APP_MODE_LABEL = "Label Undangan"
APP_MODE_OPTIONS = [APP_MODE_MAILING, APP_MODE_LABEL]

LABEL_ORIENTATION_LANDSCAPE = "landscape"
LABEL_ORIENTATION_PORTRAIT = "portrait"
LABEL_ORIENTATION_OPTIONS = [LABEL_ORIENTATION_LANDSCAPE, LABEL_ORIENTATION_PORTRAIT]
LABEL_FONT_OPTIONS = ["Inter", "Times New Roman", "Georgia", "Arial"]

LABEL_FILTER_ALL = "Semua Tamu"
LABEL_FILTER_NUMBER = "Rentang Nomor Urut"
LABEL_FILTER_NAME = "Cari Nama Tamu"
LABEL_FILTER_OPTIONS = [LABEL_FILTER_ALL, LABEL_FILTER_NUMBER, LABEL_FILTER_NAME]

DEFAULT_LABEL_PRESET = "103"
LABEL_PRESETS: dict[str, dict[str, Any]] = {
    "103": {
        "code": "103",
        "name": "Stiker Undangan No. 103 (32 × 64 mm • 12 Label)",
        # Sisi pendek: 1.5 + 4*32 + 3*2 + 1.5 = 137.0 mm; sisi panjang: 4.5 + 3*64 + 2*2 + 4.5 = 205.0 mm
        "sheet_short_mm": 137.0,
        "sheet_long_mm": 205.0,
        "label_short_mm": 32.0,
        "label_long_mm": 64.0,
        "margin_short_mm": 1.5,
        "margin_long_mm": 4.5,
        "gap_mm": 2.0,
        "count_short": 4,
        "count_long": 3,
        "labels_per_sheet": 12,
        "inner_pad_x_mm": 3.5,
        "inner_pad_y_mm": 2.5,
    }
}


def get_label_geometry(
    preset_code: str = DEFAULT_LABEL_PRESET,
    orientation: str = LABEL_ORIENTATION_LANDSCAPE,
) -> dict[str, Any]:
    preset = LABEL_PRESETS.get(preset_code, LABEL_PRESETS[DEFAULT_LABEL_PRESET])
    is_portrait = str(orientation).strip().lower() == LABEL_ORIENTATION_PORTRAIT

    if is_portrait:
        return {
            "preset_code": preset["code"],
            "orientation": LABEL_ORIENTATION_PORTRAIT,
            "page_width_mm": preset["sheet_short_mm"],
            "page_height_mm": preset["sheet_long_mm"],
            "cols": preset["count_short"],
            "rows": preset["count_long"],
            "cell_w_mm": preset["label_short_mm"],
            "cell_h_mm": preset["label_long_mm"],
            "margin_left_mm": preset["margin_short_mm"],
            "margin_top_mm": preset["margin_long_mm"],
            "gap_x_mm": preset["gap_mm"],
            "gap_y_mm": preset["gap_mm"],
            "logical_w_mm": preset["label_long_mm"],
            "logical_h_mm": preset["label_short_mm"],
            "inner_pad_x_mm": preset["inner_pad_x_mm"],
            "inner_pad_y_mm": preset["inner_pad_y_mm"],
            "labels_per_sheet": preset["labels_per_sheet"],
            "rotated": True,
        }

    return {
        "preset_code": preset["code"],
        "orientation": LABEL_ORIENTATION_LANDSCAPE,
        "page_width_mm": preset["sheet_long_mm"],
        "page_height_mm": preset["sheet_short_mm"],
        "cols": preset["count_long"],
        "rows": preset["count_short"],
        "cell_w_mm": preset["label_long_mm"],
        "cell_h_mm": preset["label_short_mm"],
        "margin_left_mm": preset["margin_long_mm"],
        "margin_top_mm": preset["margin_short_mm"],
        "gap_x_mm": preset["gap_mm"],
        "gap_y_mm": preset["gap_mm"],
        "logical_w_mm": preset["label_long_mm"],
        "logical_h_mm": preset["label_short_mm"],
        "inner_pad_x_mm": preset["inner_pad_x_mm"],
        "inner_pad_y_mm": preset["inner_pad_y_mm"],
        "labels_per_sheet": preset["labels_per_sheet"],
        "rotated": False,
    }

# Daur ulang Word COM tiap 400 lembar menjaga RAM datar di laptop Celeron 4 GB.
DEFAULT_PDF_BATCH_SHEETS = 50
MIN_PDF_BATCH_SHEETS = 25
WORD_COM_RECYCLE_SHEETS = 400


def get_optimal_batch_size(total_sheets: int) -> int:
    if total_sheets <= MIN_PDF_BATCH_SHEETS:
        return MIN_PDF_BATCH_SHEETS
    if total_sheets <= DEFAULT_PDF_BATCH_SHEETS:
        return total_sheets
    if total_sheets < DEFAULT_PDF_BATCH_SHEETS * 2:
        return max(MIN_PDF_BATCH_SHEETS, min(DEFAULT_PDF_BATCH_SHEETS, math.ceil(total_sheets / 2)))
    return DEFAULT_PDF_BATCH_SHEETS

def get_default_excel_path() -> str:
    real_excel = TEMPLATES_DIR / "DAFTAR PEMILIH TETAP DESA KARANGJENGKOL.xlsx"
    if real_excel.exists():
        return str(real_excel.resolve())
    sample_excel = TEMPLATES_DIR / "SAMPLE_DPT_DUMMY.xlsx"
    if sample_excel.exists():
        return str(sample_excel.resolve())
    return ""

def get_default_label_excel_path() -> str:
    sample_label = TEMPLATES_DIR / "SAMPLE_TAMU_UNDANGAN.xlsx"
    if sample_label.exists():
        return str(sample_label.resolve())
    return ""


def format_int_id(value: int | float | str | None) -> str:
    if value is None:
        return "0"
    try:
        val = int(value)
        return f"{val:,}".replace(",", ".")
    except (ValueError, TypeError):
        return str(value)

class AppConfig(BaseModel):
    word_path: str = Field(default_factory=get_default_word_path)
    excel_path: str = Field(default_factory=get_default_excel_path)
    output_dir: str = Field(default_factory=lambda: str(OUTPUT_DIR.resolve()))
    address_mode: str = DEFAULT_ADDRESS_FORMAT
    enable_pdf_verification: bool = True
    theme_mode: str = "Dark"
    app_mode: str = APP_MODE_MAILING
    label_excel_path: str = Field(default_factory=get_default_label_excel_path)
    label_preset: str = DEFAULT_LABEL_PRESET
    label_orientation: str = LABEL_ORIENTATION_LANDSCAPE
    label_font: str = "Inter"
    label_show_di: bool = True
    label_empty_place: str = "Tempat"
    label_uppercase: bool = False
    label_show_yth: bool = False
    label_start_slot: int = 1
    label_offset_x_mm: float = 0.0
    label_offset_y_mm: float = 0.0

def _is_safe_local_path(path_str: str) -> bool:
    if not path_str or not isinstance(path_str, str):
        return False
    if path_str.startswith(("\\\\", "//")):
        return False
    p = Path(path_str)
    try:
        if p.is_symlink():
            return False
        return p.exists()
    except Exception:
        return False

def load_app_config() -> AppConfig:
    if CONFIG_FILE_PATH.exists():
        try:
            if CONFIG_FILE_PATH.is_symlink():
                raise PermissionError("config.json berupa symlink tidak diizinkan.")
            if CONFIG_FILE_PATH.stat().st_size > 64 * 1024:
                raise ValueError("Ukuran config.json melebihi batas 64 KB.")

            with open(CONFIG_FILE_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)

            excel = data.get("excel_path", "")
            if not _is_safe_local_path(excel):
                data["excel_path"] = get_default_excel_path()

            word = data.get("word_path", "")
            if not _is_safe_local_path(word):
                data["word_path"] = get_default_word_path()

            out = data.get("output_dir", "")
            if not _is_safe_local_path(out):
                data["output_dir"] = str(OUTPUT_DIR.resolve())

            addr = data.get("address_mode", "")
            if addr not in ADDRESS_FORMAT_OPTIONS:
                data["address_mode"] = DEFAULT_ADDRESS_FORMAT

            lbl_xl = data.get("label_excel_path", "")
            if not _is_safe_local_path(lbl_xl):
                data["label_excel_path"] = get_default_label_excel_path()

            if data.get("app_mode") not in APP_MODE_OPTIONS:
                data["app_mode"] = APP_MODE_MAILING
            if data.get("label_preset") not in LABEL_PRESETS:
                data["label_preset"] = DEFAULT_LABEL_PRESET
            if data.get("label_orientation") not in LABEL_ORIENTATION_OPTIONS:
                data["label_orientation"] = LABEL_ORIENTATION_LANDSCAPE
            if data.get("label_font") not in LABEL_FONT_OPTIONS:
                data["label_font"] = "Inter"
            try:
                slot = int(data.get("label_start_slot", 1))
                data["label_start_slot"] = max(1, min(12, slot))
            except Exception:
                data["label_start_slot"] = 1
            for off_k in ("label_offset_x_mm", "label_offset_y_mm"):
                try:
                    val = float(data.get(off_k, 0.0))
                    data[off_k] = max(-10.0, min(10.0, val))
                except Exception:
                    data[off_k] = 0.0

            return AppConfig(**data)
        except Exception:
            pass
    cfg = AppConfig()
    save_app_config(cfg)
    return cfg

def save_app_config(cfg: AppConfig) -> bool:
    try:
        with open(CONFIG_FILE_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg.model_dump(), f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False

def clean_temp_dir() -> None:
    if TEMP_DIR.exists():
        for item in TEMP_DIR.iterdir():
            if item.name == ".gitkeep":
                continue
            try:
                if item.is_file():
                    item.unlink(missing_ok=True)
                elif item.is_dir():
                    shutil.rmtree(item, ignore_errors=True)
            except Exception:
                pass
