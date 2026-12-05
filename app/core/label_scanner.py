# MailCraft — Dual-Mode Mass Mail & Invitation Label Automation
# Created by Danang Satria (https://github.com/Smurffahh/mailcraft)

__author__ = "Danang Satria"

import hashlib
import math
import os
from pathlib import Path
import re
from typing import Any
import openpyxl
import pandas as pd
from pydantic import BaseModel, Field

from app.config.settings import (
    LABEL_FILTER_ALL,
    LABEL_FILTER_NAME,
    LABEL_FILTER_NUMBER,
)
from app.core.excel_scanner import (
    ScanIssue,
    is_blocked_pii,
    parse_name_filter_query,
    parse_number_filter_query,
)
from app.core.security import EXCEL_FORMULA_ERRORS, sanitize_filename

NAME_ALIASES = (
    "nama tamu",
    "nama terundang",
    "nama lengkap",
    "nama pemilih",
    "nama warga",
    "nama",
    "tamu",
    "kepada",
    "penerima",
)

PLACE_ALIASES = (
    "alamat terundang",
    "alamat / tempat",
    "alamat/tempat",
    "tempat tinggal",
    "alamat",
    "tempat",
    "lokasi",
    "keterangan",
    "domisili",
    "instansi",
    "di",
)

NO_ALIASES = ("no urut", "nomor urut", "nomor", "no.", "no", "id")

EMPTY_PLACEHOLDERS = {"-", "--", "---", "n/a", "na", "null", "none", "nan", "kosong"}
RECAP_ROW_KEYWORDS = (
    "jumlah tamu",
    "jumlah pemilih",
    "total tamu",
    "status perkawinan",
    "panitia pelaksana",
    "mengetahui",
)
SKIP_SHEET_KEYWORDS = ("rekap", "summary", "cover", "petunjuk", "instruksi")
NIK_16_PATTERN = re.compile(r"^\d{16}$")


class LabelGuest(BaseModel):
    nomor: str
    nama: str
    tempat: str = ""
    sheet_name: str = ""
    row_index: int = 0


class LabelSheetSummary(BaseModel):
    sheet_name: str
    is_guest_sheet: bool = True
    is_selected: bool = True
    total_guests: int = 0
    expected_sheets_103: int = 0
    guests: list[LabelGuest] = Field(default_factory=list)
    issues: list[ScanIssue] = Field(default_factory=list)
    header_row_index: int | None = None
    detection_mode: str = "HEADER"


class LabelScanResult(BaseModel):
    is_valid: bool = True
    total_sheets: int = 0
    total_guests: int = 0
    total_sheets_103: int = 0
    sheet_summaries: list[LabelSheetSummary] = Field(default_factory=list)
    all_issues: list[ScanIssue] = Field(default_factory=list)
    preview_samples: list[LabelGuest] = Field(default_factory=list)
    format_status_text: str = ""


def sanitize_label_text(val: Any, max_len: int = 160) -> str:
    if val is None:
        return ""
    text = str(val)
    text = re.sub(r"[\x00-\x1f\x7f-\x9f\u200b-\u200f\u2028-\u202f\u2060-\u206f]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    if not text:
        return ""

    lower = text.lower()
    if text.upper() in EXCEL_FORMULA_ERRORS or lower in EMPTY_PLACEHOLDERS:
        return ""

    # Netralkan prefix rumus Excel agar simbol berbahaya tidak lolos sebagai perintah aktif.
    if text[0] in ("=", "@") or re.match(r"^[+\-]\s*[A-Za-z_(]", text):
        text = text.lstrip("=+@- ").strip()
        if not text:
            return ""

    if len(text) > max_len:
        text = text[: max_len - 3].rstrip() + "..."
    return text


def get_label_excel_fingerprint(file_path: str) -> tuple[str, float, int]:
    p = Path(file_path)
    if not p.exists():
        return ("", 0.0, 0)
    mtime = p.stat().st_mtime
    size = p.stat().st_size
    hasher = hashlib.sha256()
    with open(p, "rb") as f:
        while chunk := f.read(65536):
            hasher.update(chunk)
    return (hasher.hexdigest(), mtime, size)


def _match_alias(cell_text: str, aliases: tuple[str, ...]) -> bool:
    cl = re.sub(r"\s+", " ", str(cell_text or "").strip().lower())
    if not cl or is_blocked_pii(cl):
        return False
    for alias in aliases:
        if len(alias) <= 2:
            if cl == alias:
                return True
        else:
            if (
                cl == alias
                or cl.startswith(alias + " ")
                or cl.endswith(" " + alias)
                or f"({alias})" in cl
                or f"/ {alias}" in cl
                or f"/{alias}" in cl
            ):
                return True
    return False


def _detect_label_columns(rows: list[list[str]]) -> tuple[int | None, dict[str, int], int, str]:
    best_row_idx: int | None = None
    best_score = -1
    best_map: dict[str, int] = {}

    max_search = min(20, len(rows))
    for r_idx in range(max_search):
        row = rows[r_idx]
        matches: dict[str, int] = {}
        for c_idx, raw_cell in enumerate(row):
            cell = str(raw_cell or "").strip()
            if not cell or is_blocked_pii(cell):
                continue
            if "nama" not in matches and _match_alias(cell, NAME_ALIASES):
                matches["nama"] = c_idx
            elif "tempat" not in matches and _match_alias(cell, PLACE_ALIASES):
                matches["tempat"] = c_idx
            elif "no" not in matches and _match_alias(cell, NO_ALIASES):
                matches["no"] = c_idx

        if "nama" not in matches:
            continue

        score = len(matches) + (2 if "tempat" in matches else 1)
        if score > best_score:
            best_score = score
            best_row_idx = r_idx
            best_map = matches

    if best_row_idx is not None and "nama" in best_map:
        data_start = best_row_idx + 1
        if data_start < len(rows):
            next_row = [str(c or "").strip() for c in rows[data_start][:6]]
            seq_cnt = sum(1 for idx, val in enumerate(next_row) if val == str(idx + 1))
            if seq_cnt >= 2:
                data_start += 1
        return best_row_idx, best_map, data_start, "HEADER"

    # Fallback tanpa header: kenali susunan 1 kolom (Nama) atau 2-3 kolom (No/Nama/Tempat)
    first_data_row = None
    for r_idx, row in enumerate(rows):
        if any(str(c or "").strip() for c in row):
            first_data_row = r_idx
            break

    if first_data_row is None:
        return None, {}, 0, "KOSONG"

    sample_rows = [r for r in rows[first_data_row:first_data_row + 15] if any(str(c or "").strip() for c in r)]
    max_cols = max((len(r) for r in sample_rows), default=0)
    non_pii_cols: list[int] = []
    for c_idx in range(max_cols):
        col_vals = [str(r[c_idx]).strip() for r in sample_rows if c_idx < len(r) and str(r[c_idx]).strip()]
        if not col_vals:
            continue
        nik_ratio = sum(1 for v in col_vals if NIK_16_PATTERN.match(v)) / len(col_vals)
        if nik_ratio >= 0.5:
            continue
        non_pii_cols.append(c_idx)

    if not non_pii_cols:
        return None, {}, 0, "KOSONG"

    fallback_map: dict[str, int] = {}
    if len(non_pii_cols) == 1:
        fallback_map["nama"] = non_pii_cols[0]
    else:
        c0 = non_pii_cols[0]
        c0_vals = [str(r[c0]).strip() for r in sample_rows if c0 < len(r) and str(r[c0]).strip()]
        c0_digits = sum(1 for v in c0_vals if v.isdigit() and len(v) <= 5)
        if c0_vals and (c0_digits / len(c0_vals)) >= 0.7 and len(non_pii_cols) >= 2:
            fallback_map["no"] = c0
            fallback_map["nama"] = non_pii_cols[1]
            if len(non_pii_cols) >= 3:
                fallback_map["tempat"] = non_pii_cols[2]
        else:
            fallback_map["nama"] = non_pii_cols[0]
            fallback_map["tempat"] = non_pii_cols[1]

    return None, fallback_map, first_data_row, "TANPA_HEADER"


def _read_workbook_sheets(file_path: str) -> dict[str, list[list[str]]]:
    ext = Path(file_path).suffix.lower()
    sheets_data: dict[str, list[list[str]]] = {}

    if ext == ".xls":
        with pd.ExcelFile(file_path) as xl:
            for s_name in xl.sheet_names:
                df = xl.parse(sheet_name=s_name, header=None, dtype=str, keep_default_na=False)
                sheets_data[s_name] = [
                    [str(df.iloc[r, c]).strip() for c in range(df.shape[1])]
                    for r in range(len(df))
                ]
        return sheets_data

    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    try:
        for s_name in wb.sheetnames:
            ws = wb[s_name]
            rows: list[list[str]] = []
            for row_vals in ws.iter_rows(values_only=True):
                cleaned = ["" if v is None else str(v).strip() for v in row_vals]
                rows.append(cleaned)
            sheets_data[s_name] = rows
    finally:
        wb.close()

    return sheets_data


def scan_label_excel(file_path: str, start_slot: int = 1) -> LabelScanResult:
    if not file_path or not os.path.exists(file_path):
        return LabelScanResult(
            is_valid=False,
            all_issues=[ScanIssue(sheet_name="", row_index=0, column_name="File", issue="Berkas Excel tamu tidak ditemukan.")],
        )

    p = Path(file_path)
    if p.is_symlink():
        return LabelScanResult(
            is_valid=False,
            all_issues=[ScanIssue(sheet_name="", row_index=0, column_name="File", issue="Berkas symlink tidak diizinkan demi keamanan.")],
        )

    file_size = os.path.getsize(file_path)
    if file_size > 150 * 1024 * 1024:
        return LabelScanResult(
            is_valid=False,
            all_issues=[
                ScanIssue(
                    sheet_name="",
                    row_index=0,
                    column_name="File",
                    issue=f"Ukuran berkas terlalu besar ({file_size / (1024 * 1024):.1f} MB, maksimal 150 MB).",
                )
            ],
        )

    try:
        with open(file_path, "rb") as f:
            f.read(1024)
    except (PermissionError, OSError):
        return LabelScanResult(
            is_valid=False,
            all_issues=[
                ScanIssue(
                    sheet_name="",
                    row_index=0,
                    column_name="File",
                    issue=f"Berkas '{p.name}' sedang terbuka di program lain. Tutup Excel terlebih dahulu lalu scan ulang.",
                )
            ],
        )

    sheets_raw = _read_workbook_sheets(file_path)
    slot_offset = max(0, min(11, int(start_slot) - 1))

    summaries: list[LabelSheetSummary] = []
    all_issues: list[ScanIssue] = []
    preview_samples: list[LabelGuest] = []
    total_guests = 0

    for sheet_name, rows in sheets_raw.items():
        if any(k in sheet_name.lower() for k in SKIP_SHEET_KEYWORDS):
            summaries.append(
                LabelSheetSummary(
                    sheet_name=sheet_name,
                    is_guest_sheet=False,
                    is_selected=False,
                    detection_mode="DIABAIKAN",
                )
            )
            continue

        header_idx, col_map, data_start, detect_mode = _detect_label_columns(rows)
        if "nama" not in col_map:
            summaries.append(
                LabelSheetSummary(
                    sheet_name=sheet_name,
                    is_guest_sheet=False,
                    is_selected=False,
                    detection_mode="KOSONG",
                )
            )
            continue

        nama_col = col_map["nama"]
        tempat_col = col_map.get("tempat")
        no_col = col_map.get("no")

        guests: list[LabelGuest] = []
        sheet_issues: list[ScanIssue] = []

        for r_idx in range(data_start, len(rows)):
            row = rows[r_idx]
            raw_nama = row[nama_col] if nama_col < len(row) else ""
            raw_tempat = row[tempat_col] if (tempat_col is not None and tempat_col < len(row)) else ""
            raw_no = row[no_col] if (no_col is not None and no_col < len(row)) else ""

            combined_lower = " ".join(str(c or "").lower() for c in row[:4])
            if any(kw in combined_lower for kw in RECAP_ROW_KEYWORDS):
                continue

            nama = sanitize_label_text(raw_nama)
            tempat = sanitize_label_text(raw_tempat)
            no_clean = sanitize_label_text(raw_no, max_len=20)

            if not nama:
                continue

            if no_clean.isdigit():
                nomor = str(int(no_clean))
            else:
                nomor = no_clean if no_clean else str(len(guests) + 1)

            guest = LabelGuest(
                nomor=nomor,
                nama=nama,
                tempat=tempat,
                sheet_name=sheet_name,
                row_index=r_idx + 1,
            )
            guests.append(guest)

        g_count = len(guests)
        sheets_103 = math.ceil((slot_offset + g_count) / 12) if g_count > 0 else 0

        summary = LabelSheetSummary(
            sheet_name=sheet_name,
            is_guest_sheet=g_count > 0,
            is_selected=g_count > 0,
            total_guests=g_count,
            expected_sheets_103=sheets_103,
            guests=guests,
            issues=sheet_issues,
            header_row_index=header_idx,
            detection_mode=detect_mode,
        )
        summaries.append(summary)
        all_issues.extend(sheet_issues)

        if g_count > 0:
            total_guests += g_count
            if len(preview_samples) < 25:
                preview_samples.extend(guests[: 25 - len(preview_samples)])

    active_sheets = [s for s in summaries if s.is_guest_sheet]
    is_valid = len(active_sheets) > 0
    total_sheets_103 = math.ceil((slot_offset + total_guests) / 12) if total_guests > 0 else 0

    if is_valid:
        status_txt = f"✓ {len(active_sheets)} Kelompok • {total_guests:,} Tamu".replace(",", ".")
    else:
        status_txt = "• Tidak ada daftar tamu valid di file Excel"

    return LabelScanResult(
        is_valid=is_valid,
        total_sheets=len(active_sheets),
        total_guests=total_guests,
        total_sheets_103=total_sheets_103,
        sheet_summaries=summaries,
        all_issues=all_issues,
        preview_samples=preview_samples,
        format_status_text=status_txt,
    )


def apply_label_filter(
    guests: list[LabelGuest],
    filter_mode: str = LABEL_FILTER_ALL,
    filter_query: str = "",
) -> list[LabelGuest]:
    query_str = str(filter_query or "").strip()
    if filter_mode == LABEL_FILTER_ALL or not query_str:
        return list(guests)

    if filter_mode == LABEL_FILTER_NUMBER:
        target_nums = parse_number_filter_query(query_str)
        if not target_nums:
            return []
        matched: list[LabelGuest] = []
        for g in guests:
            m = re.search(r"\d+", str(g.nomor or ""))
            if m and int(m.group()) in target_nums:
                matched.append(g)
        return matched

    if filter_mode == LABEL_FILTER_NAME:
        keywords = parse_name_filter_query(query_str)
        if not keywords:
            return []
        return [g for g in guests if any(kw in g.nama.lower() for kw in keywords)]

    return list(guests)


def build_label_filter_suffix(filter_mode: str, filter_query: str) -> str:
    query_str = str(filter_query or "").strip()
    if filter_mode == LABEL_FILTER_ALL or not query_str:
        return ""
    if filter_mode == LABEL_FILTER_NUMBER:
        cleaned = re.sub(r"[^\d\-]+", "_", query_str).strip("_")
        cleaned = re.sub(r"_+", "_", cleaned)[:15].rstrip("_-")
        return sanitize_filename(f"_NO_{cleaned}" if cleaned else "_NO")
    if filter_mode == LABEL_FILTER_NAME:
        cleaned = re.sub(r"[^\w]+", "_", query_str).strip("_")
        cleaned = re.sub(r"_+", "_", cleaned)[:12].rstrip("_")
        return sanitize_filename(f"_NAMA_{cleaned.upper()}" if cleaned else "_NAMA")
    return ""


SAMPLE_LABEL_SHEETS: dict[str, list[tuple[str, str]]] = {
    "Keluarga & Kerabat": [
        ("H. Ahmad Subandi & Ibu", "Perum Griya Asri Blok B-12"),
        ("Dr. Ir. H. Bambang Hermawan Kusumawardhana, M.T.", "Jl. Jenderal Sudirman No. 45"),
        ("Ibu Hj. Siti Aminah", "Karangjengkol RT 001 / RW 002"),
        ("Kel. Bpk. Hendra Wijaya", "Purwokerto Barat"),
        ("Sdr. Dimas Pratama", ""),
        ("Prof. Dr. Hj. Kartika Sari Dewi, S.H., M.Kn.", "Komplek Dosen Unsoed"),
        ("Bpk. Wahyu Hidayat & Istri", "Purbalingga Kulon"),
        ("Ibu Nurhayati", "Kutasari"),
        ("Sdr. Rizky Ramadhan", "-"),
        ("Kel. Besar Bpk. Sugiyanto", "Sokaraja Tengah"),
        ("Bpk. Eko Prasetyo", "Desa Bojongsari"),
        ("Ibu Ratna Dewi Lestari", "Bobotsari"),
    ],
    "Rekan Kerja": [
        ("Bpk. Fajar Nugroho, S.Kom.", "Kantor Kecamatan Kutasari"),
        ("Ibu Putri Maharani, S.E.", "Bank Jateng Cab. Purbalingga"),
        ("Sdr. Bagus Setiawan & Partner", "PT Karya Mandiri"),
        ("Ir. Teguh Santoso, M.Eng.", "Dinas PUPR Kabupaten"),
        ("Ibu Maya Puspita Sari, M.Pd.", "SMA Negeri 1 Purbalingga"),
        ("Drs. H. Mulyadi", ""),
        ("Sdr. Adi Kurniawan", "Divisi IT & Operasional"),
        ("Ibu Lestari Handayani", "Puskesmas Kutasari"),
        ("Kel. Bpk. Arifin Rahman", "Padamara"),
        ("Sdr. Yoga Pratama Putra", "Perum Palm Asri Kav. 8"),
        ("Ibu Dewi Anggraini, A.Md.Keb.", "RSUD Goeteng Taroenadibrata"),
        ("Bpk. Danuarta Kusuma", "Kantor Desa Karangjengkol"),
    ],
}


def generate_sample_label_excel(dest_path: str | Path) -> str:
    target = Path(dest_path)
    target.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    try:
        default_ws = wb.active
        if default_ws is not None:
            wb.remove(default_ws)

        for sheet_name, rows in SAMPLE_LABEL_SHEETS.items():
            ws = wb.create_sheet(title=sheet_name)
            ws.append(["No", "Nama Tamu", "Alamat / Tempat"])
            for idx, (nama, tempat) in enumerate(rows, start=1):
                ws.append([idx, nama, tempat])
            ws.column_dimensions["A"].width = 6
            ws.column_dimensions["B"].width = 48
            ws.column_dimensions["C"].width = 34

        wb.save(str(target))
    finally:
        wb.close()

    return str(target.resolve())
