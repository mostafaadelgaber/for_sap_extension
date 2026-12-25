import copy
import datetime
import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table

# Optional Drag-and-Drop support for Windows/Tkinter
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    HAS_DND = True
except ImportError:
    HAS_DND = False
    DND_FILES = None
    TkinterDnD = None


# ==============================================================================
# 1. Core SAP Excel Merger & Validator Engine (Pure openpyxl - NO pandas)
# ==============================================================================

EXPECTED_SHEET_NAME = "المبيعات"

ARABIC_MONTH_NAMES: Dict[int, str] = {
    1: "يناير",
    2: "فبراير",
    3: "مارس",
    4: "أبريل",
    5: "مايو",
    6: "يونيو",
    7: "يوليو",
    8: "أغسطس",
    9: "سبتمبر",
    10: "أكتوبر",
    11: "نوفمبر",
    12: "ديسمبر",
}

REQUIRED_SAP_COLUMNS: Dict[str, Tuple[str, ...]] = {
    "Document Number": (
        "document number",
        "رقم الفاتورة",
        "رقم المستند",
    ),
    "Posting Date": (
        "posting date",
        "document date",
        "تاريخ الفاتورة",
        "تاريخ الترحيل",
        "تاريخ المستند",
    ),
    "Vendor / Customer": (
        "vendor",
        "customer",
        "اسم المورد",
        "المورد",
        "اسم العميل",
        "العميل",
    ),
    "Amount": (
        "amount",
        "المبلغ الإجمالي",
        "المبلغ الاجمالي",
        "إجمالي",
        "اجمالي",
        "المبلغ الصافي",
    ),
    "Company Code": (
        "company code",
        "كود الشركة",
        "نوع المستند",
    ),
}

DATE_HEADER_CANDIDATES = (
    "تاريخ الفاتورة",
    "posting date",
    "document date",
    "invoice date",
    "تاريخ المستند",
    "تاريخ الترحيل",
)


def _normalize_ar_text(text: str) -> str:
    cleaned = text.strip().lower()
    cleaned = re.sub(r"[إأآا]", "ا", cleaned)
    cleaned = cleaned.replace("ى", "ي").replace("ة", "ه")
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned


def _normalize_header(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _extract_headers(ws) -> List[str]:
    return [_normalize_header(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]


def _find_date_column_index(headers: List[str]) -> Optional[int]:
    norm_headers = [_normalize_ar_text(h) for h in headers]
    for candidate in DATE_HEADER_CANDIDATES:
        cand_norm = _normalize_ar_text(candidate)
        for idx, h in enumerate(norm_headers, start=1):
            if h == cand_norm:
                return idx
    for idx, h in enumerate(norm_headers, start=1):
        if "تاريخ" in h or "date" in h:
            return idx
    return None


def _parse_date_value(value) -> Optional[datetime.date]:
    if value is None:
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value

    text = str(value).strip()
    if not text:
        return None

    # DD.MM.YYYY / DD/MM/YYYY / DD-MM-YYYY
    m = re.search(r"\b(\d{1,2})[./-](\d{1,2})[./-](\d{4})\b", text)
    if m:
        day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime.date(year, month, day)
        except ValueError:
            return None

    # YYYY-MM-DD / YYYY.MM.DD / YYYY/MM/DD
    m = re.search(r"\b(\d{4})[./-](\d{1,2})[./-](\d{1,2})\b", text)
    if m:
        year, month, day = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime.date(year, month, day)
        except ValueError:
            return None

    return None


def _extract_month_year_from_value(value) -> Optional[str]:
    parsed = _parse_date_value(value)
    if parsed:
        return f"{parsed.month:02d}-{parsed.year}"
    return None


def _extract_month_year_from_filename(filepath: str) -> str:
    name = os.path.basename(filepath)
    m = re.search(r"(20\d{2})[-_.](\d{1,2})", name)
    if m:
        year, month = int(m.group(1)), int(m.group(2))
        if 1 <= month <= 12:
            return f"{month:02d}-{year}"
    m = re.search(r"(\d{1,2})[-_.](20\d{2})", name)
    if m:
        month, year = int(m.group(1)), m.group(2)
        if 1 <= month <= 12:
            return f"{month:02d}-{year}"
    return datetime.date.today().strftime("%m-%Y")


def _month_sort_key_from_str(month_year: str) -> Tuple[int, int]:
    """Return (year, month) for ascending chronological sorting."""
    m = re.match(r"^(\d{2})-(\d{4})$", month_year.strip())
    if m:
        return (int(m.group(2)), int(m.group(1)))
    return (9999, 99)


def _looks_like_data_row(headers: List[str]) -> bool:
    non_empty = [h for h in headers if h]
    if not non_empty:
        return True
    data_like = 0
    for val in non_empty:
        if re.fullmatch(r"\d+(\.\d+)?", val):
            data_like += 1
        elif re.fullmatch(r"\d{1,2}[./-]\d{1,2}[./-]\d{4}", val):
            data_like += 1
    return (data_like / len(non_empty)) >= 0.5


def inspect_and_validate_sap_file(
    filepath: str,
    reference_sheet_name: Optional[str] = None,
    reference_headers: Optional[List[str]] = None,
) -> Dict:
    filename = os.path.basename(filepath)
    result = {
        "valid": False,
        "filename": filename,
        "filepath": filepath,
        "sheet_name": "",
        "headers": [],
        "missing_columns": [],
        "row_count": 0,
        "month": "",
        "month_num": 99,
        "year_num": 9999,
        "error": "",
    }

    if not filepath.lower().endswith(".xlsx"):
        result["error"] = f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج"
        return result

    try:
        wb = openpyxl.load_workbook(filepath, data_only=True, read_only=True)
    except Exception:
        result["error"] = f"الملف {filename} مش ملف SAP - تعذر قراءة الملف"
        return result

    try:
        ws = wb.active
        result["sheet_name"] = ws.title

        expected_sheet = reference_sheet_name or EXPECTED_SHEET_NAME
        if _normalize_ar_text(ws.title) != _normalize_ar_text(expected_sheet):
            result["error"] = (
                f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج\n"
                f"اسم الشيت مختلف: '{ws.title}' (المتوقع: '{expected_sheet}')"
            )
            return result

        first_row = next(ws.iter_rows(min_row=1, max_row=1), None)
        if not first_row:
            result["error"] = f"الملف {filename} مش ملف SAP - الملف فارغ"
            return result

        headers = [_normalize_header(cell.value) for cell in first_row]
        result["headers"] = headers

        if _looks_like_data_row(headers):
            result["error"] = (
                f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج\n"
                f"الصف الأول يحتوي على بيانات وليس عناوين الأعمدة (Header)"
            )
            return result

        normalized_headers = {_normalize_ar_text(h) for h in headers if h}
        missing = []
        for req_name, aliases in REQUIRED_SAP_COLUMNS.items():
            norm_aliases = {_normalize_ar_text(a) for a in aliases}
            if not (normalized_headers & norm_aliases):
                missing.append(req_name)

        if missing:
            result["missing_columns"] = missing
            missing_text = "\n".join(f"العمود الناقص: {col}" for col in missing)
            result["error"] = (
                f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج\n"
                f"{missing_text}"
            )
            return result

        if reference_headers is not None:
            ref_norm = [_normalize_ar_text(h) for h in reference_headers]
            cur_norm = [_normalize_ar_text(h) for h in headers]
            if cur_norm != ref_norm:
                result["error"] = (
                    f"الملف {filename} مش ملف SAP - الأعمدة مختلفة ومش هينفع يندمج"
                )
                return result

        date_col_idx = _find_date_column_index(headers)
        detected_month = None
        row_count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(v is not None and str(v).strip() != "" for v in row):
                row_count += 1
                if detected_month is None and date_col_idx and date_col_idx <= len(row):
                    detected_month = _extract_month_year_from_value(row[date_col_idx - 1])

        month_str = detected_month or _extract_month_year_from_filename(filepath)
        year_num, month_num = _month_sort_key_from_str(month_str)

        result["row_count"] = row_count
        result["month"] = month_str
        result["month_num"] = month_num
        result["year_num"] = year_num
        result["valid"] = True
        return result
    finally:
        wb.close()


def _copy_cell_style(src_cell, dst_cell) -> None:
    if src_cell.has_style:
        dst_cell.font = copy.copy(src_cell.font)
        dst_cell.fill = copy.copy(src_cell.fill)
        dst_cell.border = copy.copy(src_cell.border)
        dst_cell.alignment = copy.copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _is_row_empty(ws, row_idx: int, max_col: int) -> bool:
    for c in range(1, max_col + 1):
        val = ws.cell(row_idx, c).value
        if val is not None and str(val).strip() != "":
            return False
    return True


def _detect_style_source_col(headers: List[str]) -> int:
    for idx in range(len(headers), 0, -1):
        if headers[idx - 1]:
            return idx
    return len(headers)


def _build_unique_output_path(output_dir: str) -> str:
    """Build SAP_Merged_YYYY_MM_DD_HHMM.xlsx inside output_dir without overwriting."""
    os.makedirs(output_dir, exist_ok=True)
    timestamp = datetime.datetime.now().strftime("%Y_%m_%d_%H%M")
    base_name = f"SAP_Merged_{timestamp}"
    candidate = os.path.join(output_dir, f"{base_name}.xlsx")
    if not os.path.exists(candidate):
        return candidate

    version = 1
    while True:
        candidate = os.path.join(output_dir, f"{base_name}_v{version}.xlsx")
        if not os.path.exists(candidate):
            return candidate
        version += 1


def merge_sap_excel_files(
    filepaths: List[str],
    output_dir: Optional[str] = None,
    progress_callback: Optional[Callable[[int, int, str], None]] = None,
) -> Tuple[str, int, int]:
    """
    Merge 1..12 validated SAP .xlsx files into ONE single sheet .xlsx file:
    - Auto-sorts files by month (Jan -> Dec) from Posting Date.
    - Sorts all data rows ascending by Posting Date (keeping Month column aligned).
    - Preserves exact SAP formatting via openpyxl style copy.
    - Saves to Merged_Output/SAP_Merged_YYYY_MM_DD_HHMM.xlsx (with _v1, _v2... if needed).
    """
    if not filepaths:
        raise ValueError("No files selected.")
    if len(filepaths) > 12:
        raise ValueError("You can merge up to 12 files at a time.")

    # Pre-sort files by detected month from Posting Date (Jan -> Dec)
    file_meta = []
    for fp in filepaths:
        info = inspect_and_validate_sap_file(fp)
        file_meta.append((info["year_num"], info["month_num"], fp))
    file_meta.sort(key=lambda t: (t[0], t[1]))
    sorted_files = [t[2] for t in file_meta]

    total_files = len(sorted_files)
    first_file = sorted_files[0]

    template_wb = openpyxl.load_workbook(first_file, data_only=False)
    template_ws = template_wb.active
    template_sheet_name = template_ws.title

    # Keep ONLY the single SAP sheet
    for name in list(template_wb.sheetnames):
        if name != template_sheet_name:
            del template_wb[name]

    base_max_col = template_ws.max_column
    ref_headers = _extract_headers(template_ws)
    date_col_idx = _find_date_column_index(ref_headers)
    style_col_idx = _detect_style_source_col(ref_headers)
    month_col_idx = base_max_col + 1

    # Capture header row styles & column widths before clearing/rebuilding rows
    header_styles = [
        (
            template_ws.cell(1, c).value,
            copy.copy(template_ws.cell(1, c).font) if template_ws.cell(1, c).has_style else None,
            copy.copy(template_ws.cell(1, c).fill) if template_ws.cell(1, c).has_style else None,
            copy.copy(template_ws.cell(1, c).border) if template_ws.cell(1, c).has_style else None,
            copy.copy(template_ws.cell(1, c).alignment) if template_ws.cell(1, c).has_style else None,
            template_ws.cell(1, c).number_format if template_ws.cell(1, c).has_style else "General",
        )
        for c in range(1, base_max_col + 1)
    ]

    # Collect all rows across all sorted files as snapshots:
    # (sort_date, seq_idx, row_height, cells_snapshot[(val, font, fill, border, align, num_fmt)], month_str)
    collected_rows = []
    seq_counter = 0

    for file_idx, fp in enumerate(sorted_files, start=1):
        if progress_callback:
            progress_callback(file_idx, total_files, f"Merging file {file_idx} of {total_files}...")

        fallback_month = _extract_month_year_from_filename(fp)
        src_wb = openpyxl.load_workbook(fp, data_only=False)
        try:
            src_ws = src_wb.active
            for r in range(2, src_ws.max_row + 1):
                if _is_row_empty(src_ws, r, base_max_col):
                    continue

                date_val = src_ws.cell(r, date_col_idx).value if date_col_idx else None
                parsed_date = _parse_date_value(date_val)
                month_str = (
                    f"{parsed_date.month:02d}-{parsed_date.year}"
                    if parsed_date
                    else fallback_month
                )
                sort_key_date = parsed_date or datetime.date(9999, 12, 31)

                row_height = src_ws.row_dimensions[r].height
                cells_snap = []
                for c in range(1, base_max_col + 1):
                    sc = src_ws.cell(r, c)
                    cells_snap.append(
                        (
                            sc.value,
                            copy.copy(sc.font) if sc.has_style else None,
                            copy.copy(sc.fill) if sc.has_style else None,
                            copy.copy(sc.border) if sc.has_style else None,
                            copy.copy(sc.alignment) if sc.has_style else None,
                            sc.number_format if sc.has_style else "General",
                        )
                    )

                month_style_src = src_ws.cell(r, style_col_idx)
                month_style_snap = (
                    copy.copy(month_style_src.font) if month_style_src.has_style else None,
                    copy.copy(month_style_src.fill) if month_style_src.has_style else None,
                    copy.copy(month_style_src.border) if month_style_src.has_style else None,
                    copy.copy(month_style_src.alignment) if month_style_src.has_style else None,
                    month_style_src.number_format if month_style_src.has_style else "General",
                )

                collected_rows.append(
                    (sort_key_date, seq_counter, row_height, cells_snap, month_str, month_style_snap)
                )
                seq_counter += 1
        finally:
            src_wb.close()

    # Sort all data rows ascending by Posting Date (Jan -> Dec)
    collected_rows.sort(key=lambda item: (item[0], item[1]))

    # Clear existing rows > 1 in template_ws before writing sorted rows
    if template_ws.max_row > 1:
        template_ws.delete_rows(2, template_ws.max_row - 1)

    # Restore header row + add Month column at the end
    for c in range(1, base_max_col + 1):
        h_val, h_font, h_fill, h_border, h_align, h_fmt = header_styles[c - 1]
        hc = template_ws.cell(1, c, value=h_val)
        if h_font:
            hc.font = h_font
            hc.fill = h_fill
            hc.border = h_border
            hc.alignment = h_align
            hc.number_format = h_fmt

    month_header_cell = template_ws.cell(1, month_col_idx, value="Month")
    _copy_cell_style(template_ws.cell(1, style_col_idx), month_header_cell)
    template_ws.column_dimensions[get_column_letter(month_col_idx)].width = 14

    # Write sorted rows
    current_row = 1
    for sort_key_date, _, row_height, cells_snap, month_str, m_style in collected_rows:
        current_row += 1
        if row_height is not None:
            template_ws.row_dimensions[current_row].height = row_height

        for c in range(1, base_max_col + 1):
            val, c_font, c_fill, c_border, c_align, c_fmt = cells_snap[c - 1]
            dc = template_ws.cell(current_row, c, value=val)
            if c_font:
                dc.font = c_font
                dc.fill = c_fill
                dc.border = c_border
                dc.alignment = c_align
                dc.number_format = c_fmt

        mc = template_ws.cell(current_row, month_col_idx, value=month_str)
        m_font, m_fill, m_border, m_align, m_fmt = m_style
        if m_font:
            mc.font = m_font
            mc.fill = m_fill
            mc.border = m_border
            mc.alignment = m_align
            mc.number_format = m_fmt

    # Keep AutoFilter & Excel Tables working across all merged rows + Month col
    last_col_letter = get_column_letter(month_col_idx)
    if template_ws.auto_filter.ref:
        start_cell = template_ws.auto_filter.ref.split(":")[0]
        template_ws.auto_filter.ref = f"{start_cell}:{last_col_letter}{max(current_row, 1)}"

    if template_ws.tables:
        for tname in list(template_ws.tables.keys()):
            tbl: Table = template_ws.tables[tname]
            start_cell = tbl.ref.split(":")[0]
            tbl.ref = f"{start_cell}:{last_col_letter}{max(current_row, 1)}"

    # Save to separate folder: Merged_Output (never overwrite)
    if not output_dir:
        base_folder = os.path.dirname(os.path.abspath(first_file))
        output_dir = os.path.join(base_folder, "Merged_Output")

    output_path = _build_unique_output_path(output_dir)
    template_wb.save(output_path)
    template_wb.close()

    return output_path, total_files, len(collected_rows)


# ==============================================================================
# 2. Modern GUI Window (Fixed Button, Safe Drag-Drop Lock, Auto Month Sort)
# ==============================================================================

class SAPMergerDialog(tk.Toplevel):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.title("SAP Excel Merger")
        self.geometry("780x630")
        self.minsize(700, 550)
        self.configure(bg="#F5F7FA")

        self.file_items: List[Dict] = []
        self._is_running = False
        self._drag_index: Optional[int] = None
        self._dnd_registered = False

        self._build_ui()

    def _build_ui(self):
        # Header
        header = tk.Frame(self, bg="#FFFFFF", padx=16, pady=12)
        header.pack(fill=tk.X)
        tk.Label(
            header,
            text="SAP Excel Merger",
            font=("Segoe UI", 13, "bold"),
            bg="#FFFFFF",
            fg="#1F2937",
        ).pack(anchor="e")
        tk.Label(
            header,
            text="دمج ملفات الساب الشهرية في ملف واحد بنفس التنسيق الأصلي مع الترتيب التلقائي للشهور والحفاظ على جميع البيانات",
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#6B7280",
        ).pack(anchor="e", pady=(2, 0))

        # Big Drag & Drop Zone
        self.drop_zone = tk.Frame(
            self,
            bg="#EFF6FF",
            highlightbackground="#3B82F6",
            highlightthickness=2,
            height=96,
        )
        self.drop_zone.pack(fill=tk.X, padx=16, pady=(12, 8))
        self.drop_zone.pack_propagate(False)

        self.drop_title_lbl = tk.Label(
            self.drop_zone,
            text="اسحب ملفات الساب هنا",
            font=("Segoe UI", 12, "bold"),
            bg="#EFF6FF",
            fg="#1D4ED8",
        )
        self.drop_title_lbl.pack(expand=True, pady=(14, 0))

        sub_text = (
            "(.xlsx فقط)"
            if HAS_DND
            else "لتفعيل السحب والإفلات ثبت: pip install tkinterdnd2 — أو استخدم زر «اختر ملفات»"
        )
        self.drop_sub_lbl = tk.Label(
            self.drop_zone,
            text=sub_text,
            font=("Segoe UI", 8),
            bg="#EFF6FF",
            fg="#4B5563",
        )
        self.drop_sub_lbl.pack(pady=(0, 12))

        self._set_drop_zone_enabled(True)

        # Toolbar
        toolbar = tk.Frame(self, bg="#F5F7FA", padx=16, pady=6)
        toolbar.pack(fill=tk.X)

        self.select_btn = ttk.Button(toolbar, text="اختر ملفات", command=self._select_files)
        self.select_btn.pack(side=tk.RIGHT, padx=(6, 0))
        self.select_all_btn = ttk.Button(toolbar, text="تحديد الكل", command=lambda: self._set_all(True))
        self.select_all_btn.pack(side=tk.RIGHT, padx=4)
        self.clear_all_btn = ttk.Button(toolbar, text="إلغاء الكل", command=lambda: self._set_all(False))
        self.clear_all_btn.pack(side=tk.RIGHT, padx=4)
        self.clear_list_btn = ttk.Button(toolbar, text="مسح القائمة", command=self._clear_list)
        self.clear_list_btn.pack(side=tk.LEFT)

        self.count_var = tk.StringVar(value="تم اختيار 0 ملفات")
        tk.Label(
            toolbar,
            textvariable=self.count_var,
            font=("Segoe UI", 9, "bold"),
            bg="#F5F7FA",
            fg="#1F2937",
        ).pack(side=tk.LEFT, padx=16)

        # Column Header Bar
        col_bar = tk.Frame(self, bg="#E5E7EB", padx=10, pady=4)
        col_bar.pack(fill=tk.X, padx=16)
        tk.Label(col_bar, text="Order", font=("Segoe UI", 8, "bold"), bg="#E5E7EB", fg="#374151", width=14, anchor="w").pack(side=tk.LEFT)
        tk.Label(col_bar, text="✓  File Name", font=("Segoe UI", 8, "bold"), bg="#E5E7EB", fg="#374151", anchor="w", width=28).pack(side=tk.LEFT)
        tk.Label(col_bar, text="Month", font=("Segoe UI", 8, "bold"), bg="#E5E7EB", fg="#374151", width=10).pack(side=tk.LEFT)
        tk.Label(col_bar, text="Rows", font=("Segoe UI", 8, "bold"), bg="#E5E7EB", fg="#374151", width=8).pack(side=tk.LEFT)
        tk.Label(col_bar, text="Status", font=("Segoe UI", 8, "bold"), bg="#E5E7EB", fg="#374151", width=14).pack(side=tk.LEFT)

        # Scrollable file list
        list_container = tk.Frame(self, bg="#FFFFFF", bd=1, relief=tk.SOLID)
        list_container.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 8))

        self.canvas = tk.Canvas(list_container, bg="#FFFFFF", highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_container, orient=tk.VERTICAL, command=self.canvas.yview)
        self.list_frame = tk.Frame(self.canvas, bg="#FFFFFF")

        self.list_frame.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.canvas.create_window((0, 0), window=self.list_frame, anchor="nw")
        self.canvas.configure(yscrollcommand=scrollbar.set)

        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self._refresh_list()

        # Progress area
        prog_frame = tk.Frame(self, bg="#F5F7FA", padx=16, pady=4)
        prog_frame.pack(fill=tk.X)

        self.status_var = tk.StringVar(value="بالضغط على زر بدء الدمج سيقوم النظام بإنشاء ملف إكسيل مجمع جديد")
        tk.Label(
            prog_frame,
            textvariable=self.status_var,
            font=("Segoe UI", 9),
            bg="#F5F7FA",
            fg="#374151",
        ).pack(anchor="w")

        self.progress = ttk.Progressbar(prog_frame, orient=tk.HORIZONTAL, mode="determinate")
        self.progress.pack(fill=tk.X, pady=(4, 8))

        # Fixed-position Action footer (button never moves or resizes)
        footer = tk.Frame(self, bg="#F5F7FA", padx=16, pady=8, height=52)
        footer.pack(fill=tk.X)
        footer.pack_propagate(False)

        self.merge_btn = tk.Button(
            footer,
            text="ابدأ الدمج",
            font=("Segoe UI", 10, "bold"),
            bg="#2563EB",
            fg="#FFFFFF",
            disabledforeground="#E5E7EB",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            relief=tk.FLAT,
            width=18,
            command=self._start_merge,
        )
        self.merge_btn.pack(side=tk.RIGHT, fill=tk.Y)

        tk.Label(
            footer,
            text="SAP Excel Merger  |  Merged_Output",
            font=("Segoe UI", 8),
            bg="#F5F7FA",
            fg="#9CA3AF",
        ).pack(side=tk.LEFT, anchor="s")

    def _set_drop_zone_enabled(self, enabled: bool):
        if enabled:
            self.drop_zone.configure(bg="#EFF6FF", highlightbackground="#3B82F6")
            self.drop_title_lbl.configure(bg="#EFF6FF", fg="#1D4ED8", text="اسحب ملفات الساب هنا")
            self.drop_sub_lbl.configure(bg="#EFF6FF", fg="#4B5563")
            if HAS_DND and not self._dnd_registered:
                self.drop_zone.drop_target_register(DND_FILES)
                self.drop_zone.dnd_bind("<<Drop>>", self._on_drop_files)
                self._dnd_registered = True
        else:
            self.drop_zone.configure(bg="#E5E7EB", highlightbackground="#9CA3AF")
            self.drop_title_lbl.configure(bg="#E5E7EB", fg="#6B7280", text="جاري الدمج — تم تعطيل السحب والإفلات مؤقتاً")
            self.drop_sub_lbl.configure(bg="#E5E7EB", fg="#6B7280")
            if HAS_DND and self._dnd_registered:
                try:
                    self.drop_zone.drop_target_unregister()
                except Exception:
                    pass
                self._dnd_registered = False

    def _set_controls_state(self, running: bool):
        self._is_running = running
        btn_state = tk.DISABLED if running else tk.NORMAL
        ttk_state = "disabled" if running else "normal"

        self.merge_btn.config(
            state=btn_state,
            text="جاري الدمج..." if running else "ابدأ الدمج",
            bg="#6B7280" if running else "#2563EB",
        )
        self.select_btn.state([ttk_state])
        self.select_all_btn.state([ttk_state])
        self.clear_all_btn.state([ttk_state])
        self.clear_list_btn.state([ttk_state])
        self._set_drop_zone_enabled(not running)

    # ------------------------------------------------------------------
    # File Intake, Immediate Validation & Auto Month Sort
    # ------------------------------------------------------------------
    def _on_drop_files(self, event):
        if self._is_running:
            return
        raw_paths = self.tk.splitlist(event.data)
        self._process_incoming_files(list(raw_paths))

    def _select_files(self):
        if self._is_running:
            return
        paths = filedialog.askopenfilenames(
            parent=self,
            title="اختر ملفات SAP Excel",
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if paths:
            self._process_incoming_files(list(paths))

    def _process_incoming_files(self, paths: List[str]):
        existing = {item["filepath"] for item in self.file_items}
        ref_sheet = self.file_items[0]["sheet_name"] if self.file_items else None
        ref_headers = self.file_items[0]["headers"] if self.file_items else None

        added_valid = 0
        invalid_errors: List[str] = []

        for fp in paths:
            if fp in existing:
                continue
            if len(self.file_items) >= 12:
                messagebox.showwarning("تنبيه", "الحد الأقصى هو 12 ملف فقط.", parent=self)
                break

            info = inspect_and_validate_sap_file(fp, ref_sheet, ref_headers)
            if not info["valid"]:
                invalid_errors.append(info["error"])
                continue

            if ref_sheet is None:
                ref_sheet = info["sheet_name"]
                ref_headers = info["headers"]

            info["var"] = tk.BooleanVar(value=True)
            self.file_items.append(info)
            existing.add(fp)
            added_valid += 1

        # Auto-sort by Posting Date month (Jan -> Dec)
        self.file_items.sort(key=lambda item: (item["year_num"], item["month_num"], item["filename"]))
        self._refresh_list()

        if invalid_errors:
            if added_valid == 0 and len(self.file_items) == 0:
                msg = "مفيش ولا ملف SAP صالح للدمج\n\n" + "\n\n".join(invalid_errors)
            else:
                msg = "\n\n".join(invalid_errors)
            messagebox.showerror("ملف غير صالح", msg, parent=self)

    # ------------------------------------------------------------------
    # List Display & Remove
    # ------------------------------------------------------------------
    def _refresh_list(self):
        for w in self.list_frame.winfo_children():
            w.destroy()

        self.count_var.set(f"تم اختيار {len(self.file_items)} ملفات")

        if not self.file_items:
            tk.Label(
                self.list_frame,
                text="لم يتم إضافة أي ملفات بعد.",
                font=("Segoe UI", 9),
                bg="#FFFFFF",
                fg="#9CA3AF",
                pady=24,
            ).pack(fill=tk.X)
            return

        for idx, item in enumerate(self.file_items, start=1):
            row = tk.Frame(self.list_frame, bg="#FFFFFF", bd=0, pady=4, padx=6)
            row.pack(fill=tk.X)

            month_label = ARABIC_MONTH_NAMES.get(item["month_num"], item["month"])
            order_text = f"{idx} - {month_label}"

            tk.Label(
                row,
                text=order_text,
                font=("Segoe UI", 9, "bold"),
                bg="#FFFFFF",
                fg="#1D4ED8",
                width=14,
                anchor="w",
            ).pack(side=tk.LEFT)

            cb = tk.Checkbutton(
                row,
                text=item["filename"],
                variable=item["var"],
                font=("Segoe UI", 9),
                bg="#FFFFFF",
                activebackground="#FFFFFF",
                anchor="w",
                width=26,
                state=tk.DISABLED if self._is_running else tk.NORMAL,
            )
            cb.pack(side=tk.LEFT)

            tk.Label(row, text=item["month"], font=("Segoe UI", 9), bg="#FFFFFF", fg="#374151", width=10).pack(side=tk.LEFT)
            tk.Label(row, text=f"{item['row_count']:,}", font=("Segoe UI", 9), bg="#FFFFFF", fg="#374151", width=8).pack(side=tk.LEFT)
            tk.Label(row, text="✓ ملف SAP سليم", font=("Segoe UI", 8, "bold"), bg="#FFFFFF", fg="#16A34A", width=14).pack(side=tk.LEFT)

            tk.Button(
                row,
                text="X",
                font=("Segoe UI", 8, "bold"),
                relief=tk.FLAT,
                bg="#FEE2E2",
                fg="#DC2626",
                width=3,
                state=tk.DISABLED if self._is_running else tk.NORMAL,
                command=lambda i=idx - 1: self._remove_item(i),
            ).pack(side=tk.RIGHT)

    def _remove_item(self, index: int):
        if self._is_running:
            return
        if 0 <= index < len(self.file_items):
            self.file_items.pop(index)
            self._refresh_list()

    def _set_all(self, value: bool):
        if self._is_running:
            return
        for item in self.file_items:
            item["var"].set(value)

    def _clear_list(self):
        if self._is_running:
            return
        self.file_items.clear()
        self._refresh_list()
        self.progress["value"] = 0
        self.status_var.set("بالضغط على زر بدء الدمج سيقوم النظام بإنشاء ملف إكسيل مجمع جديد")

    # ------------------------------------------------------------------
    # Merge Execution
    # ------------------------------------------------------------------
    def _start_merge(self):
        if self._is_running:
            return

        selected = [item["filepath"] for item in self.file_items if item["var"].get()]
        if not selected:
            messagebox.showwarning("تنبيه", "مفيش ولا ملف SAP صالح للدمج.", parent=self)
            return

        self._set_controls_state(True)
        self._refresh_list()
        self.progress["value"] = 0
        self.progress["maximum"] = len(selected)
        self.status_var.set(f"Merging file 1 of {len(selected)}...")

        def on_progress(current: int, total: int, message: str):
            self.after(0, lambda: self._update_progress(current, total, message))

        def worker():
            try:
                out_path, num_files, total_rows = merge_sap_excel_files(
                    selected, progress_callback=on_progress
                )
                summary = f"Merged {num_files} files, Total Rows: {total_rows:,}"
                self.after(0, lambda: self._on_success(summary, out_path))
            except Exception as exc:
                self.after(0, lambda: self._on_error(str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _update_progress(self, current: int, total: int, message: str):
        self.progress["value"] = current
        self.status_var.set(message)

    def _on_success(self, summary: str, out_path: str):
        self._set_controls_state(False)
        self._refresh_list()
        saved_name = os.path.basename(out_path)
        self.status_var.set(f"{summary}  |  تم حفظ الملف باسم: {saved_name}")
        messagebox.showinfo(
            "تم الدمج بنجاح",
            f"تم حفظ الملف باسم: {saved_name}\n\n{summary}\n\nالمسار:\n{out_path}",
            parent=self,
        )

    def _on_error(self, error_msg: str):
        self._set_controls_state(False)
        self._refresh_list()
        self.status_var.set(f"Error: {error_msg}")
        messagebox.showerror("خطأ في الدمج", error_msg, parent=self)


def open_sap_merger_window(parent=None) -> SAPMergerDialog:
    return SAPMergerDialog(parent)


if __name__ == "__main__":
    root = TkinterDnD.Tk() if HAS_DND else tk.Tk()
    root.withdraw()
    dlg = open_sap_merger_window(root)
    dlg.protocol("WM_DELETE_WINDOW", root.destroy)
    root.mainloop()