"""Excel (openpyxl) and CSV backup persistence with 3 linked tabs, lock check, and zero-duplicate upsert."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import re
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

from schema import (
    DAILY_RECORD_COLUMNS,
    EXPENDITURE_COLUMNS,
    TRANSACTION_COLUMNS,
    normalize_expenditure_df,
    normalize_transactions_df,
)

DATA_DIR = Path("data")
EXCEL_PATH = DATA_DIR / "records.xlsx"
DAILY_BACKUP_CSV_PATH = DATA_DIR / "records_daily_summary_backup.csv"
TX_BACKUP_CSV_PATH = DATA_DIR / "records_transactions_backup.csv"
EXP_BACKUP_CSV_PATH = DATA_DIR / "records_expenditure_backup.csv"

DAILY_RECORDS_SHEET = "Daily_Records"
TRANSACTIONS_SHEET = "Transactions"
EXPENDITURE_SHEET = "Expenditure"

# Columns where clean plain numbers may be stored as numeric values in Excel,
# while raw expressions (e.g. "305+22", "60/80", "40can", "-") stay strings.
_NUMERIC_CANDIDATE_COLUMNS: set[str] = {
    "Lot_Count",
    "Transaction_Rows",
    "Total_Purchase_Weighment",
    "Total_Sale_Weighment",
    "Expenditure_Rows",
    "Total_Expenditure",
    "Avg_Exp_Per_Kg",
    "Booking_Purchase_Count",
    "Booking_Purchase_W",
    "Booking_Purchase_Rate",
    "Booking_Sale_W",
    "Booking_Sale_Rate",
    "Actual_Purchase_Count",
    "Actual_Purchase_Weighment",
    "Actual_Purchase_Rate",
    "Actual_Sale_Count",
    "Actual_Sale_Weighment",
    "Actual_Sale_Rate",
    "General_Expenses_Amount",
    "Ice_Amount",
    "Transport_Local",
    "Transport_Hire_Non_Local",
    "Packing_Charges",
    "Total_Exp",
    "Total_Pur_Weighment",
    "Avg_Per_Kgs",
}

_PLAIN_NUMBER_RE = re.compile(r"^-?\d{1,3}(?:,\d{3})*(?:\.\d+)?$|^-?\d+(?:\.\d+)?$")

# Styling constants
_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_BODY_FONT = Font(name="Calibri", size=10, color="111111")
_SUBLINE_FILL = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
_SUMMARY_FILL = PatternFill(start_color="FFF4E5", end_color="FFF4E5", fill_type="solid")
_THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


class StorageError(Exception):
    """Base exception for storage failures."""


class ExcelLockedError(StorageError):
    """Raised when data/records.xlsx is open or locked by Excel."""


@dataclass
class DuplicateCheckResult:
    """Summary of existing records matching a Sheet_Date or Source_Image."""

    has_duplicate: bool
    matching_date_rows: int
    matching_image_rows: int
    message: str


@dataclass
class SaveResult:
    """Summary returned after successfully saving a sheet."""

    record_id: str
    transactions_saved: int
    expenditure_saved: int
    skipped_summary_rows: int
    replaced_rows: int
    saved_at: str
    excel_path: Path
    daily_csv_path: Path
    tx_csv_path: Path
    exp_csv_path: Path


def is_file_locked(path: Path) -> bool:
    """Return True if an existing file is locked (e.g., currently open in Excel on Windows)."""
    if not path.exists():
        return False
    lock_sibling = path.parent / f"~${path.name}"
    try:
        with open(path, "r+b"):
            pass
    except PermissionError:
        return True
    except OSError:
        return True
    return lock_sibling.exists()


def _to_float(value: Any) -> float | None:
    if value is None:
        return None
    text = str(value).strip()
    if not text or text == "-":
        return None
    if not _PLAIN_NUMBER_RE.match(text):
        return None
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


def _coerce_excel_cell(column: str, value: Any) -> Any:
    """Convert clean numeric strings to int/float for numeric columns; keep expressions as strings."""
    if value is None:
        return ""
    text = str(value).strip()
    if not text:
        return ""
    if column in _NUMERIC_CANDIDATE_COLUMNS and _PLAIN_NUMBER_RE.match(text):
        cleaned = text.replace(",", "")
        try:
            if "." in cleaned:
                return round(float(cleaned), 4)
            return int(cleaned)
        except ValueError:
            return text
    return text


def _make_record_id(sheet_date: str) -> str:
    """Create a clean, deterministic Record_ID from the Sheet_Date (e.g. REC-19-11-2026)."""
    slug = re.sub(r"[^0-9A-Za-z-]+", "-", sheet_date.strip()).strip("-")
    if not slug:
        slug = datetime.now().strftime("%Y%m%d-%H%M%S")
    return f"REC-{slug}"


def _init_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, columns: list[str]) -> None:
    """Format a newly created worksheet with styled, frozen headers and reasonable widths."""
    ws.append(columns)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}1"
    ws.row_dimensions[1].height = 28

    for col_idx, col_name in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _THIN_BORDER

        width = max(12, min(26, len(col_name) + 4))
        if col_name in ("Agent_Farmer_Name", "Source_Image", "General_Expenses_Samples", "Companies", "Review_Flags"):
            width = 26
        elif col_name in ("Record_ID", "Saved_At"):
            width = 20
        elif col_name in ("S_No", "Center", "Row_Type", "Ice"):
            width = 11
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _ensure_sheet_schema(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    expected_columns: list[str],
) -> None:
    """Ensure an existing worksheet has the exact canonical header row (migrating legacy sheets without Record_ID)."""
    current_headers = [ws.cell(row=1, column=i).value for i in range(1, ws.max_column + 1)]
    # Trim trailing None headers
    while current_headers and current_headers[-1] is None:
        current_headers.pop()

    if current_headers == expected_columns:
        return

    # Legacy schema migration: old workbook had Sheet_Date in col A without Record_ID
    if (
        expected_columns[0] == "Record_ID"
        and current_headers
        and current_headers[0] == "Sheet_Date"
        and "Record_ID" not in current_headers
    ):
        ws.insert_cols(1)
        ws.cell(row=1, column=1, value="Record_ID")
        cell = ws.cell(row=1, column=1)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _THIN_BORDER
        ws.column_dimensions["A"].width = 20

        # Backfill Record_ID for existing rows from Sheet_Date (now col B)
        for r_idx in range(2, ws.max_row + 1):
            s_date = str(ws.cell(row=r_idx, column=2).value or "").strip()
            rec_val = _make_record_id(s_date) if s_date else ""
            c = ws.cell(row=r_idx, column=1, value=rec_val)
            c.font = _BODY_FONT
            c.border = _THIN_BORDER
            c.alignment = Alignment(vertical="center")

        ws.auto_filter.ref = f"A1:{get_column_letter(len(expected_columns))}{max(1, ws.max_row)}"


def _ensure_workbook(excel_path: Path) -> openpyxl.Workbook:
    """Load existing workbook or create a new one with Daily_Records, Transactions, and Expenditure tabs."""
    excel_path.parent.mkdir(parents=True, exist_ok=True)
    if excel_path.exists():
        wb = openpyxl.load_workbook(excel_path)
        if DAILY_RECORDS_SHEET not in wb.sheetnames:
            ws_daily = wb.create_sheet(title=DAILY_RECORDS_SHEET, index=0)
            _init_sheet(ws_daily, DAILY_RECORD_COLUMNS)
        else:
            _ensure_sheet_schema(wb[DAILY_RECORDS_SHEET], DAILY_RECORD_COLUMNS)

        if TRANSACTIONS_SHEET not in wb.sheetnames:
            ws_tx = wb.create_sheet(title=TRANSACTIONS_SHEET)
            _init_sheet(ws_tx, TRANSACTION_COLUMNS)
        else:
            _ensure_sheet_schema(wb[TRANSACTIONS_SHEET], TRANSACTION_COLUMNS)

        if EXPENDITURE_SHEET not in wb.sheetnames:
            ws_exp = wb.create_sheet(title=EXPENDITURE_SHEET)
            _init_sheet(ws_exp, EXPENDITURE_COLUMNS)
        else:
            _ensure_sheet_schema(wb[EXPENDITURE_SHEET], EXPENDITURE_COLUMNS)
        return wb

    wb = openpyxl.Workbook()
    ws_daily = wb.active
    ws_daily.title = DAILY_RECORDS_SHEET
    _init_sheet(ws_daily, DAILY_RECORD_COLUMNS)

    ws_tx = wb.create_sheet(title=TRANSACTIONS_SHEET)
    _init_sheet(ws_tx, TRANSACTION_COLUMNS)

    ws_exp = wb.create_sheet(title=EXPENDITURE_SHEET)
    _init_sheet(ws_exp, EXPENDITURE_COLUMNS)
    return wb


def _append_df_to_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    df: pd.DataFrame,
    columns: list[str],
    is_transactions: bool = False,
) -> int:
    """Append rows from a DataFrame into an openpyxl worksheet with clean styling."""
    count = 0
    for _, row in df.iterrows():
        values = [_coerce_excel_cell(col, row.get(col, "")) for col in columns]
        ws.append(values)
        row_idx = ws.max_row
        row_type = str(row.get("Row_Type", "")) if is_transactions else ""

        for col_idx in range(1, len(columns) + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = _BODY_FONT
            cell.border = _THIN_BORDER
            cell.alignment = Alignment(vertical="center")
            if is_transactions:
                if row_type == "Sub_Line":
                    cell.fill = _SUBLINE_FILL
                elif row_type in ("Stock", "Total"):
                    cell.fill = _SUMMARY_FILL
        count += 1

    ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{max(1, ws.max_row)}"
    return count


def _delete_matching_rows(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    sheet_date: str,
    source_image: str,
    record_id: str,
) -> int:
    """Remove existing rows matching Record_ID, Sheet_Date, or Source_Image (bottom-up)."""
    headers = [cell.value for cell in ws[1]]
    rec_idx = headers.index("Record_ID") if "Record_ID" in headers else None
    date_idx = headers.index("Sheet_Date") if "Sheet_Date" in headers else None
    img_idx = headers.index("Source_Image") if "Source_Image" in headers else None

    clean_date = sheet_date.strip()
    clean_image = source_image.strip()
    clean_rec = record_id.strip()
    removed = 0

    for row_idx in range(ws.max_row, 1, -1):
        r_rec = str(ws.cell(row=row_idx, column=rec_idx + 1).value or "").strip() if rec_idx is not None else ""
        r_date = str(ws.cell(row=row_idx, column=date_idx + 1).value or "").strip() if date_idx is not None else ""
        r_img = str(ws.cell(row=row_idx, column=img_idx + 1).value or "").strip() if img_idx is not None else ""
        if (
            (clean_rec and r_rec == clean_rec)
            or (clean_date and r_date == clean_date)
            or (clean_image and r_img == clean_image)
        ):
            ws.delete_rows(row_idx, 1)
            removed += 1
    return removed


def _sheet_to_dataframe(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    columns: list[str],
) -> pd.DataFrame:
    """Convert an openpyxl worksheet into a DataFrame with canonical columns."""
    rows_iter = ws.iter_rows(values_only=True)
    headers = list(next(rows_iter, columns))
    records = []
    for r in rows_iter:
        if r and any(v is not None and str(v).strip() != "" for v in r):
            row_vals = list(r[: len(headers)])
            if len(row_vals) < len(headers):
                row_vals.extend([""] * (len(headers) - len(row_vals)))
            records.append(row_vals)
    if not records:
        return pd.DataFrame(columns=columns)
    df = pd.DataFrame(records, columns=headers)
    for col in columns:
        if col not in df.columns:
            df[col] = ""
    return df[columns]


def _sync_csv_from_workbook(
    wb: openpyxl.Workbook,
    daily_csv_path: Path,
    tx_csv_path: Path,
    exp_csv_path: Path,
) -> None:
    """Rewrite all 3 backup CSVs directly from the workbook so they stay 100% duplicate-free."""
    for p in (daily_csv_path, tx_csv_path, exp_csv_path):
        p.parent.mkdir(parents=True, exist_ok=True)

    _sheet_to_dataframe(wb[DAILY_RECORDS_SHEET], DAILY_RECORD_COLUMNS).to_csv(
        daily_csv_path, index=False, encoding="utf-8-sig"
    )
    _sheet_to_dataframe(wb[TRANSACTIONS_SHEET], TRANSACTION_COLUMNS).to_csv(
        tx_csv_path, index=False, encoding="utf-8-sig"
    )
    _sheet_to_dataframe(wb[EXPENDITURE_SHEET], EXPENDITURE_COLUMNS).to_csv(
        exp_csv_path, index=False, encoding="utf-8-sig"
    )


def _build_daily_summary_df(
    record_id: str,
    sheet_date: str,
    source_image: str,
    saved_at: str,
    tx_saved_df: pd.DataFrame,
    exp_saved_df: pd.DataFrame,
    review_flags: list[str] | None = None,
) -> pd.DataFrame:
    """Compute the 1-row-per-sheet summary record for the Daily_Records tab."""
    # Unique centers
    centers: list[str] = []
    for series in (
        tx_saved_df["Center"] if not tx_saved_df.empty else pd.Series(dtype=str),
        exp_saved_df["Center"] if not exp_saved_df.empty else pd.Series(dtype=str),
    ):
        for val in series:
            c = str(val).strip()
            if c and c != "-" and c not in centers:
                centers.append(c)

    # Unique companies (excluding Cancel and '-')
    companies: list[str] = []
    company_series_list = []
    if not tx_saved_df.empty:
        company_series_list.extend([tx_saved_df["Actual_Sale_Company"], tx_saved_df["Booking_Sale_Company"]])
    if not exp_saved_df.empty:
        company_series_list.append(exp_saved_df["Company_Name"])
    for series in company_series_list:
        for val in series:
            comp = str(val).strip()
            if comp and comp not in ("-", "Cancel") and comp not in companies:
                companies.append(comp)

    # Unique numbered lots
    if not tx_saved_df.empty:
        non_summary = tx_saved_df[~tx_saved_df["Row_Type"].isin(["Stock", "Total"])]
        unique_snos = {str(v).strip() for v in non_summary["S_No"] if str(v).strip()}
        lot_count = len(unique_snos)
        total_pur_weigh = round(
            sum(v for v in (_to_float(x) for x in non_summary["Actual_Purchase_Weighment"]) if v is not None),
            2,
        )
        total_sale_weigh = round(
            sum(v for v in (_to_float(x) for x in non_summary["Actual_Sale_Weighment"]) if v is not None),
            2,
        )
    else:
        lot_count = 0
        total_pur_weigh = 0.0
        total_sale_weigh = 0.0

    # Total expenditure & average per kg
    if not exp_saved_df.empty:
        total_exp = round(
            sum(v for v in (_to_float(x) for x in exp_saved_df["Total_Exp"]) if v is not None),
            2,
        )
        exp_weigh = sum(
            v for v in (_to_float(x) for x in exp_saved_df["Total_Pur_Weighment"]) if v is not None
        )
        if total_exp > 0 and exp_weigh > 0:
            avg_per_kg: str | float = round(total_exp / exp_weigh, 2)
        elif total_exp > 0 and total_pur_weigh > 0:
            avg_per_kg = round(total_exp / total_pur_weigh, 2)
        else:
            avg_per_kg = ""
    else:
        total_exp = 0.0
        avg_per_kg = ""

    flags_text = "; ".join(f.strip() for f in (review_flags or []) if f.strip())

    row = {
        "Record_ID": record_id,
        "Sheet_Date": sheet_date,
        "Source_Image": source_image,
        "Saved_At": saved_at,
        "Centers": ", ".join(centers),
        "Companies": ", ".join(companies),
        "Lot_Count": lot_count,
        "Transaction_Rows": len(tx_saved_df),
        "Total_Purchase_Weighment": total_pur_weigh,
        "Total_Sale_Weighment": total_sale_weigh,
        "Expenditure_Rows": len(exp_saved_df),
        "Total_Expenditure": total_exp,
        "Avg_Exp_Per_Kg": avg_per_kg,
        "Review_Flags": flags_text,
    }
    return pd.DataFrame([row], columns=DAILY_RECORD_COLUMNS)


def check_duplicates(
    sheet_date: str,
    source_image: str,
    excel_path: Path = EXCEL_PATH,
) -> DuplicateCheckResult:
    """Check whether the given Sheet_Date or Source_Image already exists in records.xlsx."""
    if not excel_path.exists():
        return DuplicateCheckResult(
            has_duplicate=False,
            matching_date_rows=0,
            matching_image_rows=0,
            message="",
        )

    clean_date = sheet_date.strip()
    clean_image = source_image.strip()
    date_matches = 0
    image_matches = 0

    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        try:
            for sheet_name in (DAILY_RECORDS_SHEET, TRANSACTIONS_SHEET, EXPENDITURE_SHEET):
                if sheet_name not in wb.sheetnames:
                    continue
                ws = wb[sheet_name]
                rows_iter = ws.iter_rows(values_only=True)
                headers = next(rows_iter, None)
                if not headers:
                    continue
                try:
                    date_idx = headers.index("Sheet_Date")
                    img_idx = headers.index("Source_Image")
                except ValueError:
                    continue

                for r in rows_iter:
                    r_date = str(r[date_idx]).strip() if date_idx < len(r) and r[date_idx] is not None else ""
                    r_img = str(r[img_idx]).strip() if img_idx < len(r) and r[img_idx] is not None else ""
                    if clean_date and r_date == clean_date:
                        date_matches += 1
                    if clean_image and r_img == clean_image:
                        image_matches += 1
        finally:
            wb.close()
    except Exception:
        return DuplicateCheckResult(
            has_duplicate=False,
            matching_date_rows=0,
            matching_image_rows=0,
            message="",
        )

    if date_matches == 0 and image_matches == 0:
        return DuplicateCheckResult(
            has_duplicate=False,
            matching_date_rows=0,
            matching_image_rows=0,
            message="",
        )

    parts: list[str] = []
    if date_matches > 0:
        parts.append(f"sheet date `{clean_date}`")
    if image_matches > 0:
        parts.append(f"image `{clean_image}`")
    message = (
        "A record already exists in `records.xlsx` for "
        + " and ".join(parts)
        + "."
    )
    return DuplicateCheckResult(
        has_duplicate=True,
        matching_date_rows=date_matches,
        matching_image_rows=image_matches,
        message=message,
    )


def save_sheet_records(
    sheet_date: str,
    source_image: str,
    transactions_df: pd.DataFrame,
    expenditure_df: pd.DataFrame,
    include_stock_and_total: bool = False,
    replace_existing: bool = False,
    review_flags: list[str] | None = None,
    excel_path: Path = EXCEL_PATH,
    daily_csv_path: Path = DAILY_BACKUP_CSV_PATH,
    tx_csv_path: Path = TX_BACKUP_CSV_PATH,
    exp_csv_path: Path = EXP_BACKUP_CSV_PATH,
) -> SaveResult:
    """Save one sheet as a linked Record_ID across Daily_Records, Transactions, and Expenditure."""
    if is_file_locked(excel_path):
        raise ExcelLockedError(
            "Please close `records.xlsx` in Excel and click Save again."
        )

    saved_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    clean_date = sheet_date.strip()
    clean_image = source_image.strip()
    record_id = _make_record_id(clean_date)

    tx_clean = normalize_transactions_df(transactions_df).drop_duplicates().reset_index(drop=True)
    exp_clean = normalize_expenditure_df(expenditure_df).drop_duplicates().reset_index(drop=True)

    skipped_summary_rows = 0
    if not include_stock_and_total and not tx_clean.empty:
        summary_mask = tx_clean["Row_Type"].isin(["Stock", "Total"])
        skipped_summary_rows = int(summary_mask.sum())
        tx_clean = tx_clean[~summary_mask].reset_index(drop=True)

    # Prepend metadata columns (Record_ID, Sheet_Date, Source_Image, Saved_At)
    tx_to_save = tx_clean.copy()
    tx_to_save.insert(0, "Saved_At", saved_at)
    tx_to_save.insert(0, "Source_Image", clean_image)
    tx_to_save.insert(0, "Sheet_Date", clean_date)
    tx_to_save.insert(0, "Record_ID", record_id)
    tx_to_save = tx_to_save[TRANSACTION_COLUMNS]

    exp_to_save = exp_clean.copy()
    exp_to_save.insert(0, "Saved_At", saved_at)
    exp_to_save.insert(0, "Source_Image", clean_image)
    exp_to_save.insert(0, "Sheet_Date", clean_date)
    exp_to_save.insert(0, "Record_ID", record_id)
    exp_to_save = exp_to_save[EXPENDITURE_COLUMNS]

    daily_to_save = _build_daily_summary_df(
        record_id=record_id,
        sheet_date=clean_date,
        source_image=clean_image,
        saved_at=saved_at,
        tx_saved_df=tx_to_save,
        exp_saved_df=exp_to_save,
        review_flags=review_flags,
    )

    replaced_rows = 0
    try:
        wb = _ensure_workbook(excel_path)
        if replace_existing:
            replaced_rows += _delete_matching_rows(wb[DAILY_RECORDS_SHEET], clean_date, clean_image, record_id)
            replaced_rows += _delete_matching_rows(wb[TRANSACTIONS_SHEET], clean_date, clean_image, record_id)
            replaced_rows += _delete_matching_rows(wb[EXPENDITURE_SHEET], clean_date, clean_image, record_id)

        _append_df_to_sheet(wb[DAILY_RECORDS_SHEET], daily_to_save, DAILY_RECORD_COLUMNS, is_transactions=False)
        tx_saved = _append_df_to_sheet(
            wb[TRANSACTIONS_SHEET], tx_to_save, TRANSACTION_COLUMNS, is_transactions=True
        )
        exp_saved = _append_df_to_sheet(
            wb[EXPENDITURE_SHEET], exp_to_save, EXPENDITURE_COLUMNS, is_transactions=False
        )
        wb.save(excel_path)
        _sync_csv_from_workbook(wb, daily_csv_path, tx_csv_path, exp_csv_path)
        wb.close()
    except PermissionError as exc:
        raise ExcelLockedError(
            "Please close `records.xlsx` in Excel and click Save again."
        ) from exc
    except Exception as exc:
        raise StorageError(f"Failed to save to Excel: {exc}") from exc

    return SaveResult(
        record_id=record_id,
        transactions_saved=tx_saved,
        expenditure_saved=exp_saved,
        skipped_summary_rows=skipped_summary_rows,
        replaced_rows=replaced_rows,
        saved_at=saved_at,
        excel_path=excel_path,
        daily_csv_path=daily_csv_path,
        tx_csv_path=tx_csv_path,
        exp_csv_path=exp_csv_path,
    )


def load_saved_tables(
    excel_path: Path = EXCEL_PATH,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Load Daily_Records, Transactions, and Expenditure tabs from records.xlsx."""
    if not excel_path.exists():
        return (
            pd.DataFrame(columns=DAILY_RECORD_COLUMNS),
            pd.DataFrame(columns=TRANSACTION_COLUMNS),
            pd.DataFrame(columns=EXPENDITURE_COLUMNS),
        )
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        try:
            daily_df = (
                _sheet_to_dataframe(wb[DAILY_RECORDS_SHEET], DAILY_RECORD_COLUMNS)
                if DAILY_RECORDS_SHEET in wb.sheetnames
                else pd.DataFrame(columns=DAILY_RECORD_COLUMNS)
            )
            tx_df = (
                _sheet_to_dataframe(wb[TRANSACTIONS_SHEET], TRANSACTION_COLUMNS)
                if TRANSACTIONS_SHEET in wb.sheetnames
                else pd.DataFrame(columns=TRANSACTION_COLUMNS)
            )
            exp_df = (
                _sheet_to_dataframe(wb[EXPENDITURE_SHEET], EXPENDITURE_COLUMNS)
                if EXPENDITURE_SHEET in wb.sheetnames
                else pd.DataFrame(columns=EXPENDITURE_COLUMNS)
            )
            return daily_df, tx_df, exp_df
        finally:
            wb.close()
    except Exception:
        return (
            pd.DataFrame(columns=DAILY_RECORD_COLUMNS),
            pd.DataFrame(columns=TRANSACTION_COLUMNS),
            pd.DataFrame(columns=EXPENDITURE_COLUMNS),
        )


def delete_record(
    record_id: str,
    excel_path: Path = EXCEL_PATH,
    daily_csv_path: Path = DAILY_BACKUP_CSV_PATH,
    tx_csv_path: Path = TX_BACKUP_CSV_PATH,
    exp_csv_path: Path = EXP_BACKUP_CSV_PATH,
) -> int:
    """Delete one Record_ID across all 3 tabs in records.xlsx and re-sync all CSV backups."""
    if not excel_path.exists():
        return 0
    if is_file_locked(excel_path):
        raise ExcelLockedError(
            "Please close `records.xlsx` in Excel and try deleting again."
        )

    clean_rec = record_id.strip()
    if not clean_rec:
        return 0

    removed = 0
    try:
        wb = _ensure_workbook(excel_path)
        for sheet_name in (DAILY_RECORDS_SHEET, TRANSACTIONS_SHEET, EXPENDITURE_SHEET):
            removed += _delete_matching_rows(wb[sheet_name], "", "", clean_rec)
        wb.save(excel_path)
        _sync_csv_from_workbook(wb, daily_csv_path, tx_csv_path, exp_csv_path)
        wb.close()
    except PermissionError as exc:
        raise ExcelLockedError(
            "Please close `records.xlsx` in Excel and try deleting again."
        ) from exc
    except Exception as exc:
        raise StorageError(f"Failed to delete record `{clean_rec}`: {exc}") from exc

    return removed


def clear_all_records(
    excel_path: Path = EXCEL_PATH,
    daily_csv_path: Path = DAILY_BACKUP_CSV_PATH,
    tx_csv_path: Path = TX_BACKUP_CSV_PATH,
    exp_csv_path: Path = EXP_BACKUP_CSV_PATH,
) -> None:
    """Remove records.xlsx and all CSV backups cleanly to start fresh."""
    if is_file_locked(excel_path):
        raise ExcelLockedError(
            "Please close `records.xlsx` in Excel and try clearing again."
        )
    try:
        for path in (excel_path, daily_csv_path, tx_csv_path, exp_csv_path):
            if path.exists():
                path.unlink()
    except PermissionError as exc:
        raise ExcelLockedError(
            "Please close `records.xlsx` in Excel and try clearing again."
        ) from exc
    except Exception as exc:
        raise StorageError(f"Failed to clear database: {exc}") from exc


def get_database_stats(excel_path: Path = EXCEL_PATH) -> dict[str, int]:
    """Return total saved Records (sheets), Transactions rows, and Expenditure rows."""
    daily_df, tx_df, exp_df = load_saved_tables(excel_path)
    return {
        "unique_sheets": len(daily_df),
        "transactions_rows": len(tx_df),
        "expenditure_rows": len(exp_df),
    }


def get_recent_sheets(limit: int = 10, excel_path: Path = EXCEL_PATH) -> pd.DataFrame:
    """Return a summary DataFrame of the most recently saved daily records."""
    cols = ["Record_ID", "Sheet_Date", "Lot_Count", "Total_Purchase_Weighment", "Total_Expenditure", "Saved_At"]
    daily_df, _, _ = load_saved_tables(excel_path)
    if daily_df.empty:
        return pd.DataFrame(columns=cols)
    out = daily_df.sort_values(by="Saved_At", ascending=False).head(limit).reset_index(drop=True)
    return out[cols]
