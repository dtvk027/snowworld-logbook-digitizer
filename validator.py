"""Automated discrepancy, math, and completeness checks for extracted logbook sheets."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
import re

import pandas as pd

from schema import normalize_expenditure_df, normalize_transactions_df

_PLAIN_NUM_RE = re.compile(r"^-?\d{1,3}(?:,\d{3})*(?:\.\d+)?$|^-?\d+(?:\.\d+)?$")


@dataclass
class ValidationReport:
    """Results of running pre-save discrepancy checks on a sheet."""

    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    passed: list[str] = field(default_factory=list)

    @property
    def has_issues(self) -> bool:
        return bool(self.errors or self.warnings)


def _to_float(value: object) -> float | None:
    """Parse plain numeric strings (including commas); return None for blanks, '-', or expressions."""
    if value is None:
        return None
    text = str(value).strip()
    if not text or text == "-":
        return None
    if not _PLAIN_NUM_RE.match(text):
        return None
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


def validate_sheet(
    sheet_date: str,
    transactions_df: pd.DataFrame,
    expenditure_df: pd.DataFrame,
) -> ValidationReport:
    """Run date, completeness, duplicate, and arithmetic cross-checks on both tables."""
    report = ValidationReport()

    # 1. Sheet Date format validation (DD-MM-YYYY)
    clean_date = (sheet_date or "").strip()
    if not clean_date:
        report.errors.append("Sheet Date is empty. Enter the date in DD-MM-YYYY format (e.g. 19-11-2026).")
    else:
        try:
            datetime.strptime(clean_date, "%d-%m-%Y")
            report.passed.append(f"Sheet Date `{clean_date}` is a valid DD-MM-YYYY date.")
        except ValueError:
            report.errors.append(
                f"Sheet Date `{clean_date}` is not in DD-MM-YYYY format (expected e.g. `19-11-2026`)."
            )

    tx = normalize_transactions_df(transactions_df)
    exp = normalize_expenditure_df(expenditure_df)

    if tx.empty and exp.empty:
        report.errors.append("Both Transactions and Expenditure tables are empty.")
        return report

    # 2. Transactions completeness & internal duplicate checks
    if not tx.empty:
        data_rows = tx[tx["Row_Type"].isin(["Normal", "Sub_Line"])]
        stock_rows = tx[tx["Row_Type"] == "Stock"]
        total_rows = tx[tx["Row_Type"] == "Total"]

        # Missing identity fields on Normal / Sub_Line rows
        for idx, row in data_rows.iterrows():
            missing = [
                col
                for col in ("S_No", "Center", "Agent_Farmer_Name")
                if not str(row.get(col, "")).strip()
            ]
            if missing:
                report.warnings.append(
                    f"Transactions row #{idx + 1} ({row['Row_Type']}): missing {', '.join(missing)}."
                )

        # Duplicate rows within the same uploaded sheet
        dup_mask = data_rows.duplicated(keep=False)
        if dup_mask.any():
            dup_count = int(dup_mask.sum())
            report.warnings.append(
                f"Transactions table contains {dup_count} identical duplicate row(s) within this sheet."
            )

        # Cross-check Actual Purchase Weighment against printed Total row
        if not total_rows.empty:
            total_row = total_rows.iloc[-1]
            printed_pur_total = _to_float(total_row.get("Actual_Purchase_Weighment"))
            printed_sale_total = _to_float(total_row.get("Actual_Sale_Weighment"))

            # Purchase total on sheets includes Normal + Sub_Line + Stock rows
            pur_rows = pd.concat([data_rows, stock_rows], ignore_index=True)
            calc_pur_total = sum(
                val for val in (_to_float(v) for v in pur_rows["Actual_Purchase_Weighment"]) if val is not None
            )
            calc_sale_total = sum(
                val for val in (_to_float(v) for v in data_rows["Actual_Sale_Weighment"]) if val is not None
            )

            if printed_pur_total is not None:
                diff = abs(calc_pur_total - printed_pur_total)
                if diff <= 0.15:
                    report.passed.append(
                        f"Purchase Weighment total matches sheet Total ({calc_pur_total:,.2f} kg)."
                    )
                else:
                    report.warnings.append(
                        f"Purchase Weighment mismatch: sum of rows is {calc_pur_total:,.2f} kg, "
                        f"but sheet Total says {printed_pur_total:,.2f} kg (difference: {calc_pur_total - printed_pur_total:+,.2f} kg)."
                    )

            if printed_sale_total is not None:
                diff = abs(calc_sale_total - printed_sale_total)
                if diff <= 0.15:
                    report.passed.append(
                        f"Sale Weighment total matches sheet Total ({calc_sale_total:,.2f} kg)."
                    )
                else:
                    report.warnings.append(
                        f"Sale Weighment mismatch: sum of rows is {calc_sale_total:,.2f} kg, "
                        f"but sheet Total says {printed_sale_total:,.2f} kg (difference: {calc_sale_total - printed_sale_total:+,.2f} kg)."
                    )

    # 3. Expenditure arithmetic & duplicate checks
    if not exp.empty:
        exp_dup_mask = exp.duplicated(keep=False)
        if exp_dup_mask.any():
            report.warnings.append(
                f"Expenditure table contains {int(exp_dup_mask.sum())} identical duplicate row(s)."
            )

        for idx, row in exp.iterrows():
            s_no_label = row.get("S_No") or f"#{idx + 1}"
            total_exp = _to_float(row.get("Total_Exp"))
            total_weigh = _to_float(row.get("Total_Pur_Weighment"))
            avg_per_kg = _to_float(row.get("Avg_Per_Kgs"))

            if total_exp is not None:
                component_cols = [
                    "General_Expenses_Amount",
                    "Ice_Amount",
                    "Transport_Local",
                    "Transport_Hire_Non_Local",
                    "Packing_Charges",
                ]
                calc_exp = sum(
                    val for val in (_to_float(row.get(c)) for c in component_cols) if val is not None
                )
                if abs(calc_exp - total_exp) <= 1.0:
                    report.passed.append(
                        f"Expenditure S.No {s_no_label}: Total exp matches sum of charges ({total_exp:,.2f})."
                    )
                else:
                    report.warnings.append(
                        f"Expenditure S.No {s_no_label}: sum of charges is {calc_exp:,.2f}, "
                        f"but Total exp says {total_exp:,.2f} (difference: {calc_exp - total_exp:+,.2f})."
                    )

            if total_exp is not None and total_weigh is not None and total_weigh > 0 and avg_per_kg is not None:
                calc_avg = total_exp / total_weigh
                if abs(calc_avg - avg_per_kg) <= 0.05:
                    report.passed.append(
                        f"Expenditure S.No {s_no_label}: Avg Per kgs matches ({avg_per_kg:.2f})."
                    )
                else:
                    report.warnings.append(
                        f"Expenditure S.No {s_no_label}: Total exp / Weighment = {calc_avg:.2f}, "
                        f"but Avg Per kgs says {avg_per_kg:.2f}."
                    )

    return report
