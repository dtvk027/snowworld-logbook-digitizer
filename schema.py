"""Pydantic schemas and canonical column definitions for daily logbook sheets."""

from __future__ import annotations

from typing import Literal

import pandas as pd
from pydantic import BaseModel, Field

RowType = Literal["Normal", "Sub_Line", "Stock", "Total"]

METADATA_COLUMNS: list[str] = [
    "Record_ID",
    "Sheet_Date",
    "Source_Image",
    "Saved_At",
]

DAILY_RECORD_COLUMNS: list[str] = [
    "Record_ID",
    "Sheet_Date",
    "Source_Image",
    "Saved_At",
    "Centers",
    "Companies",
    "Lot_Count",
    "Transaction_Rows",
    "Total_Purchase_Weighment",
    "Total_Sale_Weighment",
    "Expenditure_Rows",
    "Total_Expenditure",
    "Avg_Exp_Per_Kg",
    "Review_Flags",
]

TRANSACTION_DATA_COLUMNS: list[str] = [
    "Row_Type",
    "S_No",
    "Center",
    "Agent_Farmer_Name",
    "Grader_Name",
    "Booking_Purchase_Count",
    "Booking_Purchase_W",
    "Booking_Purchase_Rate",
    "Booking_Sale_Company",
    "Booking_Sale_W",
    "Booking_Sale_Rate",
    "Remarks",
    "Actual_Purchase_Count",
    "Actual_Purchase_Weighment",
    "Actual_Purchase_Rate",
    "Actual_Sale_Company",
    "Actual_Sale_Count",
    "Actual_Sale_Weighment",
    "Actual_Sale_Rate",
]

TRANSACTION_COLUMNS: list[str] = METADATA_COLUMNS + TRANSACTION_DATA_COLUMNS

EXPENDITURE_DATA_COLUMNS: list[str] = [
    "S_No",
    "Center",
    "General_Expenses_Samples",
    "General_Expenses_Amount",
    "Ice_Company",
    "Ice",
    "Ice_Amount",
    "Vehicle_No_Local",
    "Transport_Local",
    "Vehicle_No_Non_Local",
    "Transport_Hire_Non_Local",
    "Packing_Boys",
    "Packing_Charges",
    "Total_Exp",
    "Total_Pur_Weighment",
    "Avg_Per_Kgs",
    "Company_Name",
]

EXPENDITURE_COLUMNS: list[str] = METADATA_COLUMNS + EXPENDITURE_DATA_COLUMNS

# Human-readable labels for Streamlit editors and Excel headers
TRANSACTION_DISPLAY_LABELS: dict[str, str] = {
    "Sheet_Date": "Sheet Date",
    "Source_Image": "Source Image",
    "Saved_At": "Saved At",
    "Row_Type": "Row Type",
    "S_No": "S.No",
    "Center": "Center",
    "Agent_Farmer_Name": "Agent/Farmer Name",
    "Grader_Name": "Grader Name",
    "Booking_Purchase_Count": "Booking Pur. Count",
    "Booking_Purchase_W": "Booking Pur. W",
    "Booking_Purchase_Rate": "Booking Pur. Rate",
    "Booking_Sale_Company": "Booking Sale Company",
    "Booking_Sale_W": "Booking Sale W",
    "Booking_Sale_Rate": "Booking Sale Rate",
    "Remarks": "Remarks",
    "Actual_Purchase_Count": "Actual Pur. Count",
    "Actual_Purchase_Weighment": "Actual Pur. Weighment",
    "Actual_Purchase_Rate": "Actual Pur. Rate",
    "Actual_Sale_Company": "Actual Sale Company",
    "Actual_Sale_Count": "Actual Sale Count",
    "Actual_Sale_Weighment": "Actual Sale Weighment",
    "Actual_Sale_Rate": "Actual Sale Rate",
}

EXPENDITURE_DISPLAY_LABELS: dict[str, str] = {
    "Sheet_Date": "Sheet Date",
    "Source_Image": "Source Image",
    "Saved_At": "Saved At",
    "S_No": "S.No",
    "Center": "Center",
    "General_Expenses_Samples": "General expenses\\Samples",
    "General_Expenses_Amount": "Amount (Gen Exp)",
    "Ice_Company": "Ice Company",
    "Ice": "Ice",
    "Ice_Amount": "Amount (Ice)",
    "Vehicle_No_Local": "Vehicle No (Local)",
    "Transport_Local": "Transport (Local)",
    "Vehicle_No_Non_Local": "Vehicle No (Non-Local)",
    "Transport_Hire_Non_Local": "Transport Hire (Non Local)",
    "Packing_Boys": "Packing Boys",
    "Packing_Charges": "Packing Charges",
    "Total_Exp": "Total exp",
    "Total_Pur_Weighment": "Total Pur Weighment",
    "Avg_Per_Kgs": "Avg Per kgs",
    "Company_Name": "Company Name",
}


class TransactionRow(BaseModel):
    """Single row from the top BOOKING / ACTUAL table."""

    Row_Type: RowType = Field(
        default="Normal",
        description=(
            "Classification of the row: 'Normal' for the first line of a numbered S.No entry; "
            "'Sub_Line' for continuation lines under the same S.No where S.No/Center/Agent_Farmer_Name "
            "are carried forward from the parent row; 'Stock' for summary stock rows at the bottom; "
            "'Total' for total rows at the bottom."
        ),
    )
    S_No: str = Field(
        default="",
        description="Serial number (e.g. '1', '2'). Carry forward on Sub_Line rows; leave blank for Stock/Total rows.",
    )
    Center: str = Field(
        default="",
        description="Center code (e.g. 'BVRM', 'MKP'). Carry forward on Sub_Line rows.",
    )
    Agent_Farmer_Name: str = Field(
        default="",
        description=(
            "Agent or Farmer name (e.g. 'Sandeep (Ragavaraju)', 'Vigneswara sea foods'). "
            "Carry forward on Sub_Line rows. For Stock/Total rows, put 'stock' or 'Total'."
        ),
    )
    Grader_Name: str = Field(
        default="",
        description="Grader name (e.g. '(CG)', 'Balu /Suribabu', or 'Cancel').",
    )
    Booking_Purchase_Count: str = Field(
        default="",
        description="BOOKING -> Purchase -> Count (keep raw strings like '70', '60/80').",
    )
    Booking_Purchase_W: str = Field(
        default="",
        description="BOOKING -> Purchase -> W (weight/tons).",
    )
    Booking_Purchase_Rate: str = Field(
        default="",
        description="BOOKING -> Purchase -> Rate.",
    )
    Booking_Sale_Company: str = Field(
        default="",
        description="BOOKING -> Sale -> Company (e.g. 'Snow world', 'Rathaiya', 'Cancel').",
    )
    Booking_Sale_W: str = Field(
        default="",
        description="BOOKING -> Sale -> W.",
    )
    Booking_Sale_Rate: str = Field(
        default="",
        description="BOOKING -> Sale -> Rate.",
    )
    Remarks: str = Field(
        default="",
        description="Middle Remarks column (preserve '-' or text; leave empty if blank).",
    )
    Actual_Purchase_Count: str = Field(
        default="",
        description="ACTUAL -> Purchase -> Count (e.g. '68', 'Soft', '37.3', '-').",
    )
    Actual_Purchase_Weighment: str = Field(
        default="",
        description="ACTUAL -> Purchase -> Weighment (e.g. '3840', '2051.4', '10,097.90').",
    )
    Actual_Purchase_Rate: str = Field(
        default="",
        description=(
            "ACTUAL -> Purchase -> Rate. If a handwritten correction is written above/over a printed "
            "number (e.g. handwritten '435' above circled '440'), use the handwritten value ('435') "
            "and record the override in Review_Flags."
        ),
    )
    Actual_Sale_Company: str = Field(
        default="",
        description="ACTUAL -> Sale -> Company (e.g. 'Snow world', 'N C E L', 'Cancel', '-').",
    )
    Actual_Sale_Count: str = Field(
        default="",
        description="ACTUAL -> Sale -> Count.",
    )
    Actual_Sale_Weighment: str = Field(
        default="",
        description="ACTUAL -> Sale -> Weighment.",
    )
    Actual_Sale_Rate: str = Field(
        default="",
        description="ACTUAL -> Sale -> Rate (preserve expressions like '305+22' verbatim).",
    )


class ExpenditureRow(BaseModel):
    """Single numbered row from the bottom EXPENDITURE table."""

    S_No: str = Field(default="", description="Serial number (e.g. '1', '2').")
    Center: str = Field(default="", description="Center code (e.g. 'BVRM').")
    General_Expenses_Samples: str = Field(
        default="",
        description="General expenses\\Samples column (e.g. 'SW-02(Balu)').",
    )
    General_Expenses_Amount: str = Field(
        default="",
        description="Amount column immediately after General expenses\\Samples.",
    )
    Ice_Company: str = Field(
        default="",
        description="Ice Company column (e.g. 'SSRI-BVRM').",
    )
    Ice: str = Field(
        default="",
        description="Ice quantity/unit (preserve alphanumeric strings like '40can').",
    )
    Ice_Amount: str = Field(
        default="",
        description="Amount column immediately after Ice (e.g. '8800').",
    )
    Vehicle_No_Local: str = Field(
        default="",
        description="Vehicle No for local transport (e.g. 'AP 39 UC 3194').",
    )
    Transport_Local: str = Field(
        default="",
        description="Transport (Local) cost or '-'.",
    )
    Vehicle_No_Non_Local: str = Field(
        default="",
        description="Vehicle No for non-local transport (e.g. 'AP 39 UC 3194').",
    )
    Transport_Hire_Non_Local: str = Field(
        default="",
        description="Transport Hire (Non Local) amount (e.g. '90000').",
    )
    Packing_Boys: str = Field(
        default="",
        description="Packing Boys description (e.g. 'Krishna boys -6').",
    )
    Packing_Charges: str = Field(
        default="",
        description="Packing Charges amount (e.g. '4500').",
    )
    Total_Exp: str = Field(
        default="",
        description="Total exp amount (e.g. '103300').",
    )
    Total_Pur_Weighment: str = Field(
        default="",
        description="Total Pur Weighment (e.g. '5917.4').",
    )
    Avg_Per_Kgs: str = Field(
        default="",
        description="Avg Per kgs (e.g. '17.46').",
    )
    Company_Name: str = Field(
        default="",
        description="Company Name (e.g. 'Snow world', 'Rathaiya', 'J L S F').",
    )


class SheetExtraction(BaseModel):
    """Complete structured output extracted from one daily logbook sheet image."""

    Sheet_Date: str = Field(
        default="",
        description="Date printed at the top-center of the sheet, e.g. '19-11-2026' or '14-10-2026'.",
    )
    Transactions: list[TransactionRow] = Field(
        default_factory=list,
        description="All rows from the top BOOKING & ACTUAL table, including Sub_Line, Stock, and Total rows.",
    )
    Expenditure: list[ExpenditureRow] = Field(
        default_factory=list,
        description=(
            "Numbered rows from the bottom EXPENDITURE table. Do NOT include orphan sub-footer "
            "per-kg rate breakdown lines (e.g. 1.49, 15.21, 0.76, 17.46) as rows."
        ),
    )
    Review_Flags: list[str] = Field(
        default_factory=list,
        description=(
            "Human-readable warnings for the operator: list every handwritten correction/override "
            "(e.g. 'S.No 2 Actual Purchase Rate: handwritten 435 over printed 440'), any blurry or "
            "uncertain cell, any expression like '305+22', or any ignored sub-footer rate line."
        ),
    )


def _clean_cell(value: object) -> str:
    """Convert None/NaN values to clean empty strings without altering raw text."""
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    return str(value).strip()


def transactions_to_df(rows: list[TransactionRow]) -> pd.DataFrame:
    """Convert TransactionRow models into an editable DataFrame."""
    records = [row.model_dump() for row in rows]
    df = pd.DataFrame(records, columns=TRANSACTION_DATA_COLUMNS)
    for col in TRANSACTION_DATA_COLUMNS:
        df[col] = df[col].map(_clean_cell)
    return df


def expenditure_to_df(rows: list[ExpenditureRow]) -> pd.DataFrame:
    """Convert ExpenditureRow models into an editable DataFrame."""
    records = [row.model_dump() for row in rows]
    df = pd.DataFrame(records, columns=EXPENDITURE_DATA_COLUMNS)
    for col in EXPENDITURE_DATA_COLUMNS:
        df[col] = df[col].map(_clean_cell)
    return df


def normalize_transactions_df(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure an edited Transactions DataFrame has exact canonical columns and clean strings."""
    out = df.copy()
    for col in TRANSACTION_DATA_COLUMNS:
        if col not in out.columns:
            out[col] = ""
    out = out[TRANSACTION_DATA_COLUMNS].copy()
    for col in TRANSACTION_DATA_COLUMNS:
        out[col] = out[col].map(_clean_cell)
    # Default blank Row_Type on newly added rows to "Normal"
    out["Row_Type"] = out["Row_Type"].replace("", "Normal")
    # Drop completely empty rows (where everything except Row_Type is empty)
    non_type_cols = [c for c in TRANSACTION_DATA_COLUMNS if c != "Row_Type"]
    has_data = out[non_type_cols].apply(lambda r: any(val != "" for val in r), axis=1)
    return out[has_data].reset_index(drop=True)


def normalize_expenditure_df(df: pd.DataFrame) -> pd.DataFrame:
    """Ensure an edited Expenditure DataFrame has exact canonical columns and clean strings."""
    out = df.copy()
    for col in EXPENDITURE_DATA_COLUMNS:
        if col not in out.columns:
            out[col] = ""
    out = out[EXPENDITURE_DATA_COLUMNS].copy()
    for col in EXPENDITURE_DATA_COLUMNS:
        out[col] = out[col].map(_clean_cell)
    has_data = out.apply(lambda r: any(val != "" for val in r), axis=1)
    return out[has_data].reset_index(drop=True)
