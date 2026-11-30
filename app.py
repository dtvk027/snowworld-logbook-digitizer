"""Streamlit web application for digitizing daily paper logbook sheets into Excel."""

from __future__ import annotations

import hashlib
import os

from dotenv import load_dotenv
import pandas as pd
import streamlit as st

from extractor import (
    DEFAULT_MODEL,
    ExtractionError,
    ImageLoadError,
    MissingAPIKeyError,
    QuotaExceededError,
    extract_sheet,
    load_pil_image,
)
from schema import (
    EXPENDITURE_DATA_COLUMNS,
    EXPENDITURE_DISPLAY_LABELS,
    TRANSACTION_DATA_COLUMNS,
    TRANSACTION_DISPLAY_LABELS,
    expenditure_to_df,
    transactions_to_df,
)
from storage import (
    EXCEL_PATH,
    ExcelLockedError,
    StorageError,
    check_duplicates,
    clear_all_records,
    delete_record,
    get_database_stats,
    get_recent_sheets,
    load_saved_tables,
    save_sheet_records,
)
from validator import validate_sheet

load_dotenv(override=False)

st.set_page_config(
    page_title="Daily Logbook Digitizer",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.4rem;
        padding-bottom: 2rem;
    }
    .stButton > button[kind="primary"] {
        font-weight: 600;
        padding: 0.6rem 1.2rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def _file_digest(file_bytes: bytes) -> str:
    return hashlib.sha256(file_bytes).hexdigest()[:16]


def _get_env_status() -> tuple[bool, str]:
    # Support Streamlit Community Cloud secrets seamlessly alongside local .env
    try:
        if "GEMINI_API_KEY" in st.secrets and not os.getenv("GEMINI_API_KEY"):
            os.environ["GEMINI_API_KEY"] = str(st.secrets["GEMINI_API_KEY"]).strip()
        if "GEMINI_MODEL" in st.secrets and not os.getenv("GEMINI_MODEL"):
            os.environ["GEMINI_MODEL"] = str(st.secrets["GEMINI_MODEL"]).strip()
    except Exception:
        pass

    api_key = (os.getenv("GEMINI_API_KEY") or "").strip()
    model = (os.getenv("GEMINI_MODEL") or DEFAULT_MODEL).strip()
    is_valid = bool(api_key) and api_key.lower() not in {"your_key_here", "your_api_key_here"}
    return is_valid, model


def _build_tx_column_config() -> dict:
    config: dict = {
        "Row_Type": st.column_config.SelectboxColumn(
            label=TRANSACTION_DISPLAY_LABELS["Row_Type"],
            options=["Normal", "Sub_Line", "Stock", "Total"],
            required=True,
            default="Normal",
            width="small",
        )
    }
    for col in TRANSACTION_DATA_COLUMNS:
        if col == "Row_Type":
            continue
        config[col] = st.column_config.TextColumn(
            label=TRANSACTION_DISPLAY_LABELS.get(col, col),
            default="",
        )
    return config


def _build_exp_column_config() -> dict:
    return {
        col: st.column_config.TextColumn(
            label=EXPENDITURE_DISPLAY_LABELS.get(col, col),
            default="",
        )
        for col in EXPENDITURE_DATA_COLUMNS
    }


def _open_local_excel() -> None:
    """Open data/records.xlsx directly in Microsoft Excel on Windows."""
    if not EXCEL_PATH.exists():
        st.warning("No `records.xlsx` file exists yet. Save a sheet first.")
        return
    try:
        os.startfile(str(EXCEL_PATH.resolve()))  # type: ignore[attr-defined]
        st.toast("Opened records.xlsx in Excel. Remember to close Excel before your next Save!")
    except Exception as exc:
        st.warning(f"Could not launch Excel automatically: {exc}")


def _render_sidebar() -> None:
    with st.sidebar:
        st.header("📋 Logbook Status")

        key_ok, model_name = _get_env_status()
        if key_ok:
            st.success(f"Gemini API Ready (`{model_name}`)")
        else:
            st.error("`GEMINI_API_KEY` not set")
            st.caption(
                "Copy `.env.example` to `.env`, paste your free Google AI Studio key, "
                "and restart the app."
            )

        st.divider()
        st.subheader("Live Master Excel")
        st.caption(f"Auto-updates in place:\n`{EXCEL_PATH.resolve()}`")

        stats = get_database_stats()
        c1, c2 = st.columns(2)
        c1.metric("Saved Sheets", stats["unique_sheets"])
        c2.metric("Transactions", stats["transactions_rows"])
        st.metric("Expenditure Rows", stats["expenditure_rows"])

        if EXCEL_PATH.exists():
            if os.name == "nt" and st.button("📂 Open records.xlsx in Excel", width="stretch"):
                _open_local_excel()
            try:
                excel_bytes = EXCEL_PATH.read_bytes()
                st.download_button(
                    label="⬇️ Export Copy (Optional)",
                    data=excel_bytes,
                    file_name="records.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                )
            except PermissionError:
                st.warning("`records.xlsx` is currently open in Excel.")
        else:
            st.info("No `records.xlsx` created yet. Save your first sheet to generate it.")

        st.divider()
        st.subheader("Recently Saved Sheets")
        recent_df = get_recent_sheets(limit=8)
        if recent_df.empty:
            st.caption("No sheets saved yet.")
        else:
            st.dataframe(
                recent_df,
                width="stretch",
                hide_index=True,
            )


def _render_image_panel(image_bytes: bytes, file_id: str) -> None:
    rot_key = f"rotation_{file_id}"
    if rot_key not in st.session_state:
        st.session_state[rot_key] = 0

    ctrl1, ctrl2, ctrl3 = st.columns([1.2, 1, 1])
    with ctrl1:
        st.toggle(
            "Zoom",
            key="zoom_image_toggle",
            help="Expand the sheet photo across the full screen for reading small handwriting.",
        )
    with ctrl2:
        if st.button("↺ Left", key=f"rot_l_{file_id}", width="stretch"):
            st.session_state[rot_key] = (st.session_state[rot_key] + 90) % 360
    with ctrl3:
        if st.button("↻ Right", key=f"rot_r_{file_id}", width="stretch"):
            st.session_state[rot_key] = (st.session_state[rot_key] - 90) % 360

    try:
        pil_img = load_pil_image(image_bytes)
        angle = st.session_state[rot_key]
        if angle:
            pil_img = pil_img.rotate(angle, expand=True)
        st.image(pil_img, width="stretch")
    except ImageLoadError as exc:
        st.error(str(exc))


def _render_editor_panel(file_id: str, filename: str) -> None:
    state_key = f"extracted_{file_id}"
    data = st.session_state.get(state_key)

    if data is None:
        st.info(
            "Click **✨ Extract Data from Sheet** above to read both tables automatically "
            "using Gemini Vision."
        )
        return

    # 1. Sheet Date & AI Review Flags
    sheet_date = st.text_input(
        "Sheet Date (DD-MM-YYYY)",
        value=data["sheet_date"],
        key=f"sheet_date_{file_id}",
        help="Verify the date printed at the top-center of the sheet.",
    )

    review_flags: list[str] = data.get("review_flags", [])
    if review_flags:
        bullet_lines = "\n".join(f"- {flag}" for flag in review_flags)
        st.warning(
            f"**AI Review Flags ({len(review_flags)} handwritten/uncertain item(s)):**\n\n{bullet_lines}"
        )

    # 2. Transactions Table
    st.subheader("1. Transactions (BOOKING & ACTUAL)")
    tx_df: pd.DataFrame = data["transactions_df"]

    summary_count = int(tx_df["Row_Type"].isin(["Stock", "Total"]).sum()) if not tx_df.empty else 0
    include_stock_total = st.checkbox(
        f"Include Stock & Total rows when saving ({summary_count} summary row(s) detected)",
        value=False,
        key=f"include_summary_{file_id}",
        help=(
            "Keep unchecked for clean Excel totals so Stock/Total rows are not double-counted. "
            "They remain visible below for math cross-checking."
        ),
    )

    edited_tx_df = st.data_editor(
        tx_df,
        key=f"tx_editor_{file_id}",
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        column_config=_build_tx_column_config(),
    )

    # 3. Expenditure Table
    st.subheader("2. Expenditure")
    exp_df: pd.DataFrame = data["expenditure_df"]
    edited_exp_df = st.data_editor(
        exp_df,
        key=f"exp_editor_{file_id}",
        num_rows="dynamic",
        width="stretch",
        hide_index=True,
        column_config=_build_exp_column_config(),
    )

    st.divider()

    # 4. Live Automated Discrepancy & Math Checks
    st.subheader("3. Automated Discrepancy & Quality Check")
    report = validate_sheet(sheet_date, edited_tx_df, edited_exp_df)

    if report.errors:
        st.error("**Fix these errors before saving:**\n\n" + "\n".join(f"- {e}" for e in report.errors))

    ack_warnings = True
    if report.warnings:
        st.warning(
            "**Discrepancies detected (please verify against the sheet photo):**\n\n"
            + "\n".join(f"- {w}" for w in report.warnings)
        )
        ack_warnings = st.checkbox(
            "I checked the discrepancies above against the sheet and want to save anyway",
            value=False,
            key=f"ack_warn_{file_id}",
        )

    if report.passed and not report.errors:
        st.success("**Passed Checks:**\n\n" + "\n".join(f"- ✅ {p}" for p in report.passed))

    # 5. Zero-Duplicate Protection
    dup_check = check_duplicates(sheet_date=sheet_date, source_image=filename)
    replace_existing = False
    allow_save_dup = True

    if dup_check.has_duplicate:
        st.warning(f"🛡️ **Duplicate Protection:** {dup_check.message}")
        dup_action = st.radio(
            "How should this existing sheet be handled?",
            options=[
                "Do not save (prevent duplicate)",
                "Replace existing rows for this Sheet Date / Image (Recommended — zero duplicates)",
            ],
            index=0,
            key=f"dup_action_{file_id}",
        )
        if dup_action.startswith("Replace"):
            replace_existing = True
            allow_save_dup = True
        else:
            allow_save_dup = False

    # 6. Auto-Update Master Excel Button
    save_disabled = bool(report.errors) or (not ack_warnings) or (not allow_save_dup)
    button_label = (
        "🔄 Update & Replace in records.xlsx (Zero Duplicates)"
        if replace_existing
        else "💾 Save & Auto-Update records.xlsx"
    )

    if st.button(
        button_label,
        type="primary",
        width="stretch",
        disabled=save_disabled,
    ):
        try:
            result = save_sheet_records(
                sheet_date=sheet_date,
                source_image=filename,
                transactions_df=edited_tx_df,
                expenditure_df=edited_exp_df,
                include_stock_and_total=include_stock_total,
                replace_existing=replace_existing,
                review_flags=review_flags,
            )
            parts = [
                f"Saved Record **`{result.record_id}`** into **`{result.excel_path}`** "
                f"(1 `Daily_Records` summary row + **{result.transactions_saved}** `Transactions` row(s) + "
                f"**{result.expenditure_saved}** `Expenditure` row(s))."
            ]
            if result.replaced_rows > 0:
                parts.append(f"Replaced **{result.replaced_rows}** previous row(s) (zero duplicates).")
            if result.skipped_summary_rows > 0:
                parts.append(f"Skipped **{result.skipped_summary_rows}** Stock/Total summary row(s).")
            parts.append(f"CSV backups synced at `{result.saved_at}`.")
            st.session_state["last_save_banner"] = " ".join(parts)
            st.session_state.pop(state_key, None)
            st.session_state.pop(f"rotation_{file_id}", None)
            st.session_state["reset_zoom_on_rerun"] = True
            st.session_state["uploader_nonce"] = st.session_state.get("uploader_nonce", 0) + 1
            st.rerun()
        except ExcelLockedError as exc:
            st.error(f"🔒 {exc}")
        except StorageError as exc:
            st.error(f"Could not save records: {exc}")


def _render_live_database_tab() -> None:
    """Live Google-Sheets-style view of data/records.xlsx directly inside the app."""
    st.subheader(f"Live Master Excel: `{EXCEL_PATH.resolve()}`")
    st.caption(
        "Each uploaded sheet is saved as **1 Record** in `Daily_Records`, linked by `Record_ID` "
        "to its full `Transactions` and `Expenditure` rows."
    )

    daily_df, tx_df, exp_df = load_saved_tables()
    if daily_df.empty and tx_df.empty and exp_df.empty:
        st.info("No records saved yet. Upload and save a sheet in the first tab to populate `records.xlsx`.")
        return

    top1, top2 = st.columns([3, 1])
    with top1:
        st.markdown(f"### 1. Daily Records Summary — 1 Row Per Sheet ({len(daily_df)} record(s))")
    with top2:
        if os.name == "nt" and st.button("📂 Open in Excel", key="open_xl_db_tab", width="stretch"):
            _open_local_excel()

    st.dataframe(daily_df, width="stretch", hide_index=True)

    st.divider()
    st.markdown("### 2. Drill Down into Linked Details")

    record_ids = sorted(
        {str(r).strip() for r in daily_df["Record_ID"].dropna().tolist() if str(r).strip()},
        reverse=True,
    )
    f1, f2 = st.columns([1.4, 1.4])
    with f1:
        selected_rec = st.selectbox("Filter by Record ID (1 Sheet = 1 Record)", options=["All Records"] + record_ids)
    with f2:
        all_centers = sorted(
            {c for c in tx_df["Center"].dropna().astype(str).tolist() if c.strip()}
            | {c for c in exp_df["Center"].dropna().astype(str).tolist() if c.strip()}
        )
        selected_center = st.selectbox("Filter by Center", options=["All Centers"] + all_centers)

    tx_view = tx_df.copy()
    exp_view = exp_df.copy()
    if selected_rec != "All Records":
        tx_view = tx_view[tx_view["Record_ID"].astype(str) == selected_rec]
        exp_view = exp_view[exp_view["Record_ID"].astype(str) == selected_rec]
    if selected_center != "All Centers":
        tx_view = tx_view[tx_view["Center"].astype(str) == selected_center]
        exp_view = exp_view[exp_view["Center"].astype(str) == selected_center]

    st.markdown(f"#### Transactions ({len(tx_view)} row(s))")
    st.dataframe(tx_view, width="stretch", hide_index=True)

    st.markdown(f"#### Expenditure ({len(exp_view)} row(s))")
    st.dataframe(exp_view, width="stretch", hide_index=True)

    st.divider()
    with st.expander("🗑️ Delete a Record or Clean Database"):
        d1, d2 = st.columns(2, gap="large")

        with d1:
            st.markdown("**Delete One Record (removes from all 3 tabs + backups)**")
            if record_ids:
                del_rec_id = st.selectbox(
                    "Select Record ID to delete",
                    options=record_ids,
                    key="delete_rec_select",
                )
                confirm_del = st.checkbox(
                    f"Confirm permanent deletion of `{del_rec_id}`",
                    value=False,
                    key="confirm_del_one",
                )
                if st.button(
                    "🗑️ Delete Selected Record",
                    disabled=not confirm_del,
                    width="stretch",
                ):
                    try:
                        removed = delete_record(del_rec_id)
                        st.toast(f"Deleted {del_rec_id} ({removed} row(s) removed across all tabs).")
                        st.rerun()
                    except ExcelLockedError as exc:
                        st.error(f"🔒 {exc}")
                    except StorageError as exc:
                        st.error(str(exc))
            else:
                st.caption("No records available to delete.")

        with d2:
            st.markdown("**Clean / Reset Entire Database**")
            st.caption("Deletes all saved records from `records.xlsx` and CSV backups for a fresh start.")
            confirm_clear = st.checkbox(
                "I understand this will erase all saved records",
                value=False,
                key="confirm_clear_all",
            )
            if st.button(
                "🧹 Clear All Records",
                disabled=not confirm_clear,
                width="stretch",
            ):
                try:
                    clear_all_records()
                    st.toast("Database cleared cleanly.")
                    st.rerun()
                except ExcelLockedError as exc:
                    st.error(f"🔒 {exc}")
                except StorageError as exc:
                    st.error(str(exc))


def _render_upload_tab() -> None:
    if "uploader_nonce" not in st.session_state:
        st.session_state["uploader_nonce"] = 0

    if st.session_state.pop("reset_zoom_on_rerun", False):
        st.session_state["zoom_image_toggle"] = False

    last_banner = st.session_state.pop("last_save_banner", None)
    if last_banner:
        st.success(f"✅ {last_banner} Ready to upload the next sheet!")
        st.balloons()

    uploaded_file = st.file_uploader(
        "Upload daily sheet image (JPG, PNG, WEBP)",
        type=["jpg", "jpeg", "png", "webp"],
        key=f"sheet_uploader_{st.session_state['uploader_nonce']}",
        help="Take a clear top-down photo of the printed sheet.",
    )

    if uploaded_file is None:
        st.info("👆 Upload a daily logbook sheet image to get started.")
        recent_df = get_recent_sheets(limit=10)
        if not recent_df.empty:
            st.subheader("Recently Saved Sheets")
            st.dataframe(recent_df, width="stretch", hide_index=True)
        return

    file_bytes = uploaded_file.getvalue()
    file_id = _file_digest(file_bytes)
    state_key = f"extracted_{file_id}"

    act1, act2 = st.columns([1.2, 2.8])
    with act1:
        extract_label = (
            "🔄 Re-extract Data from Sheet" if state_key in st.session_state else "✨ Extract Data from Sheet"
        )
        run_extract = st.button(extract_label, type="primary", width="stretch")
    with act2:
        st.caption(f"Loaded file: **{uploaded_file.name}** ({len(file_bytes) / 1024:.1f} KB)")

    if run_extract:
        rot_angle = st.session_state.get(f"rotation_{file_id}", 0)
        with st.spinner("Reading sheet with Gemini Vision... (usually takes 5–10 seconds)"):
            try:
                pil_img = load_pil_image(file_bytes)
                if rot_angle:
                    pil_img = pil_img.rotate(rot_angle, expand=True)
                extracted = extract_sheet(pil_img)
                st.session_state[state_key] = {
                    "sheet_date": extracted.Sheet_Date,
                    "transactions_df": transactions_to_df(extracted.Transactions),
                    "expenditure_df": expenditure_to_df(extracted.Expenditure),
                    "review_flags": extracted.Review_Flags,
                }
                st.success("Extraction complete! Review the tables and discrepancy checks below.")
            except MissingAPIKeyError as exc:
                st.error(f"🔑 {exc}")
            except QuotaExceededError as exc:
                st.warning(f"⏳ {exc}")
            except ImageLoadError as exc:
                st.error(f"🖼️ {exc}")
            except ExtractionError as exc:
                st.error(f"⚠️ {exc}")

    st.divider()

    zoom_on = st.session_state.get("zoom_image_toggle", False)
    if zoom_on:
        _render_image_panel(file_bytes, file_id)
        st.divider()
        _render_editor_panel(file_id, uploaded_file.name)
    else:
        left_col, right_col = st.columns([1, 1.35], gap="large")
        with left_col:
            _render_image_panel(file_bytes, file_id)
        with right_col:
            _render_editor_panel(file_id, uploaded_file.name)


def main() -> None:
    _render_sidebar()

    st.title("📋 Daily Logbook Sheet Digitizer")
    st.caption(
        "Automatically updates `data/records.xlsx` in place with built-in math cross-checks "
        "and zero-duplicate protection."
    )

    tab_upload, tab_db = st.tabs(["📄 Upload & Extract Sheet", "📊 Live Excel Database"])
    with tab_upload:
        _render_upload_tab()
    with tab_db:
        _render_live_database_tab()


if __name__ == "__main__":
    main()
