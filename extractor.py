"""Gemini Vision structured extraction for daily paper logbook sheets."""

from __future__ import annotations

import io
import os
from pathlib import Path
from typing import BinaryIO

from dotenv import load_dotenv
from google import genai
from google.genai import errors as genai_errors
from google.genai import types
from PIL import Image, ImageOps, UnidentifiedImageError

from schema import SheetExtraction, TransactionRow

DEFAULT_MODEL = "gemini-3.5-flash-lite"


class ExtractionError(Exception):
    """Base exception for sheet extraction failures."""


class MissingAPIKeyError(ExtractionError):
    """Raised when GEMINI_API_KEY is missing or still set to the placeholder."""


class QuotaExceededError(ExtractionError):
    """Raised when Gemini API returns HTTP 429 / rate-limit / quota exhaustion."""


class ImageLoadError(ExtractionError):
    """Raised when the uploaded image cannot be opened or decoded."""


EXTRACTION_PROMPT = """You are an expert data-entry assistant digitizing daily seafood/aquaculture logbook sheets.
Extract ALL data from this sheet image into the exact JSON schema provided.

Follow these strict rules:

1. SHEET DATE:
   - Read the date printed at the top-center of the page (e.g. "19-11-2026" or "14-10-2026").
   - Preserve the exact DD-MM-YYYY format shown on the sheet.

2. TOP TABLE — BOOKING & ACTUAL (Transactions):
   - Columns from left to right:
     * S.No, Center, Agent/Farmer Name, Grader Name
     * BOOKING -> Purchase: Count, W, Rate
     * BOOKING -> Sale: Company, W, Rate
     * Remarks (middle column)
     * ACTUAL -> Purchase: Count, Weighment, Rate
     * ACTUAL -> Sale: Company, Count, Weighment, Rate
   - MULTI-LINE SUB-ROWS:
     * A single S.No entry often spans 2 or 3 horizontal lines where S.No, Center, and Agent/Farmer Name are only printed on the first line (for example, S.No 1 having lines for "68 / 3840 / 302", "Soft / 26 / 151", and "68 / 2051.4 / 302").
     * Emit EACH populated line as its own item in `Transactions`.
     * Mark the first line of an S.No block as `Row_Type = "Normal"`.
     * Mark every continuation line under that same S.No as `Row_Type = "Sub_Line"`, and CARRY FORWARD `S_No`, `Center`, and `Agent_Farmer_Name` from the parent Normal row.
     * Ignore completely blank spacer rows.
   - SPECIAL SUMMARY ROWS:
     * Rows labeled "stock" or "Total" / "total" near the bottom of the top table MUST be extracted with `Row_Type = "Stock"` or `Row_Type = "Total"`, with `S_No = ""`, `Agent_Farmer_Name = "stock"` or `"Total"`, and their weighment totals placed in `Actual_Purchase_Weighment` and/or `Actual_Sale_Weighment`.
   - CANCELLED ROWS:
     * If an entry says "Cancel" in Grader Name or Company columns, preserve `"Cancel"` verbatim.
   - HANDWRITTEN CORRECTIONS, CHECKMARKS & EXPRESSIONS:
     * Ignore simple green/blue/pencil tick marks (checkmarks) next to numbers.
     * If a handwritten number is written above/over a printed or circled number (e.g. handwritten "435" above circled "440"), extract the HANDWRITTEN correction ("435") as the primary cell value AND add a clear note to `Review_Flags` (e.g., "S.No 2 Actual Purchase Rate: handwritten 435 written over printed 440").
     * Preserve raw expressions and alphanumeric codes verbatim without evaluating or reformatting them (e.g. "305+22", "60/80", "Soft", "SW-02(Balu)", "40can").
     * If any cell is blurry, partially cut off, or ambiguous, give your best reading and add a warning to `Review_Flags`.

3. BOTTOM TABLE — EXPENDITURE:
   - Columns in exact order:
     S.No, Center, General expenses\\Samples, Amount (Gen Exp), Ice Company, Ice, Amount (Ice),
     Vehicle No (Local), Transport (Local), Vehicle No (Non-Local), Transport Hire (Non Local),
     Packing Boys, Packing Charges, Total exp, Total Pur Weighment, Avg Per kgs, Company Name.
   - Extract every numbered S.No row (even if only S.No, Center, and Company Name are filled).
   - ORPHAN SUB-FOOTER RATE LINES:
     * Some sheets have a small unnumbered sub-footer line directly below an expenditure row showing per-kg breakdowns (e.g. 1.49, 15.21, 0.76, 17.46).
     * Do NOT emit that orphan sub-footer rate line as an Expenditure row; instead, optionally mention it in `Review_Flags` (e.g. "Ignored expenditure sub-footer rate breakdown row: 1.49 / 15.21 / 0.76 / 17.46").

4. ACCURACY CHECK:
   - Do not invent numbers. Leave empty cells as empty strings `""`.
   - Keep hyphens `"-"` if explicitly printed in a cell, or `""` if the cell is blank.
   - Double-check decimal points and commas in weighments and rates.
"""


def get_api_config(
    api_key: str | None = None,
    model_name: str | None = None,
) -> tuple[str, str]:
    """Load and validate Gemini API key and model name from environment."""
    load_dotenv(override=False)
    resolved_key = (api_key or os.getenv("GEMINI_API_KEY") or "").strip()
    resolved_model = (model_name or os.getenv("GEMINI_MODEL") or DEFAULT_MODEL).strip()

    if not resolved_key or resolved_key.lower() in {"your_key_here", "your_api_key_here"}:
        raise MissingAPIKeyError(
            "GEMINI_API_KEY is not configured. Please copy `.env.example` to `.env` and "
            "paste your free Google AI Studio API key."
        )
    return resolved_key, resolved_model


def load_pil_image(image_source: str | Path | bytes | BinaryIO | Image.Image) -> Image.Image:
    """Safely open an image from path, bytes, file-like object, or PIL Image."""
    try:
        if isinstance(image_source, Image.Image):
            img = image_source.copy()
        elif isinstance(image_source, (str, Path)):
            with Image.open(image_source) as opened:
                img = ImageOps.exif_transpose(opened).copy()
        elif isinstance(image_source, bytes):
            with Image.open(io.BytesIO(image_source)) as opened:
                img = ImageOps.exif_transpose(opened).copy()
        else:
            image_source.seek(0)
            with Image.open(image_source) as opened:
                img = ImageOps.exif_transpose(opened).copy()

        if img.mode not in ("RGB", "L"):
            img = img.convert("RGB")
        return img
    except (UnidentifiedImageError, OSError, ValueError) as exc:
        raise ImageLoadError(
            "Could not read the uploaded image. Please upload a valid JPG, PNG, or WEBP photo."
        ) from exc


def _post_process_extraction(extraction: SheetExtraction) -> SheetExtraction:
    """Ensure carry-forward rules and row classifications are strictly consistent."""
    last_s_no = ""
    last_center = ""
    last_agent = ""

    cleaned_tx: list[TransactionRow] = []
    for row in extraction.Transactions:
        label_lower = row.Agent_Farmer_Name.strip().lower()
        if label_lower == "stock" and not row.S_No.strip():
            row.Row_Type = "Stock"
            row.S_No = ""
        elif label_lower == "total" and not row.S_No.strip():
            row.Row_Type = "Total"
            row.S_No = ""
        elif row.Row_Type == "Normal":
            if row.S_No.strip():
                last_s_no = row.S_No.strip()
            if row.Center.strip():
                last_center = row.Center.strip()
            if row.Agent_Farmer_Name.strip():
                last_agent = row.Agent_Farmer_Name.strip()
        elif row.Row_Type == "Sub_Line":
            if not row.S_No.strip():
                row.S_No = last_s_no
            if not row.Center.strip():
                row.Center = last_center
            if not row.Agent_Farmer_Name.strip():
                row.Agent_Farmer_Name = last_agent

        cleaned_tx.append(row)

    extraction.Transactions = cleaned_tx
    # Deduplicate and strip review flags
    seen: set[str] = set()
    unique_flags: list[str] = []
    for flag in extraction.Review_Flags:
        text = flag.strip()
        if text and text not in seen:
            seen.add(text)
            unique_flags.append(text)
    extraction.Review_Flags = unique_flags
    return extraction


def extract_sheet(
    image_source: str | Path | bytes | BinaryIO | Image.Image,
    api_key: str | None = None,
    model_name: str | None = None,
) -> SheetExtraction:
    """Extract structured Transactions and Expenditure records from a daily sheet image."""
    resolved_key, resolved_model = get_api_config(api_key=api_key, model_name=model_name)
    image = load_pil_image(image_source)

    client = genai.Client(api_key=resolved_key)

    try:
        response = client.models.generate_content(
            model=resolved_model,
            contents=[EXTRACTION_PROMPT, image],
            config=types.GenerateContentConfig(
                response_mime_type="application/json",
                response_schema=SheetExtraction,
                temperature=0.1,
            ),
        )
    except genai_errors.APIError as exc:
        status_code = getattr(exc, "code", None)
        message = str(exc)
        if status_code == 429 or "429" in message or "RESOURCE_EXHAUSTED" in message.upper():
            raise QuotaExceededError(
                "Gemini free-tier rate limit reached (HTTP 429). Please wait 30–60 seconds "
                "and click 'Extract Data' again."
            ) from exc
        if status_code in (401, 403) or "API_KEY_INVALID" in message.upper():
            raise MissingAPIKeyError(
                "Your GEMINI_API_KEY was rejected by Google AI Studio. Please check `.env` "
                "and make sure the key is active."
            ) from exc
        raise ExtractionError(f"Gemini API error ({status_code or 'unknown'}): {message}") from exc
    except Exception as exc:
        msg = str(exc)
        if "429" in msg or "RESOURCE_EXHAUSTED" in msg.upper():
            raise QuotaExceededError(
                "Gemini free-tier rate limit reached (HTTP 429). Please wait 30–60 seconds and retry."
            ) from exc
        raise ExtractionError(f"Unexpected error during extraction: {msg}") from exc

    parsed = getattr(response, "parsed", None)
    if isinstance(parsed, SheetExtraction):
        result = parsed
    elif isinstance(parsed, dict):
        result = SheetExtraction.model_validate(parsed)
    else:
        raw_text = (getattr(response, "text", None) or "").strip()
        if not raw_text:
            raise ExtractionError(
                "Gemini returned an empty response. Please try uploading a clearer photo of the sheet."
            )
        try:
            result = SheetExtraction.model_validate_json(raw_text)
        except Exception as exc:
            raise ExtractionError(
                f"Could not parse structured data from Gemini response: {exc}"
            ) from exc

    return _post_process_extraction(result)
