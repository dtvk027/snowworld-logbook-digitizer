# Daily Logbook Sheet Digitizer

A local Python + Streamlit web app that reads daily paper logbook sheet photos using Google Gemini Vision (free tier) and appends structured records into a two-tab Excel database (`data/records.xlsx`) with automatic CSV backups.

## Features
- **Zero-cost AI extraction:** Uses the official `google-genai` SDK with `gemini-3.5-flash-lite` (configurable via `GEMINI_MODEL` in `.env`, e.g., `gemini-4-hydrogen`) and Structured Outputs.
- **Exact two-table support:**
  - **Transactions** tab (`BOOKING` & `ACTUAL`), carrying forward `S.No`, `Center`, and `Agent/Farmer Name` on multi-line `Sub_Line` entries, preserving `Cancel` rows and expressions (`305+22`, `60/80`), and separating `Stock` / `Total` summary rows.
  - **Expenditure** tab, ignoring orphan per-kg sub-footer rate rows while preserving alphanumeric codes (`40can`, `SW-02(Balu)`).
- **Handwriting & review alerts:** Highlights handwritten corrections (e.g., `435` written above printed `440`) and uncertain cells before saving.
- **Operator-safe storage:**
  - Detects if `data/records.xlsx` is currently open in Microsoft Excel and asks the operator to close it before saving.
  - Warns on duplicate `Sheet_Date` or `Source_Image` saves.
  - Mirrors every save to `data/records_transactions_backup.csv` and `data/records_expenditure_backup.csv`.

---

## Step 1: Get a Free Gemini API Key (Google AI Studio)
1. Go to [Google AI Studio API Keys](https://aistudio.google.com/apikey).
2. Sign in with any Google account.
3. Click **Create API key** and copy the key (starts with `AIza...`).
4. This works on Google AI Studio's free tier (₹0 cost).

---

## Step 2: Setup on Windows

Open **Command Prompt** or **PowerShell** inside this folder (`d:\snowworldmarine`) and run:

```powershell
# 1. Create a virtual environment
python -m venv .venv

# 2. Activate it
.venv\Scripts\activate

# 3. Install required packages
pip install -r requirements.txt

# 4. Create your .env file from the template
copy .env.example .env
```

Now open `.env` in Notepad, replace `your_key_here` with your Google AI Studio API key, and save:

```env
GEMINI_API_KEY=AIzaSy...your_actual_key...
GEMINI_MODEL=gemini-3.5-flash-lite
```

### One-Click Launch (Windows)
Double-click **`run_app.bat`**! Your browser will automatically open the app at `http://localhost:8501`.

---

## Step 3: Setup on Mac / Linux

Open **Terminal** inside this folder and run:

```bash
# 1. Create and activate a virtual environment
python3 -m venv .venv
source .venv/bin/activate

# 2. Install required packages
pip install -r requirements.txt

# 3. Create your .env file
cp .env.example .env
```

Edit `.env` to paste your `GEMINI_API_KEY`, then launch:

```bash
streamlit run app.py
```

---

## Daily Operator Workflow
1. Double-click **`run_app.bat`** (or run `streamlit run app.py`).
2. Upload a clear photo of the daily sheet (JPG / PNG / WEBP).
3. Click **Extract Data from Sheet**.
4. Review any yellow **Review Flags** (handwritten corrections or blurry numbers). Toggle **Zoom / Full-width image** if you need a closer look.
5. Edit any cell directly in the **Transactions** or **Expenditure** table if needed.
   - Leave **Include Stock & Total rows when saving** unchecked for clean Excel totals/analytics.
6. Close `data/records.xlsx` if it is open in Excel, then click **Save Sheet to Excel**.
7. Use **Download current records.xlsx** anytime to share or inspect the database.

---

## Project Structure
```text
├── app.py                  # Streamlit UI
├── extractor.py            # Gemini Vision structured extraction
├── schema.py               # Pydantic schemas & canonical Excel columns
├── storage.py              # openpyxl writer, CSV backups, lock & duplicate checks
├── requirements.txt        # Python dependencies
├── .env.example            # Environment variable template
├── run_app.bat             # One-click Windows launcher
├── sample_sheets/          # Sample daily sheet photos
└── data/                   # Auto-created on first save
    ├── records.xlsx
    ├── records_transactions_backup.csv
    └── records_expenditure_backup.csv
```
