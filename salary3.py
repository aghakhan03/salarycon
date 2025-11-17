# salary_confirmation_app.py
"""
Streamlit GUI for Salary Confirmation PDF extraction (Editable + Auto-save + Highlight)
- Editable columns: ChequeNo, Amount, Realization (inline via st.data_editor)
- Auto-save: edits are immediately applied to the in-memory dataframe
- Highlights rows with NeedsReview == True in yellow in the preview
- Annexure-11 support + tolerant cheque extraction + duplicate & series validation

Run:
  pip install streamlit pandas pdfplumber pytesseract pdf2image openpyxl python-dateutil
Start:
  streamlit run salary_confirmation_app.py
"""

import streamlit as st
import tempfile
from pathlib import Path
import re
import pandas as pd
import pdfplumber
import pytesseract
from pdf2image import convert_from_path
from datetime import datetime
from dateutil.relativedelta import relativedelta
import io
import shutil
import os

st.set_page_config(page_title="Salary Confirmation Extractor (Editable)", layout="wide")

# ---------------- Poppler detection helper ----------------
def get_poppler_path():
    if shutil.which("pdftoppm"):
        return None
    common = [
        r"C:\poppler\bin",
        r"C:\Program Files\poppler\bin",
        r"C:\Program Files (x86)\poppler\bin",
    ]
    for p in common:
        if os.path.exists(p):
            return p
    return None

# ---------------- PDF -> text (pdfplumber then OCR fallback) ----------------
def ocr_pdf_to_text(path: Path, dpi=300):
    poppler_path = get_poppler_path()
    try:
        if poppler_path:
            images = convert_from_path(str(path), dpi=dpi, poppler_path=poppler_path)
        else:
            images = convert_from_path(str(path), dpi=dpi)
    except Exception as e:
        st.warning(f"pdf2image failed for {path.name}: {e}")
        return ""
    texts = []
    for img in images:
        page_text = pytesseract.image_to_string(img)
        texts.append(page_text)
    return "\n".join(texts)

def extract_text_from_pdf(path: Path):
    text = ""
    try:
        with pdfplumber.open(str(path)) as pdf:
            pages_text = [p.extract_text() or "" for p in pdf.pages]
            text = "\n".join(pages_text).strip()
    except Exception:
        text = ""
    if not text or len(text) < 80:
        text = ocr_pdf_to_text(path)
    return text

# ---------------- Patterns tuned for your form ----------------
RE_BANK = re.compile(r"Bank[:\s]*\n?\s*([A-Za-z0-9 &.,\-/()]+)", re.IGNORECASE)
RE_BRANCH = re.compile(r"Branch[:\s]*\n?\s*([A-Za-z0-9 &.,\-/()]+)", re.IGNORECASE)
RE_TITLE = re.compile(r"(?:Title of Account|Title\s+of\s+Employee['’]?s Bank Account|Title)[:\s]*\n?\s*([A-Za-z .,'\-&()]{3,120})", re.IGNORECASE)
RE_ACCOUNT = re.compile(r"Account\s*(?:No\.?|Number)[:\s]*\n?\s*([0-9\-\s]{6,40})", re.IGNORECASE)

RE_CHEQUE_TOLERANT = re.compile(r"([0-9][0-9\.\- \u00A0]{4,24}[0-9])")  # flexible window
RE_CHEQUE_CLEAN = re.compile(r"\b([0-9]{6,12})\b")
RE_DATED = re.compile(r"Dated[:\s]*([0-3]?\d[\/\-][01]?\d[\/\-]\d{2,4})", re.IGNORECASE)
RE_DATE = re.compile(r"\b([0-3]?\d[\/\-][01]?\d[\/\-]\d{2,4})\b")
RE_AMOUNT = re.compile(r"Rs\.?\s*([0-9,]+)", re.IGNORECASE)
RE_LONG_DIGITS = re.compile(r"\b([0-9]{4,20})\b")

# ---------------- Annexure-11 parsing helpers ----------------
def parse_annexure_text(text: str):
    res = {"Account": None, "DetectedNumbers": [], "CandidateSeries": []}
    nums = RE_LONG_DIGITS.findall(text)
    res["DetectedNumbers"] = nums
    for n in nums:
        if len(n) >= 9:
            res["Account"] = n
            break
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    for ln in lines:
        if re.search(r"series|series no|cheque book|check book|book series|cheque series", ln, re.IGNORECASE):
            cand = RE_LONG_DIGITS.findall(ln)
            for c in cand:
                if c not in res["CandidateSeries"]:
                    res["CandidateSeries"].append(c)
    if not res["CandidateSeries"]:
        prefixes = set()
        for n in nums:
            if len(n) >= 6:
                prefixes.add(n[:4])
        res["CandidateSeries"] = sorted(prefixes)
    return res

# ---------------- extraction of header + rows ----------------
def find_fields_and_rows(text: str):
    header = {"Bank": None, "Branch": None, "Title": None, "Account": None}
    m = RE_BANK.search(text)
    if m:
        header["Bank"] = m.group(1).strip()
    m = RE_BRANCH.search(text)
    if m:
        header["Branch"] = m.group(1).strip()
    m = RE_TITLE.search(text)
    if m:
        header["Title"] = m.group(1).strip()
    m = RE_ACCOUNT.search(text)
    if m:
        header["Account"] = re.sub(r"[^0-9]", "", m.group(1))

    rows = []
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    joined = "\n".join(lines)

    found_positions = []
    for m in RE_CHEQUE_CLEAN.finditer(joined):
        found_positions.append((m.start(), m.end(), m.group(1)))
    for m in RE_CHEQUE_TOLERANT.finditer(joined):
        s, e = m.start(), m.end()
        overlap = False
        for a, b, _ in found_positions:
            if not (e < a or s > b):
                overlap = True
                break
        if not overlap:
            found_positions.append((s, e, m.group(1)))
    found_positions.sort(key=lambda x: x[0])

    for s, e, raw in found_positions:
        ctx_start = max(0, s - 120)
        ctx_end = min(len(joined), e + 250)
        ctx = joined[ctx_start:ctx_end]

        cheque_clean = re.sub(r"[^0-9]", "", raw)
        low_confidence = False
        if len(cheque_clean) < 5:
            alt = RE_LONG_DIGITS.findall(ctx)
            if alt:
                alt_sorted = sorted(alt, key=lambda x: -len(x))
                cheque_clean = alt_sorted[0]
            else:
                low_confidence = True

        dated_m = RE_DATED.search(ctx)
        dated = dated_m.group(1) if dated_m else None

        dates = RE_DATE.findall(ctx)
        realization = None
        if dates:
            if dated and len(dates) >= 2:
                for d in reversed(dates):
                    if d != dated:
                        realization = d
                        break
                if not realization:
                    realization = dates[-1]
            else:
                realization = dates[-1]

        amt_m = RE_AMOUNT.search(ctx)
        amount = amt_m.group(1) if amt_m else None
        if amount:
            amount = amount.replace(",", "")

        rows.append({
            "ChequeRaw": raw,
            "ChequeNo": cheque_clean,
            "LowConfidence": low_confidence,
            "Dated": dated,
            "Amount": amount,
            "Realization": realization,
            "Context": ctx[:400]
        })

    seen = {}
    ordered_keys = []
    for r in rows:
        cn = r["ChequeNo"] or r["ChequeRaw"]
        if cn in seen:
            existing = seen[cn]
            if len(r.get("ChequeNo", "")) > len(existing.get("ChequeNo", "")):
                seen[cn] = r
        else:
            seen[cn] = r
            ordered_keys.append(cn)
    uniq_rows = [seen[k] for k in ordered_keys]
    return header, uniq_rows

# ---------------- build dataframe & flags ----------------
def norm_date_to_dt(d, assume_year=None):
    if not d or (not isinstance(d, str)):
        return None
    d = d.replace("/", "-")
    parts = d.split("-")
    if len(parts) == 3:
        dd, mm, yy = parts
        if len(yy) == 2:
            yy = "20" + yy
        try:
            return datetime(int(yy), int(mm), int(dd))
        except Exception:
            return None
    return None

def build_dataframe(header, rows, assume_year=None):
    out = []
    year = int(assume_year) if assume_year else datetime.now().year
    for r in rows:
        dated_dt = norm_date_to_dt(r.get("Dated"), assume_year)
        real_dt = norm_date_to_dt(r.get("Realization"), assume_year)
        out.append({
            "Bank": header.get("Bank"),
            "Branch": header.get("Branch"),
            "Employee": header.get("Title"),
            "Account": header.get("Account"),
            "ChequeNo": r.get("ChequeNo"),
            "ChequeRaw": r.get("ChequeRaw"),
            "LowConfidence": r.get("LowConfidence"),
            "Amount": r.get("Amount"),
            "Dated": dated_dt,
            "Realization": real_dt,
            "ContextPreview": r.get("Context")
        })
    return pd.DataFrame(out)

def flag_duplicates_and_series(df: pd.DataFrame, months_back=12, annexure_series=None, annexure_account=None):
    if df.empty:
        return df
    df = df.copy()
    df["CheckNo_clean"] = df["ChequeNo"].astype(str).str.replace(r"[^0-9]", "", regex=True)
    df["DupAcrossAll"] = df.duplicated(subset=["CheckNo_clean"], keep=False)
    df["DateUse"] = df["Realization"].fillna(df["Dated"])
    df["DateUse"] = pd.to_datetime(df["DateUse"], errors="coerce")
    cutoff = pd.Timestamp(datetime.now() - relativedelta(months=months_back))
    df["InLast12Months"] = df["DateUse"] >= cutoff
    df["DupPerEmployee_Last12m"] = False
    recent = df[df["InLast12Months"]].copy()
    if not recent.empty:
        dup_mask = recent.duplicated(subset=["Employee", "CheckNo_clean"], keep=False)
        df.loc[recent.index, "DupPerEmployee_Last12m"] = dup_mask.values
    df["SeriesMatch"] = True
    if annexure_series:
        series_list = [s.strip() for s in annexure_series.split(",") if s.strip()]
        def check_series(n):
            if not n or n == "":
                return False
            for s in series_list:
                if n.startswith(s):
                    return True
            return False
        df["SeriesMatch"] = df["CheckNo_clean"].apply(check_series)
    df["AccountMatch"] = True
    if annexure_account:
        acct_clean = re.sub(r"[^0-9]", "", str(annexure_account))
        df["AccountMatch"] = df["Account"].fillna("").apply(lambda x: (not x) or (re.sub(r"[^0-9]", "", str(x)) == acct_clean))
    df["NeedsReview"] = (~df["SeriesMatch"]) | df["DupAcrossAll"] | df["DupPerEmployee_Last12m"] | df["LowConfidence"]
    return df

# ---------------- Streamlit UI ----------------
st.title("Salary Confirmation - Extractor (Editable + Auto-save)")

st.markdown("Upload Annexure-11 (optional) then employee salary confirmation PDFs. Edit ChequeNo / Amount / Realization inline, edits auto-save in memory, and then export Excel.")

annexure_files = st.file_uploader("Upload Annexure-11 PDFs (optional)", type=["pdf"], accept_multiple_files=True)
uploaded = st.file_uploader("Upload employee salary-confirmation PDFs", type=["pdf"], accept_multiple_files=True)

col1, col2 = st.columns(2)
with col1:
    assume_year = st.number_input("Assume year for dates missing year", value=datetime.now().year, step=1)
with col2:
    months_back = st.number_input("Months back for duplicate check", value=12, step=1)

# Process Annexure files
annexure_info = {"Account": None, "CandidateSeries": []}
if annexure_files:
    annex_texts = []
    for f in annexure_files:
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
        tmp.write(f.read())
        tmp.close()
        p = Path(tmp.name)
        t = extract_text_from_pdf(p)
        annex_texts.append(t)
        try:
            os.remove(p)
        except Exception:
            pass
    full_annex = "\n".join(annex_texts)
    parsed = parse_annexure_text(full_annex)
    annexure_info["Account"] = parsed.get("Account")
    annexure_info["CandidateSeries"] = parsed.get("CandidateSeries", [])

st.markdown("### Annexure-11 auto-detected (you can edit)")
annex_account_input = st.text_input("Annexure Account (detected):", value=annexure_info.get("Account") or "")
cand_series = ", ".join(annexure_info.get("CandidateSeries", []))
annex_series_input = st.text_input("Annexure Series prefixes (comma separated) - e.g. 1988,1989:", value=cand_series)

process_btn = st.button("Process uploaded PDFs")
# store dataframe in session state so edits persist across interactions
if "df_flagged" not in st.session_state:
    st.session_state["df_flagged"] = None

if process_btn:
    if not uploaded:
        st.error("Please upload one or more employee PDF files.")
    else:
        all_rows = []
        for f in uploaded:
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
            tmp.write(f.read())
            tmp.close()
            p = Path(tmp.name)
            st.info(f"Processing {f.name} ...")
            text = extract_text_from_pdf(p)
            if not text or text.strip() == "":
                st.warning(f"No (or insufficient) text found for {f.name}. OCR may have failed.")
                try:
                    os.remove(p)
                except Exception:
                    pass
                continue
            header, rows = find_fields_and_rows(text)
            df_file = build_dataframe(header, rows, assume_year)
            if not df_file.empty:
                df_file["SourceFile"] = f.name
            all_rows.append(df_file)
            try:
                os.remove(p)
            except Exception:
                pass

        if not all_rows:
            st.warning("No rows extracted from any file.")
            st.session_state["df_flagged"] = None
        else:
            df_all = pd.concat(all_rows, ignore_index=True).fillna("")
            df_flagged = flag_duplicates_and_series(df_all, months_back=months_back,
                                                    annexure_series=annex_series_input,
                                                    annexure_account=annex_account_input)
            st.session_state["df_flagged"] = df_flagged

# If we have a dataframe in session state, show editable editor and highlighted preview
if st.session_state.get("df_flagged") is not None:
    df_flagged = st.session_state["df_flagged"]

    st.subheader("Editable Extracted Table")

    editable = st.data_editor(
        df_flagged,
        num_rows="dynamic",
        disabled=["SourceFile", "Employee", "Bank", "Account"],
        use_container_width=True,
    )

    # Format realization date column safely
    from pandas._libs.tslibs.nattype import NaTType
    editable["Realization"] = editable["Realization"].apply(
        lambda d: (
            d.strftime("%d-%m-%Y")
            if isinstance(d, (pd.Timestamp, datetime))
            and not isinstance(d, NaTType)
            else (str(d) if pd.notna(d) and str(d).strip().lower() not in ["nat", "none", "nan"] else "")
        )
    )

    # auto-save back to session
    st.session_state["df_flagged"] = editable




    edited = st.data_editor(editable, num_rows="dynamic", use_container_width=True)

    # Auto-save: write edits back into df_flagged
    df_flagged.loc[edited.index, "ChequeNo"] = edited["ChequeNo"].astype(str)
    # Amount: clean commas/spaces
    df_flagged.loc[edited.index, "Amount"] = edited["Amount"].astype(str).str.replace(",", "").str.strip()
    # Realization: parse back to datetime where possible
    def parse_edit_date(s):
        if s is None or str(s).strip() == "":
            return pd.NaT
        s = str(s).strip().replace("/", "-")
        parts = s.split("-")
        try:
            if len(parts) == 3:
                dd, mm, yy = parts
                if len(yy) == 2:
                    yy = "20" + yy
                return pd.to_datetime(f"{yy}-{mm}-{dd}", errors="coerce")
            else:
                return pd.to_datetime(s, dayfirst=True, errors="coerce")
        except Exception:
            return pd.NaT

    df_flagged.loc[edited.index, "Realization"] = edited["Realization"].apply(parse_edit_date)

    # re-run flags based on edited data (duplicates/series/account checks may change)
    df_flagged = flag_duplicates_and_series(df_flagged, months_back=months_back,
                                           annexure_series=annex_series_input,
                                           annexure_account=annex_account_input)

    # push back to session state (auto-save)
    st.session_state["df_flagged"] = df_flagged

    # Highlighted preview (yellow background) for NeedsReview == True
    st.markdown("### Highlighted preview (yellow = NeedsReview)")
    def highlight_row(row):
        if row["NeedsReview"]:
            return ["background-color: #fff3b0"] * len(row)
        else:
            return [""] * len(row)

    styled = df_flagged.drop(columns=["ContextPreview"], errors="ignore").style.apply(highlight_row, axis=1)
    st.dataframe(styled, use_container_width=True)

    # Download the edited & flagged dataset
    towrite = io.BytesIO()
    with pd.ExcelWriter(towrite, engine="openpyxl") as writer:
        df_flagged.to_excel(writer, sheet_name="AllRows", index=False)
        summary = {
            "FilesProcessed": df_flagged["SourceFile"].nunique() if "SourceFile" in df_flagged.columns else 0,
            "RowsExtracted": len(df_flagged),
            "DuplicatesAcrossAll": int(df_flagged["DupAcrossAll"].sum()) if "DupAcrossAll" in df_flagged.columns else 0,
            "RowsNeedsReview": int(df_flagged["NeedsReview"].sum()) if "NeedsReview" in df_flagged.columns else 0,
        }
        pd.DataFrame(list(summary.items()), columns=["Metric", "Value"]).to_excel(writer, sheet_name="Summary", index=False)
    towrite.seek(0)
    st.download_button("Export corrected Excel (auto-saved edits included)", towrite,
                       file_name="salary_confirmation_report_edited.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

else:
    st.info("No extracted data yet — upload PDFs and click 'Process uploaded PDFs'.")

st.markdown("---")
st.write("Notes:")
st.write("- Edit ChequeNo / Amount / Realization directly in the editable grid. Changes auto-save to the internal dataset and will be included in the exported Excel.")
st.write("- Rows flagged NeedsReview are shown with a yellow background in the preview.")
st.write("- If a cheque number still looks wrong (e.g., '-'), correct it in the grid and re-check the preview.")
st.write("- For best results with handwriting, use 300-400 DPI, straight scans, and consistent lighting.")
