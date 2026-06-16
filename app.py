import re
from io import BytesIO

import pandas as pd
import streamlit as st

# =========================================================
# PAGE CONFIG
# =========================================================

st.set_page_config(
    page_title="Excel Maker / Cropper",
    page_icon="📘",
    layout="wide"
)

# =========================================================
# STYLING
# =========================================================

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;500;600;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Poppins', sans-serif;
    }

    .stApp {
        background: linear-gradient(to bottom right, #F3FAFF, #FFFFFF);
    }

    section[data-testid="stSidebar"] {
        background: linear-gradient(to bottom, #7FD3FF, #BFEAFF);
    }

    section[data-testid="stSidebar"] * {
        color: #0F4C81 !important;
    }

    .main-title {
        font-size: 40px;
        font-weight: 700;
        color: #0B5FA5;
        margin-bottom: 6px;
    }

    .sub-text {
        font-size: 16px;
        color: #5B7A99;
        margin-bottom: 18px;
    }

    .card {
        background: rgba(255, 255, 255, 0.92);
        padding: 24px;
        border-radius: 20px;
        box-shadow: 0 10px 28px rgba(15, 76, 129, 0.08);
        border: 1px solid rgba(127, 211, 255, 0.35);
        margin-bottom: 18px;
    }

    .upload-card {
        background: rgba(255, 255, 255, 0.96);
        padding: 28px;
        border-radius: 22px;
        box-shadow: 0 10px 28px rgba(15, 76, 129, 0.08);
        border: 1px solid rgba(127, 211, 255, 0.35);
        margin: 18px auto 24px auto;
        max-width: 760px;
    }

    .stTextInput input,
    .stNumberInput input,
    .stFileUploader {
        border-radius: 12px !important;
    }

    .stButton > button,
    .stDownloadButton > button {
        background: linear-gradient(to right, #7FD3FF, #0B5FA5) !important;
        color: white !important;
        border: none !important;
        border-radius: 12px !important;
        height: 48px !important;
        font-size: 16px !important;
        font-weight: 600 !important;
        width: 100% !important;
    }

    [data-testid="stDataFrame"] {
        border-radius: 16px;
        overflow: hidden;
        border: 1px solid #D7EEF9;
    }

    .hr-line {
        border: none;
        height: 1px;
        background: linear-gradient(to right, rgba(127, 211, 255, 0), rgba(127, 211, 255, 0.9), rgba(127, 211, 255, 0));
        margin: 12px 0 22px 0;
    }

    .center-note {
        text-align: center;
        color: #5B7A99;
        font-size: 14px;
        margin-top: 8px;
    }
    </style>
    """,
    unsafe_allow_html=True
)

# =========================================================
# HELPERS
# =========================================================

def normalize(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    text = str(value).replace("\n", " ").strip()
    if text.lower() in {"nan", "none"}:
        return ""
    return re.sub(r"\s+", " ", text)


def is_blank_row(row) -> bool:
    return all(normalize(cell) == "" for cell in row)


def is_number_like(value) -> bool:
    text = normalize(value).replace(",", "")
    if not text:
        return False
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        float(text)
        return True
    except Exception:
        return False


def to_number_or_text(value):
    text = normalize(value).replace(",", "")
    if not text:
        return ""

    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]

    try:
        number = float(text)
        return int(number) if number.is_integer() else number
    except Exception:
        return normalize(value)


def detect_header_positions(row):
    positions = {}

    for idx, cell in enumerate(row):
        text = normalize(cell).lower()
        if not text:
            continue

        if "emp code" in text:
            positions["Emp Code"] = idx
        elif "emp name" in text:
            positions["Emp Name"] = idx
        elif "revised payment" in text or "revised pay" in text:
            positions["Revised Payment"] = idx
        elif "previous fnf processed" in text or "previous fnf" in text:
            positions["Previous FNF Processed"] = idx
        elif "total payable amount" in text or "total recovery amount" in text:
            positions["Total Payable Amount"] = idx
        elif any(k in text for k in ["soundbox", "simcard", "recovery", "lopr", "attendance"]):
            positions.setdefault("Soundbox recovery to be removed", idx)

    if (
        "Soundbox recovery to be removed" not in positions
        and "Emp Name" in positions
        and "Revised Payment" in positions
    ):
        for idx in range(positions["Emp Name"] + 1, positions["Revised Payment"]):
            if normalize(row[idx]):
                positions["Soundbox recovery to be removed"] = idx
                break

    essential = sum(
        key in positions
        for key in [
            "Emp Code",
            "Emp Name",
            "Revised Payment",
            "Previous FNF Processed",
            "Total Payable Amount",
        ]
    )

    return positions if essential >= 4 else None


def build_record_from_row(row, positions, sheet_name):
    try:
        emp_code = normalize(row[positions["Emp Code"]]) if "Emp Code" in positions else ""
        emp_name = normalize(row[positions["Emp Name"]]) if "Emp Name" in positions else ""

        if not emp_code or not emp_name:
            return None

        return {
            "Emp Code": emp_code,
            "Emp Name": emp_name,
            "Soundbox recovery to be removed": to_number_or_text(row[positions["Soundbox recovery to be removed"]])
            if "Soundbox recovery to be removed" in positions else "",
            "Revised Payment": to_number_or_text(row[positions["Revised Payment"]]) if "Revised Payment" in positions else "",
            "Previous FNF Processed": to_number_or_text(row[positions["Previous FNF Processed"]]) if "Previous FNF Processed" in positions else "",
            "Total Payable Amount": to_number_or_text(row[positions["Total Payable Amount"]]) if "Total Payable Amount" in positions else "",
            "Source Sheet": sheet_name,
        }
    except Exception:
        return None


def extract_from_sheet(df, sheet_name):
    rows = df.fillna("").values.tolist()
    records = []

    i = 0
    while i < len(rows):
        row = rows[i]
        positions = detect_header_positions(row)

        if positions:
            j = i + 1
            while j < len(rows):
                next_row = rows[j]

                if is_blank_row(next_row):
                    break

                next_positions = detect_header_positions(next_row)
                if next_positions:
                    break

                record = build_record_from_row(next_row, positions, sheet_name)
                if record:
                    records.append(record)

                j += 1

            i = j
        else:
            i += 1

    return records


def fallback_extract(df, sheet_name):
    rows = df.fillna("").values.tolist()
    records = []

    for row in rows:
        if len(row) < 6:
            continue

        cleaned_row = [normalize(x) for x in row]
        row_text = " | ".join(cleaned_row).lower()

        if any(k in row_text for k in ["emp code", "emp name", "revised payment", "previous fnf", "total payable"]):
            continue

        emp_code = cleaned_row[0]
        emp_name = cleaned_row[1]

        if not emp_code or not emp_name:
            continue

        numeric_count = sum(is_number_like(x) for x in row[2:6])
        if numeric_count < 2:
            continue

        records.append({
            "Emp Code": emp_code,
            "Emp Name": emp_name,
            "Soundbox recovery to be removed": to_number_or_text(row[2]) if len(row) > 2 else "",
            "Revised Payment": to_number_or_text(row[3]) if len(row) > 3 else "",
            "Previous FNF Processed": to_number_or_text(row[4]) if len(row) > 4 else "",
            "Total Payable Amount": to_number_or_text(row[5]) if len(row) > 5 else "",
            "Source Sheet": sheet_name,
        })

    return records


def load_excel(uploaded_file):
    ext = uploaded_file.name.lower().split(".")[-1]
    engine = "pyxlsb" if ext == "xlsb" else "openpyxl"
    return pd.read_excel(uploaded_file, sheet_name=None, header=None, engine=engine)

# =========================================================
# SIDEBAR
# =========================================================

with st.sidebar:
    st.markdown("## 📘 Excel Maker")
    st.markdown("Clean extraction for finance-style Excel sheets.")
    st.markdown("---")
    st.caption("Use the upload box in the main area below.")

# =========================================================
# MAIN UI
# =========================================================

st.markdown(
    """
    <div class="main-title">📘 Excel Maker</div>
    <div class="sub-text">Generate a clean employee Excel file from styled or semi-structured sheets.</div>
    """,
    unsafe_allow_html=True
)

st.markdown('<div class="hr-line"></div>', unsafe_allow_html=True)

st.markdown(
    """
    <div class="upload-card">
        <h4 style="margin-top:0; color:#0B5FA5;">Upload Excel file</h4>
        <p style="color:#5B7A99; margin-bottom: 14px;">
            Supported formats: .xlsx, .xlsm, .xlsb
        </p>
    </div>
    """,
    unsafe_allow_html=True
)

uploaded_file = st.file_uploader(
    "Choose an Excel file",
    type=["xlsx", "xlsm", "xlsb"],
    label_visibility="collapsed"
)

st.markdown('<div class="center-note">The uploaded file will be scanned for employee blocks and converted into a clean sheet.</div>', unsafe_allow_html=True)

# =========================================================
# PROCESS FILE
# =========================================================

if uploaded_file is not None:
    try:
        sheets = load_excel(uploaded_file)
    except Exception as e:
        st.error(f"Could not read the file: {e}")
        st.stop()

    all_records = []

    with st.spinner("Extracting rows from workbook..."):
        for sheet_name, df in sheets.items():
            extracted = extract_from_sheet(df, sheet_name)
            if not extracted:
                extracted = fallback_extract(df, sheet_name)
            all_records.extend(extracted)

    if not all_records:
        st.warning("No matching employee rows were found in the uploaded file.")
        st.stop()

    result_df = pd.DataFrame(all_records)

    result_df = result_df.drop_duplicates(
        subset=[
            "Emp Code",
            "Emp Name",
            "Soundbox recovery to be removed",
            "Revised Payment",
            "Previous FNF Processed",
            "Total Payable Amount",
        ],
        keep="first"
    ).reset_index(drop=True)

    st.success(f"Extracted {len(result_df)} employee rows successfully.")

    st.markdown("### Preview of extracted data")
    st.dataframe(result_df, use_container_width=True, height=380)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        result_df.drop(columns=["Source Sheet"], errors="ignore").to_excel(
            writer,
            index=False,
            sheet_name="Clean Data"
        )

    output.seek(0)

    st.download_button(
        label="⬇ Download Clean Excel File",
        data=output,
        file_name="clean_employee_data.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
else:
    st.markdown(
        """
        <div class="card">
            Upload an Excel file to extract:
            <br><br>
            <b>Emp Code</b>, <b>Emp Name</b>, <b>Soundbox recovery to be removed</b>,
            <b>Revised Payment</b>, <b>Previous FNF Processed</b>, and <b>Total Payable Amount</b>.
        </div>
        """,
        unsafe_allow_html=True
    )