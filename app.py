from __future__ import annotations

import os
import re
import shutil
import time
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

from utils.offer_letter_generator import generate_offer_letter


# ==========================================================
# PAGE CONFIGURATION
# ==========================================================

st.set_page_config(
    page_title="OneYes Infotech Solutions",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==========================================================
# PATH CONFIGURATION
# ==========================================================

BASE_DIR = Path(__file__).resolve().parent

TEMPLATE_PATH = BASE_DIR / "Template" / "offer_letter.docx"

OUTPUT_DIR = BASE_DIR / "output"

LOGO_PATH = BASE_DIR / "assets" / "logo.png"

ZIP_PATH = BASE_DIR / "Offer_Letters.zip"

OUTPUT_DIR.mkdir(exist_ok=True)

# ==========================================================
# REQUIRED EXCEL COLUMNS
# ==========================================================

REQUIRED_COLUMNS = [

    "Full Name",
    "Email",
    "Phone",
    "Position",
    "Duration",
    "Start Date",
    "End Date"

]

# ==========================================================
# HELPER FUNCTIONS
# ==========================================================

def clean_filename(filename: str) -> str:
    """
    Removes illegal Windows filename characters.
    """

    filename = str(filename).strip()

    filename = re.sub(r'[\\/*?:"<>|]', "", filename)

    filename = re.sub(r"\s+", " ", filename)

    return filename


def load_dataset(uploaded_file) -> pd.DataFrame:
    """
    Load Excel or CSV safely.
    """

    suffix = uploaded_file.name.lower()

    if suffix.endswith(".csv"):
        return pd.read_csv(uploaded_file)

    return pd.read_excel(uploaded_file)


def validate_columns(df: pd.DataFrame):

    missing = []

    for column in REQUIRED_COLUMNS:

        if column not in df.columns:
            missing.append(column)

    return missing


def prepare_row(row):

    prepared = {}

    for column, value in row.items():

        if pd.isna(value):

            prepared[str(column).strip()] = ""

            continue

        if isinstance(value, (pd.Timestamp, datetime)):

            prepared[str(column).strip()] = value.strftime("%d.%m.%Y")

            continue

        prepared[str(column).strip()] = str(value).strip()

    return prepared


# ==========================================================
# SIDEBAR
# ==========================================================

with st.sidebar:

    if LOGO_PATH.exists():

        st.image(str(LOGO_PATH), width=180)

    else:

        st.warning("Logo not found.\n\nPlace logo inside assets/logo.png")

    st.title("🛠 System Configuration")

    issue_date = st.date_input(

        "Letter Issue Date",

        value=datetime.today()

    )

    issue_date_text = issue_date.strftime("%d.%m.%Y")

    st.success(f"Dispatch Date\n\n{issue_date_text}")

    st.markdown("---")

    st.subheader("Folder Verification")

    if TEMPLATE_PATH.exists():

        st.success("✅ Offer Letter Template Found")

    else:

        st.error("❌ Template Missing")

    if OUTPUT_DIR.exists():

        st.success("✅ Output Folder Ready")

    else:

        st.error("Output Folder Missing")

# ==========================================================
# HEADER
# ==========================================================

st.title("📄 OneYes Infotech Solutions")

st.caption("Enterprise Bulk Offer Letter Generation System")

st.markdown("---")

# ==========================================================
# VERIFY TEMPLATE
# ==========================================================

if not TEMPLATE_PATH.exists():

    st.error(

        "offer_letter.docx not found.\n\n"

        "Place the template inside\n"

        "Template/offer_letter.docx"

    )

    st.stop()

# ==========================================================
# FILE UPLOAD
# ==========================================================

uploaded_file = st.file_uploader(

    "Upload Candidate Excel / CSV",

    type=[

        "xlsx",

        "xls",

        "csv"

    ]

)

if uploaded_file is None:

    st.info(

        "Upload an Excel or CSV file to begin."

    )

    st.stop()

# ==========================================================
# LOAD DATASET
# ==========================================================

try:

    df = load_dataset(uploaded_file)

except Exception as e:

    st.exception(e)

    st.stop()

# ==========================================================
# DATASET INFORMATION
# ==========================================================

st.success(

    f"Dataset Loaded Successfully "

    f"({len(df)} Candidates)"

)

st.subheader("Candidate Preview")

st.dataframe(

    df,

    use_container_width=True,

    hide_index=True

)

# ==========================================================
# VALIDATE REQUIRED COLUMNS
# ==========================================================

missing_columns = validate_columns(df)

if missing_columns:

    st.error(

        "Missing Required Columns:\n\n"

        + "\n".join(f"• {col}" for col in missing_columns)

    )

    st.stop()# ==========================================================
# BULK GENERATION
# ==========================================================

st.markdown("---")

st.subheader("Generation Control")

generate_btn = st.button(
    "🚀 Generate Offer Letters",
    type="primary",
    use_container_width=True,
)

if generate_btn:

    # ------------------------------------------------------
    # CLEAN OUTPUT DIRECTORY
    # ------------------------------------------------------

    if OUTPUT_DIR.exists():

        shutil.rmtree(OUTPUT_DIR)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    if ZIP_PATH.exists():

        ZIP_PATH.unlink()

    # ------------------------------------------------------
    # DASHBOARD
    # ------------------------------------------------------

    total_candidates = len(df)

    success_count = 0

    failed_count = 0

    failed_candidates = []

    progress = st.progress(0)

    status_box = st.empty()

    metrics = st.empty()

    start_time = time.time()

    # ------------------------------------------------------
    # GENERATION LOOP
    # ------------------------------------------------------

    for index, (_, row) in enumerate(df.iterrows(), start=1):

        candidate = "Unknown Candidate"

        try:

            row_data = prepare_row(row)

            row_data["Date of Letter"] = issue_date_text

            candidate = row_data.get(
                "Full Name",
                f"Candidate_{index}"
            )

            candidate = clean_filename(candidate)

            status_box.info(

                f"Processing "

                f"{index}/{total_candidates}"

                f"\n\n"

                f"Candidate : {candidate}"

            )

            output_file = OUTPUT_DIR / (

                f"Offer_Letter_{candidate}.docx"

            )

            generate_offer_letter(

                TEMPLATE_PATH,

                row_data,

                output_file,

            )

            success_count += 1

        except Exception as ex:

            failed_count += 1

            failed_candidates.append(

                {

                    "Candidate": candidate,

                    "Reason": str(ex)

                }

            )

        progress.progress(index / total_candidates)

        elapsed = time.time() - start_time

        metrics.metric(

            "Progress",

            f"{index}/{total_candidates}",

            delta=f"{elapsed:.1f} sec"

        )

        time.sleep(0.01)

    # ------------------------------------------------------
    # ZIP OUTPUT
    # ------------------------------------------------------

    with zipfile.ZipFile(

        ZIP_PATH,

        "w",

        zipfile.ZIP_DEFLATED,

    ) as zipf:

        for doc in OUTPUT_DIR.glob("*.docx"):

            zipf.write(

                doc,

                arcname=doc.name

            )

    status_box.success(

        "Offer Letter Generation Completed Successfully."

    )

    st.balloons()

    # ------------------------------------------------------
    # SUMMARY
    # ------------------------------------------------------

    st.markdown("---")

    st.subheader("Generation Summary")

    col1, col2, col3 = st.columns(3)

    col1.metric(

        "Total Candidates",

        total_candidates

    )

    col2.metric(

        "Generated",

        success_count

    )

    col3.metric(

        "Failed",

        failed_count

    )

    # ------------------------------------------------------
    # FAILED TABLE
    # ------------------------------------------------------

    if failed_candidates:

        st.error(

            "Some offer letters could not be generated."

        )

        st.dataframe(

            pd.DataFrame(failed_candidates),

            use_container_width=True,

            hide_index=True

        )

    else:

        st.success(

            "All offer letters generated successfully."

        )

    # ------------------------------------------------------
    # DOWNLOAD
    # ------------------------------------------------------

    with open(ZIP_PATH, "rb") as fp:

        st.download_button(

            label="📥 Download Offer Letters (ZIP)",

            data=fp,

            file_name="Offer_Letters.zip",

            mime="application/zip",

            use_container_width=True,

        )

    # ------------------------------------------------------
    # OUTPUT DIRECTORY
    # ------------------------------------------------------

    with st.expander("Generated Documents"):

        generated_files = sorted(

            OUTPUT_DIR.glob("*.docx")

        )

        if generated_files:

            for file in generated_files:

                st.write(f"✅ {file.name}")

        else:

            st.warning("No documents generated.")