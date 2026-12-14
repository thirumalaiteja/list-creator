import io
import os
import re
import zipfile
from copy import copy
from datetime import datetime

import openpyxl
import pandas as pd
import pypdf
import streamlit as st

# Page configuration
st.set_page_config(page_title="GO Folder Extractor", page_icon="📊", layout="wide")

# Equipment columns matching the 'IOM' sheet in format.xlsx (Columns J to S -> indices 10 to 19)
EQUIPMENT_COLS = {
    "FCU": 10,
    "AHU": 11,
    "FAHU": 12,
    "FAHU+ODU": 13,
    "MAHU": 14,
    "ERV": 15,
    "VRF": 16,
    "ECOLOGY": 17,
    "CAC": 18,
    "HIWALL": 19,
}

# Regex to capture GO references like MGO2610977, RGO220273, KGO2610058
GO_PATTERN = re.compile(r"\b([A-Z]{1,3}GO\d{5,10})\b", re.IGNORECASE)


def extract_text_from_bytes(filename: str, file_bytes: bytes) -> str:
    """Extracts text from PDF, Excel, or text files inside a folder."""
    ext = os.path.splitext(filename)[1].lower()
    text_chunks = []

    try:
        if ext == ".pdf":
            reader = pypdf.PdfReader(io.BytesIO(file_bytes))
            for page in reader.pages:
                extracted = page.extract_text()
                if extracted:
                    text_chunks.append(extracted)
        elif ext in [".xlsx", ".xls"]:
            xls = pd.ExcelFile(io.BytesIO(file_bytes))
            for sheet in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet, header=None)
                text_chunks.append(df.dropna(how="all").to_string())
        elif ext in [".txt", ".csv"]:
            text_chunks.append(file_bytes.decode("utf-8", errors="ignore"))
    except Exception:
        pass

    return "\n".join(text_chunks)


def parse_folder_metadata(folder_name: str, combined_text: str) -> dict:
    """
    Extracts GO Reference, Project Name, Contractor Name, Consultant Name,
    and Unit Quantities from folder name and inner file contents.
    """
    search_pool = f"{folder_name}\n{combined_text}"

    # 1. Extract GO Reference(s)
    go_matches = list(dict.fromkeys([m.upper() for m in GO_PATTERN.findall(search_pool)]))
    go_number = " ".join(go_matches) if go_matches else ""

    # 2. Parse Project Name & Contractor Name
    # Supports folder formats like: "MGO2610977 - Al Saad School - GREENLINE ELECTROMECHANICAL LLC"
    clean_folder = GO_PATTERN.sub("", folder_name).strip(" -_")
    parts = [p.strip() for p in re.split(r"\s+-\s+|_", clean_folder) if p.strip()]

    project_name = parts[0] if len(parts) >= 1 else clean_folder
    contractor_name = parts[1] if len(parts) >= 2 else ""
    consultant_name = ""

    # Refine from inner document text if labeled fields exist
    proj_match = re.search(r"(?:Project\s*Name|Project)\s*[:\-]\s*(.+)", combined_text, re.IGNORECASE)
    if proj_match:
        project_name = proj_match.group(1).strip().splitlines()[0]

    cont_match = re.search(r"(?:Contractor\s*Name|Contractor)\s*[:\-]\s*(.+)", combined_text, re.IGNORECASE)
    if cont_match:
        contractor_name = cont_match.group(1).strip().splitlines()[0]

    cons_match = re.search(r"(?:Consultant\s*Name|Consultant)\s*[:\-]\s*(.+)", combined_text, re.IGNORECASE)
    if cons_match:
        consultant_name = cons_match.group(1).strip().splitlines()[0]

    # 3. Extract Unit Quantities per equipment type
    quantities = {eq: None for eq in EQUIPMENT_COLS}
    for eq in EQUIPMENT_COLS:
        # Matches patterns like "FCU: 12", "FCU - 12", "12 FCU", "12 Nos FCU", or "FCU Qty: 12"
        escaped_eq = re.escape(eq)
        patterns = [
            rf"\b{escaped_eq}\b\s*(?:Qty|Quantity|Nos\.?)?\s*[:\-=]?\s*(\d+)",
            rf"(\d+)\s*(?:Nos\.?|Units?)?\s*\b{escaped_eq}\b",
        ]
        total_qty = 0
        found = False
        for pat in patterns:
            for match in re.findall(pat, search_pool, re.IGNORECASE):
                total_qty += int(match)
                found = True
            if found:
                break
        if found and total_qty > 0:
            quantities[eq] = total_qty

    return {
        "go_number": go_number,
        "project_name": project_name,
        "consultant_name": consultant_name,
        "contractor_name": contractor_name,
        "quantities": quantities,
    }


def process_zip_archive(uploaded_zip) -> tuple[list[dict], list[dict]]:
    """Groups zip entries by folder, extracts data, and skips duplicate GO references."""
    folders_files: dict[str, list[tuple[str, bytes]]] = {}

    with zipfile.ZipFile(uploaded_zip, "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            # Normalize path and ignore macOS metadata
            parts = [p for p in info.filename.split("/") if p and not p.startswith("__MACOSX")]
            if not parts or parts[-1].startswith("."):
                continue

            # Determine the folder representing each GO entry
            # Handles both "FolderA/file.pdf" and "RootZipFolder/FolderA/file.pdf"
            if len(parts) >= 3:
                folder_key = parts[-2]
            elif len(parts) == 2:
                folder_key = parts[0]
            else:
                folder_key = os.path.splitext(parts[0])[0]

            folders_files.setdefault(folder_key, []).append((parts[-1], zf.read(info.filename)))

    extracted_rows = []
    skipped_log = []
    seen_go_numbers = set()

    for folder_name, files in sorted(folders_files.items()):
        combined_text = ""
        for fname, fbytes in files:
            combined_text += f"\n--- {fname} ---\n" + extract_text_from_bytes(fname, fbytes)

        record = parse_folder_metadata(folder_name, combined_text)
        record["source_folder"] = folder_name
        go_ref = record["go_number"]

        if not go_ref:
            skipped_log.append({"Folder": folder_name, "GO Reference": "N/A", "Reason": "No GO Reference found"})
            continue

        # Check for duplicate GO Reference
        if go_ref in seen_go_numbers:
            skipped_log.append({"Folder": folder_name, "GO Reference": go_ref, "Reason": "Duplicate GO Reference skipped"})
            continue

        seen_go_numbers.add(go_ref)
        extracted_rows.append(record)

    return extracted_rows, skipped_log


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int = 22):
    """Copies cell formatting from template row 7 to newly added rows."""
    for col in range(1, max_col + 1):
        src_cell = ws.cell(src_row, col)
        dst_cell = ws.cell(dst_row, col)
        if src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.border = copy(src_cell.border)
            dst_cell.alignment = copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format


def build_excel_from_template(records: list[dict], engineer_name: str, template_path: str = "format.xlsx") -> bytes:
    """Populates the IOM sheet of format.xlsx while preserving structure and summary rows."""
    wb = openpyxl.load_workbook(template_path)
    ws = wb["IOM"]

    if engineer_name.strip():
        ws["A5"] = f"Chennai Engineer Name : {engineer_name.strip()}"

    start_row = 7
    # Clear existing sample data rows (rows 7 to 112) before writing new records
    for r in range(start_row, 113):
        for c in range(1, 23):
            ws.cell(r, c).value = None

    today = datetime.today()

    for idx, rec in enumerate(records, start=1):
        row_num = start_row + idx - 1
        if row_num > start_row:
            copy_row_style(ws, start_row, row_num)

        ws.cell(row_num, 1, idx)                         # Col A: IOM No
        ws.cell(row_num, 2, rec["go_number"])            # Col B: GO Number No
        ws.cell(row_num, 4, rec["project_name"])         # Col D: Project Name
        ws.cell(row_num, 5, rec["consultant_name"])      # Col E: Consultant Name
        ws.cell(row_num, 6, rec["contractor_name"])      # Col F: Contractor Name
        ws.cell(row_num, 7, today)                       # Col G: Request Received Date
        ws.cell(row_num, 9, today)                       # Col I: Actual Submission Date

        for eq_name, col_idx in EQUIPMENT_COLS.items():
            qty = rec["quantities"].get(eq_name)
            if qty:
                ws.cell(row_num, col_idx, qty)

    # Update Summary PJT Qty in row 116 if present
    if ws.cell(115, 1).value == "PJT Qty":
        ws.cell(116, 1, len(records))

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()


# --- Streamlit UI ---
st.title("📊 GO Project & Unit Extractor")
st.markdown(
    "Upload a `.zip` file containing individual project folders. "
    "The app extracts each unique **GO Reference**, **Project Name**, **Contractor Name**, "
    "and **Unit Quantities** into your `format.xlsx` template while skipping duplicate GO numbers."
)

with st.sidebar:
    st.header("Settings")
    engineer_name = st.text_input("Engineer Name", value="SAHUBAR SATHICK")
    st.info("Ensure `format.xlsx` is present in the root directory of your GitHub repository.")

uploaded_zip = st.file_uploader("Upload Zipped Folders (.zip)", type=["zip"])

if uploaded_zip is not None:
    if not os.path.exists("format.xlsx"):
        st.error("Template file `format.xlsx` not found in the repository root.")
    else:
        with st.spinner("Scanning zipped folders and removing duplicates..."):
            records, skipped = process_zip_archive(uploaded_zip)

        col1, col2 = st.columns(2)
        col1.metric("Unique GO Folders Extracted", len(records))
        col2.metric("Duplicates / Skipped Folders", len(skipped))

        if records:
            st.subheader("Extracted Preview (Editable before export)")
            preview_data = []
            for r in records:
                row_dict = {
                    "GO Number": r["go_number"],
                    "Project Name": r["project_name"],
                    "Consultant Name": r["consultant_name"],
                    "Contractor Name": r["contractor_name"],
                    **{k: (v if v is not None else 0) for k, v in r["quantities"].items()},
                }
                preview_data.append(row_dict)

            edited_df = st.data_editor(pd.DataFrame(preview_data), use_container_width=True, num_rows="dynamic")

            # Sync any manual edits made in the Streamlit table back to records
            final_records = []
            for _, row in edited_df.iterrows():
                final_records.append({
                    "go_number": str(row["GO Number"]).strip(),
                    "project_name": str(row["Project Name"]).strip(),
                    "consultant_name": str(row["Consultant Name"]).strip(),
                    "contractor_name": str(row["Contractor Name"]).strip(),
                    "quantities": {eq: (int(row[eq]) if pd.notna(row[eq]) and int(row[eq]) > 0 else None) for eq in EQUIPMENT_COLS},
                })

            excel_bytes = build_excel_from_template(final_records, engineer_name)
            st.download_button(
                label="⬇️ Download Populated Excel Sheet",
                data=excel_bytes,
                file_name=f"IOM_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

        if skipped:
            with st.expander("View Skipped Folders & Duplicate GO References"):
                st.dataframe(pd.DataFrame(skipped), use_container_width=True)