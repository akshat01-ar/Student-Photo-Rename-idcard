import io
import re
import shutil
import zipfile
from pathlib import Path
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Student ID Photo Renamer", layout="wide")
st.title("Student ID Photo Renamer UI")
st.caption(
    "Upload your student Excel file, set your photo folder (1,000+ photos named by student ID), "
    "rename photos to Name_AdmNo_Class Section (or Name_Class Section if Admission No is missing), "
    "and download the renamed photos folder as a ZIP."
)


# ==========================================
# HELPERS
# ==========================================

def clean_text(val) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        text = str(int(val))
    else:
        text = str(val).strip()
    text = re.sub(r'[\\/*?:"<>|]', "", text)
    return re.sub(r"\s+", " ", text).strip()


def format_class_section(student_class: str, section: str) -> str:
    c = clean_text(student_class)
    s = clean_text(section)
    if c and s:
        if re.search(rf"(?:^|\s|-){re.escape(s)}$", c, flags=re.IGNORECASE):
            return c
        return f"{c} {s}".strip()
    return c or s


def build_photo_lookup(folder: Path, include_subfolders: bool = True):
    by_filename = {}
    by_stem = {}
    iterator = folder.rglob("*") if include_subfolders else folder.iterdir()
    for entry in iterator:
        if entry.is_file():
            fn_key = entry.name.strip().lower()
            st_key = entry.stem.strip().lower()
            by_filename.setdefault(fn_key, entry)
            by_stem.setdefault(st_key, entry)
    return by_filename, by_stem


def find_matching_photo(photo_id: str, by_filename: dict, by_stem: dict):
    key = clean_text(photo_id).lower()
    if not key:
        return None
    if key in by_filename:
        return by_filename[key]
    stem_only = Path(key).stem.strip().lower()
    if stem_only in by_stem:
        return by_stem[stem_only]
    return None


def build_renamed_stem(student_name: str, adm_no: str, class_sec: str) -> str:
    name_part = clean_text(student_name) or "Unknown"
    adm_part = clean_text(adm_no)
    cls_part = clean_text(class_sec)

    has_adm = bool(adm_part) and adm_part.lower() not in {"-", "--", "na", "n/a", "none", "null"}

    if has_adm:
        parts = [name_part, adm_part, cls_part]
    else:
        parts = [name_part, cls_part]

    joined = "_".join(p for p in parts if p)
    return re.sub(r"_+", "_", joined).strip("_ ")


def create_zip_from_files(saved_paths: list[Path], zip_folder_name: str = "Renamed_Photos") -> bytes:
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_path in saved_paths:
            if file_path.exists() and file_path.is_file():
                arcname = f"{zip_folder_name}/{file_path.name}"
                zf.write(file_path, arcname=arcname)
    zip_buf.seek(0)
    return zip_buf.getvalue()


# ==========================================
# STEP 1: UPLOAD EXCEL & SET PHOTO FOLDERS
# ==========================================

st.subheader("1. Upload Excel File & Set Photo Folders")
col_up1, col_up2, col_up3 = st.columns([1.4, 1.3, 1.3])

uploaded_excel = col_up1.file_uploader(
    "Upload Student Excel File (.xlsx / .xls)",
    type=["xlsx", "xls"],
)
photo_folder_str = col_up2.text_input(
    "Source Photo Folder Path (1,000+ ID photos)",
    value=r"C:\Users\admin\Desktop\id card jhaam\std",
)
output_folder_str = col_up3.text_input(
    "Output Folder Path (Renamed photos)",
    value=r"C:\Users\admin\Desktop\id card jhaam\Renamed_Photos",
)

include_sub = st.checkbox("Search inside subfolders of photo folder too", value=True)

if uploaded_excel is None:
    st.info("Upload a student Excel file above to map columns and run renaming.")
    st.stop()

excel_bytes = uploaded_excel.getvalue()
wb = openpyxl.load_workbook(io.BytesIO(excel_bytes), data_only=True)
sheet_name = st.selectbox("Select Worksheet", wb.sheetnames)
ws = wb[sheet_name]

headers = []
col_map = {}
for c in range(1, ws.max_column + 1):
    h = ws.cell(1, c).value
    if h is not None and str(h).strip() != "":
        h_clean = str(h).strip()
        headers.append(h_clean)
        col_map[h_clean] = c

if not headers:
    st.error("Row 1 has no column headers in the selected sheet.")
    st.stop()


def guess_col(keywords, fallback_idx):
    for kw in keywords:
        for idx, h in enumerate(headers):
            if h.lower() == kw.lower():
                return idx
    for kw in keywords:
        for idx, h in enumerate(headers):
            if kw.lower() in h.lower():
                return idx
    return min(fallback_idx, len(headers) - 1)


# ==========================================
# STEP 2: MAP EXCEL COLUMNS
# ==========================================

st.subheader("2. Map Excel Columns")
m1, m2, m3, m4, m5 = st.columns(5)

photo_id_col = m1.selectbox(
    "Student Photo / ID Column",
    headers,
    index=guess_col(["photo", "photo id", "id", "student id", "pic"], 0),
)
name_col = m2.selectbox(
    "Student Name Column",
    headers,
    index=guess_col(["student name", "name", "full name"], 1),
)
adm_col = m3.selectbox(
    "Admission No Column",
    headers,
    index=guess_col(["admission no", "admission", "adm no", "adm"], 2),
)
class_col = m4.selectbox(
    "Class Column",
    headers,
    index=guess_col(["class", "standard", "grade"], 3),
)
section_options = ["(None - Class already includes Section)"] + headers
section_col = m5.selectbox(
    "Section Column",
    section_options,
    index=(
        guess_col(["section", "sec", "div", "division"], 0) + 1
        if any("sec" in h.lower() or "div" in h.lower() for h in headers)
        else 0
    ),
)

c_pid = col_map[photo_id_col]
c_name = col_map[name_col]
c_adm = col_map[adm_col]
c_class = col_map[class_col]
c_sec = col_map[section_col] if section_col != section_options[0] else None

# Preview first 15 rows
preview_rows = []
for r in range(2, min(ws.max_row + 1, 17)):
    row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
    if all(v is None for v in row_vals):
        continue
    pid = clean_text(ws.cell(r, c_pid).value)
    sname = clean_text(ws.cell(r, c_name).value)
    adm = clean_text(ws.cell(r, c_adm).value)
    sclass = clean_text(ws.cell(r, c_class).value)
    ssec = clean_text(ws.cell(r, c_sec).value) if c_sec else ""
    cls_sec = format_class_section(sclass, ssec)
    target_stem = build_renamed_stem(sname, adm, cls_sec)
    preview_rows.append({
        "Row": r,
        "Photo ID": pid,
        "Student Name": sname,
        "Admission No": adm if adm else "(Missing -> Uses Name + Class Section)",
        "Class + Section": cls_sec,
        "Predicted Output Name": f"{target_stem}.<ext>",
    })

st.subheader("3. Preview Output Naming Rules (First 15 Rows)")
st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

# ==========================================
# STEP 4: RUN BATCH RENAMING & DOWNLOAD ZIP
# ==========================================

st.subheader("4. Run Batch Rename & Download Folder")
if st.button("Start Renaming Photos", type="primary"):
    photo_dir = Path(photo_folder_str.strip())
    out_dir = Path(output_folder_str.strip())

    if not photo_dir.exists() or not photo_dir.is_dir():
        st.error(f"Photo folder does not exist: `{photo_dir}`")
        st.stop()

    out_dir.mkdir(parents=True, exist_ok=True)
    with st.spinner("Indexing photo folder and processing student rows..."):
        by_filename, by_stem = build_photo_lookup(photo_dir, include_subfolders=include_sub)

        renamed_rows = []
        saved_file_paths = []
        missing_photo_rows = []
        missing_id_rows = []
        duplicate_rows = []

        for r in range(2, ws.max_row + 1):
            row_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            if all(v is None for v in row_vals):
                continue

            pid = clean_text(ws.cell(r, c_pid).value)
            sname = clean_text(ws.cell(r, c_name).value)
            adm = clean_text(ws.cell(r, c_adm).value)
            sclass = clean_text(ws.cell(r, c_class).value)
            ssec = clean_text(ws.cell(r, c_sec).value) if c_sec else ""
            cls_sec = format_class_section(sclass, ssec)

            if not pid:
                missing_id_rows.append({
                    "Row": r,
                    "Student Name": sname,
                    "Admission No": adm,
                    "Class + Section": cls_sec,
                })
                continue

            src_photo = find_matching_photo(pid, by_filename, by_stem)
            if not src_photo:
                missing_photo_rows.append({
                    "Row": r,
                    "Photo ID": pid,
                    "Student Name": sname,
                    "Admission No": adm,
                    "Class + Section": cls_sec,
                })
                continue

            target_stem = build_renamed_stem(sname, adm, cls_sec)
            ext = src_photo.suffix.lower() if src_photo.suffix else ".jpg"
            dest_file = out_dir / f"{target_stem}{ext}"

            suffix_num = 2
            is_dup = False
            while dest_file.exists():
                dest_file = out_dir / f"{target_stem} ({suffix_num}){ext}"
                suffix_num += 1
                is_dup = True

            shutil.copy2(src_photo, dest_file)
            saved_file_paths.append(dest_file)

            renamed_rows.append({
                "Row": r,
                "Photo ID": pid,
                "Student Name": sname,
                "Admission No": adm if adm else "(Missing)",
                "Class + Section": cls_sec,
                "Source Photo": src_photo.name,
                "Renamed File": dest_file.name,
                "Naming Rule Used": "Name + AdmNo + ClassSec" if adm else "Name + ClassSec (No AdmNo)",
                "Duplicate Adjusted": "Yes" if is_dup else "No",
            })

            if is_dup:
                duplicate_rows.append({
                    "Row": r,
                    "Photo ID": pid,
                    "Source Photo": src_photo.name,
                    "Saved As": dest_file.name,
                })

        st.session_state["last_run"] = {
            "out_dir": str(out_dir),
            "saved_file_paths": [str(p) for p in saved_file_paths],
            "renamed_rows": renamed_rows,
            "missing_photo_rows": missing_photo_rows,
            "missing_id_rows": missing_id_rows,
            "duplicate_rows": duplicate_rows,
        }

# Render results & download buttons from session_state so downloads don't clear the view
if "last_run" in st.session_state:
    res = st.session_state["last_run"]
    renamed_rows = res["renamed_rows"]
    missing_photo_rows = res["missing_photo_rows"]
    missing_id_rows = res["missing_id_rows"]
    duplicate_rows = res["duplicate_rows"]
    saved_paths = [Path(p) for p in res["saved_file_paths"]]

    st.success(f"Done! Saved {len(renamed_rows)} renamed photos to `{res['out_dir']}`.")

    m_a, m_b, m_c, m_d = st.columns(4)
    m_a.metric("Photos Renamed", len(renamed_rows))
    m_b.metric("Photos Not Found", len(missing_photo_rows))
    m_c.metric("Missing Photo ID in Excel", len(missing_id_rows))
    m_d.metric("Duplicate Name Suffixes", len(duplicate_rows))

    if saved_paths:
        zip_bytes = create_zip_from_files(saved_paths, zip_folder_name=Path(res["out_dir"]).name or "Renamed_Photos")
        df_renamed = pd.DataFrame(renamed_rows)
        names_only_txt = "\n".join(df_renamed["Renamed File"].tolist())

        d1, d2, d3 = st.columns(3)
        d1.download_button(
            label=f"Download Renamed Photos Folder (.ZIP - {len(saved_paths)} files)",
            data=zip_bytes,
            file_name=f"{Path(res['out_dir']).name or 'Renamed_Photos'}.zip",
            mime="application/zip",
            type="primary",
        )
        d2.download_button(
            label="Download Renamed Filenames List (.TXT)",
            data=names_only_txt,
            file_name="renamed_photo_names.txt",
            mime="text/plain",
        )
        d3.download_button(
            label="Download Full Report (.CSV)",
            data=df_renamed.to_csv(index=False),
            file_name="renamed_photos_report.csv",
            mime="text/csv",
        )

        st.markdown("### Renamed Student Photos")
        st.dataframe(df_renamed, use_container_width=True, hide_index=True)

    if missing_photo_rows:
        st.markdown("### Photos Not Found in Folder")
        st.dataframe(pd.DataFrame(missing_photo_rows), use_container_width=True, hide_index=True)

    if missing_id_rows:
        st.markdown("### Rows Missing Photo ID in Excel")
        st.dataframe(pd.DataFrame(missing_id_rows), use_container_width=True, hide_index=True)

    if duplicate_rows:
        st.markdown("### Duplicate Filenames Adjusted")
        st.dataframe(pd.DataFrame(duplicate_rows), use_container_width=True, hide_index=True)