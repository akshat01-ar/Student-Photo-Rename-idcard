import io
import re
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Student Photo Renamer", page_icon="🎓", layout="wide")

IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".webp", ".tif", ".tiff"}
NO_ADM_VALUES = {"", "-", "--", "na", "n/a", "none", "null", "nan"}
NO_SECTION = "(None — class already includes section)"
UPLOAD_MODE = "Upload photos from my PC"
ZIP_MODE = "Upload a ZIP of the photo folder"
LOCAL_MODE = "Use a folder path on this PC"

st.markdown(
    """
<style>
.hero {background: linear-gradient(120deg, #4f46e5 0%, #7c3aed 55%, #db2777 100%);
       padding: 1.5rem 2rem; border-radius: 18px; color: #fff; margin-bottom: 1rem;
       box-shadow: 0 12px 32px rgba(79, 70, 229, .25);}
.hero h1 {color: #fff; margin: 0; font-size: 2rem; font-weight: 800;}
.hero p {margin: .35rem 0 0; opacity: .92;}
.step {font-size: 1.1rem; font-weight: 700; color: #4f46e5; margin: 1.4rem 0 .6rem;
       padding-bottom: .3rem; border-bottom: 2px solid #e0e7ff;}
div[data-testid="stMetric"] {background: #f5f3ff; border: 1px solid #e0e7ff;
       border-radius: 14px; padding: 14px 18px;}
div[data-testid="stMetricValue"] {color: #4338ca;}
.stButton > button {border-radius: 10px; font-weight: 600;}
.stDownloadButton > button {border-radius: 10px; font-weight: 600;}
</style>
""",
    unsafe_allow_html=True,
)


# ==========================================
# HELPERS
# ==========================================

def is_blank(val) -> bool:
    if val is None:
        return True
    try:
        if pd.isna(val):
            return True
    except (TypeError, ValueError):
        pass
    return str(val).strip() == ""


def clean_text(val) -> str:
    if is_blank(val):
        return ""
    if isinstance(val, float) and val.is_integer():
        text = str(int(val))
    else:
        text = str(val).strip()
    text = re.sub(r'[\\/*?:"<>|]', "", text)
    return re.sub(r"\s+", " ", text).strip()


def has_admission(adm: str) -> bool:
    return bool(adm) and adm.lower() not in NO_ADM_VALUES


def format_class_section(student_class: str, section: str) -> str:
    c = clean_text(student_class)
    s = clean_text(section)
    if c and s:
        if re.search(rf"(?:^|\s|-){re.escape(s)}$", c, flags=re.IGNORECASE):
            return c
        return f"{c} {s}".strip()
    return c or s


def build_renamed_stem(student_name: str, adm_no: str, class_sec: str) -> str:
    parts = [clean_text(student_name) or "Unknown"]
    adm = clean_text(adm_no)
    if has_admission(adm):
        parts.append(adm)
    parts.append(clean_text(class_sec))
    joined = "_".join(p for p in parts if p)
    return re.sub(r"_+", "_", joined).strip("_ ")


def guess_index(headers: list[str], keywords: list[str]) -> int | None:
    for kw in keywords:
        for idx, h in enumerate(headers):
            if h.lower() == kw:
                return idx
    for kw in keywords:
        for idx, h in enumerate(headers):
            if kw in h.lower():
                return idx
    return None


# ---------- Photo indexing ----------

def zip_entries(zip_bytes: bytes) -> list[tuple[str, bytes]]:
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        return [
            (Path(info.filename).name, zf.read(info))
            for info in zf.infolist()
            if not info.is_dir() and "__MACOSX" not in info.filename
        ]


def index_photos(entries) -> tuple[dict, dict]:
    """Map lowercase filename and lowercase stem -> (filename, ext, source)."""
    by_name, by_stem = {}, {}
    for display_name, source in entries:
        name = Path(display_name).name.strip().lower()
        if not name or name.startswith("."):
            continue
        ext = Path(name).suffix.lower()
        if ext not in IMAGE_EXTS:
            continue
        record = (name, ext, source)
        by_name.setdefault(name, record)
        by_name_stem = Path(name).stem.strip().lower()
        by_stem.setdefault(by_name_stem, record)
    return by_name, by_stem


def gather_photos(mode, uploads, zip_upload, local_dir, include_sub):
    if mode == UPLOAD_MODE:
        entries = [(f.name, f.getvalue()) for f in uploads]
    elif mode == ZIP_MODE:
        entries = zip_entries(zip_upload.getvalue())
    else:
        iterator = local_dir.rglob("*") if include_sub else local_dir.iterdir()
        entries = [(p.name, p) for p in iterator if p.is_file()]
    return index_photos(entries)


def find_photo(photo_id: str, by_name: dict, by_stem: dict):
    key = photo_id.strip().lower()
    if not key:
        return None
    if key in by_name:
        return by_name[key]
    return by_stem.get(Path(key).stem)


# ---------- Excel ----------

@st.cache_data(show_spinner=False)
def read_excel_sheets(file_bytes: bytes, filename: str) -> dict:
    engine = "xlrd" if filename.lower().endswith(".xls") else "openpyxl"
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=None, dtype=object, engine=engine)


def row_is_blank(df: pd.DataFrame, i: int) -> bool:
    return all(is_blank(v) for v in df.iloc[i].tolist())


def read_student(df: pd.DataFrame, i: int, cp: dict) -> dict:
    def g(key):
        return clean_text(df.iat[i, cp[key]]) if key in cp else ""

    return {
        "row": i + 2,  # header is Excel row 1
        "pid": g("pid"),
        "name": g("name"),
        "adm": g("adm"),
        "class_sec": format_class_section(g("cls"), g("sec")),
    }


# ---------- Processing ----------

def process_rows(df, cp, by_name, by_stem, progress) -> dict:
    used, items, renamed, not_found, no_id = set(), [], [], [], []
    rows = [i for i in range(len(df)) if not row_is_blank(df, i)]
    total = max(len(rows), 1)

    for n, i in enumerate(rows, 1):
        s = read_student(df, i, cp)
        if not s["pid"]:
            no_id.append({"Row": s["row"], "Student Name": s["name"],
                          "Admission No": s["adm"], "Class + Section": s["class_sec"]})
            progress(n / total)
            continue

        match = find_photo(s["pid"], by_name, by_stem)
        if not match:
            not_found.append({"Row": s["row"], "Photo ID": s["pid"], "Student Name": s["name"],
                              "Admission No": s["adm"], "Class + Section": s["class_sec"]})
            progress(n / total)
            continue

        src_name, ext, source = match
        data = source.read_bytes() if isinstance(source, Path) else source

        stem = build_renamed_stem(s["name"], s["adm"], s["class_sec"])
        candidate = f"{stem}{ext}"
        k = 2
        while candidate.lower() in used:
            candidate = f"{stem} ({k}){ext}"
            k += 1
        used.add(candidate.lower())
        items.append((candidate, data))

        renamed.append({
            "Row": s["row"],
            "Photo ID": s["pid"],
            "Student Name": s["name"],
            "Admission No": s["adm"] if has_admission(s["adm"]) else "(Missing)",
            "Class + Section": s["class_sec"],
            "Source Photo": src_name,
            "New File Name": candidate,
            "Rule": "Name_AdmNo_ClassSec" if has_admission(s["adm"]) else "Name_ClassSec",
        })
        progress(n / total)

    return {"items": items, "renamed": renamed, "not_found": not_found, "no_id": no_id}


def create_zip_bytes(items: list[tuple[str, bytes]], folder_name: str) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for fname, data in items:
            zf.writestr(f"{folder_name}/{fname}", data)
    return buf.getvalue()


def save_items_to_disk(items, dest_root: Path) -> int:
    dest_root.mkdir(parents=True, exist_ok=True)
    for fname, data in items:
        (dest_root / fname).write_bytes(data)
    return len(items)


def pick_local_folder(initial_dir: str = "") -> str:
    """Native folder picker. Works only when the app runs on the same PC."""
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)
        selected = filedialog.askdirectory(initialdir=initial_dir or str(Path.home()),
                                           title="Select folder")
        root.destroy()
        return selected or ""
    except Exception:
        return ""


def _browse_source():
    chosen = pick_local_folder(st.session_state.get("local_src", ""))
    if chosen:
        st.session_state["local_src"] = chosen


def _browse_save():
    chosen = pick_local_folder(st.session_state.get("save_dir", ""))
    if chosen:
        st.session_state["save_dir"] = chosen


def _save_here():
    target = st.session_state.get("save_dir", "").strip()
    res = st.session_state.get("result")
    if not target:
        st.session_state["save_msg"] = ("warning", "Enter or browse a destination folder first.")
    elif not res or not res["items"]:
        st.session_state["save_msg"] = ("warning", "Nothing to save yet. Run the rename first.")
    else:
        try:
            n = save_items_to_disk(res["items"], Path(target) / res["zip_name"])
            st.session_state["save_msg"] = (
                "success", f"Saved {n} photos to {Path(target) / res['zip_name']}")
        except OSError as e:
            st.session_state["save_msg"] = ("error", f"Could not save: {e}")


# ==========================================
# UI
# ==========================================

st.markdown(
    '<div class="hero"><h1>🎓 Student Photo Renamer</h1>'
    "<p>Match photos by student ID, rename them to <b>Name_AdmNo_Class Section</b>, "
    "then download the folder or save it anywhere on your PC.</p></div>",
    unsafe_allow_html=True,
)

# ---------- Step 1 ----------
st.markdown('<div class="step">1 · Excel file & photo source</div>', unsafe_allow_html=True)
left, right = st.columns([1, 1.25], gap="large")

with left:
    excel_file = st.file_uploader("Student Excel file (.xlsx / .xls)", type=["xlsx", "xls"])

with right:
    photo_mode = st.radio(
        "Where are the photos?",
        [UPLOAD_MODE, ZIP_MODE, LOCAL_MODE],
        horizontal=True,
    )
    folder_uploads, zip_upload, local_dir, include_sub = None, None, None, True
    photo_ready = False

    if photo_mode == UPLOAD_MODE:
        folder_uploads = st.file_uploader(
            "Select all photos in the folder (Ctrl+A / Cmd+A)",
            accept_multiple_files=True,
            type=[e.lstrip(".") for e in IMAGE_EXTS],
            key="photo_uploader",
        )
        if folder_uploads:
            photo_ready = True
            st.caption(f"✅ {len(folder_uploads)} files selected")

    elif photo_mode == ZIP_MODE:
        zip_upload = st.file_uploader("Photo folder as .zip", type=["zip"], key="zip_uploader")
        if zip_upload is not None:
            photo_ready = True
            st.caption("✅ ZIP selected. Photos are read when you run the rename.")

    else:
        st.session_state.setdefault("local_src", "")
        st.session_state.setdefault("save_dir", "")
        c_path, c_btn = st.columns([4, 1])
        c_path.text_input("Photo folder path", key="local_src",
                          placeholder=r"C:\Users\you\Pictures\student_photos")
        c_btn.button("Browse…", on_click=_browse_source, use_container_width=True)
        include_sub = st.checkbox("Include subfolders", value=True)
        src = st.session_state["local_src"].strip()
        if src:
            p = Path(src)
            if p.is_dir():
                local_dir = p
                photo_ready = True
                st.caption(f"✅ Using `{p}`")
            else:
                st.warning("That folder path does not exist.")

if excel_file is None:
    st.info("Upload your student Excel file to continue.")
    st.stop()

try:
    sheets = read_excel_sheets(excel_file.getvalue(), excel_file.name)
except Exception as e:
    st.error(f"Could not read the Excel file: {e}")
    st.stop()

# ---------- Step 2 ----------
st.markdown('<div class="step">2 · Choose worksheet & map columns</div>', unsafe_allow_html=True)
sheet_name = st.selectbox("Worksheet", list(sheets.keys()))
df = sheets[sheet_name]

headers = [str(c).strip() for c in df.columns if not str(c).strip().startswith("Unnamed")]
pos = {str(c).strip(): i for i, c in enumerate(df.columns)}

if not headers or df.empty:
    st.error("This worksheet has no headers or no data.")
    st.stop()

m1, m2, m3, m4, m5 = st.columns(5)
pid_h = m1.selectbox("Photo / Student ID", headers,
                     index=_idx(headers) if False else (guess_index(headers, ["photo id", "photo", "student id", "id", "pic"]) or 0))
name_h = m2.selectbox("Student name", headers,
                      index=guess_index(headers, ["student name", "full name", "name"]) or 0)
adm_h = m3.selectbox("Admission no.", headers,
                     index=guess_index(headers, ["admission no", "admission", "adm no", "adm"]) or 0)
cls_h = m4.selectbox("Class", headers,
                     index=guess_index(headers, ["class", "standard", "grade"]) or 0)

sec_idx = guess_index(headers, ["section", "sec", "division", "div"])
sec_h = m5.selectbox("Section", [NO_SECTION] + headers,
                     index=(sec_idx + 1) if sec_idx is not None else 0)

cp = {"pid": pos[pid_h], "name": pos[name_h], "adm": pos[adm_h], "cls": pos[cls_h]}
if sec_h != NO_SECTION:
    cp["sec"] = pos[sec_h]

# ---------- Step 3 ----------
st.markdown('<div class="step">3 · Preview naming (first 15 students)</div>', unsafe_allow_html=True)
preview = []
for i in range(len(df)):
    if row_is_blank(df, i):
        continue
    s = read_student(df, i, cp)
    preview.append({
        "Row": s["row"],
        "Photo ID": s["pid"],
        "Student Name": s["name"],
        "Admission No": s["adm"] if has_admission(s["adm"]) else "(missing → Name + Class)",
        "Class + Section": s["class_sec"],
        "Output Name": f"{build_renamed_stem(s['name'], s['adm'], s['class_sec'])}.<ext>",
    })
    if len(preview) >= 15:
        break
st.dataframe(pd.DataFrame(preview), hide_index=True)

# ---------- Step 4 ----------
st.markdown('<div class="step">4 · Rename photos</div>', unsafe_allow_html=True)
out_name_input = st.text_input("Output folder / ZIP name", value="Renamed_Student_Photos")
zname = clean_text(out_name_input) or "Renamed_Student_Photos"

if not photo_ready:
    st.info("Add your photos in Step 1 to enable renaming.")

if st.button("🚀 Rename photos", type="primary", disabled=not photo_ready):
    with st.spinner("Indexing photos..."):
        by_name, by_stem = gather_photos(photo_mode, folder_uploads, zip_upload, local_dir, include_sub)

    if not by_name:
        st.error("No image files were found in the photo source.")
    else:
        bar = st.progress(0.0, text="Renaming photos...")
        result = process_rows(
            df, cp, by_name, by_stem,
            progress=lambda f: bar.progress(min(f, 1.0), text=f"Renaming… {int(f * 100)}%"),
        )
        bar.empty()
        result["zip_name"] = zname
        result["zip_bytes"] = create_zip_bytes(result["items"], zname)
        result["csv_bytes"] = pd.DataFrame(result["renamed"]).to_csv(index=False).encode("utf-8-sig")
        result["txt_bytes"] = "\n".join(r["New File Name"] for r in result["renamed"]).encode("utf-8")
        st.session_state["result"] = result
        st.session_state.pop("save_msg", None)

# ---------- Results ----------
if "result" in st.session_state:
    res = st.session_state["result"]
    n_ok = len(res["renamed"])

    st.success(f"Renamed {n_ok} photos.")
    k1, k2, k3 = st.columns(3)
    k1.metric("Photos renamed", n_ok)
    k2.metric("Photos not found", len(res["not_found"]))
    k3.metric("Rows missing Photo ID", len(res["no_id"]))

    if n_ok:
        d1, d2, d3 = st.columns(3)
        d1.download_button(
            f"⬇️ Download folder (.zip, {n_ok} photos)",
            data=res["zip_bytes"],
            file_name=f"{res['zip_name']}.zip",
            mime="application/zip",
            type="primary",
        )
        d2.download_button("⬇️ File names (.txt)", data=res["txt_bytes"],
                           file_name="renamed_photo_names.txt", mime="text/plain")
        d3.download_button("⬇️ Full report (.csv)", data=res["csv_bytes"],
                           file_name="renamed_photos_report.csv", mime="text/csv")

        st.markdown("#### 💾 Save the folder to any folder on this PC")
        st.session_state.setdefault("save_dir", "")
        s1, s2, s3 = st.columns([4, 1, 1])
        s1.text_input("Destination folder", key="save_dir",
                      placeholder=r"D:\Backups\Student Photos")
        s2.button("Browse…", key="browse_save", on_click=_browse_save, use_container_width=True)
        s3.button("Save here", key="save_here", on_click=_save_here,
                  type="primary", use_container_width=True)
        if "save_msg" in st.session_state:
            kind, msg = st.session_state["save_msg"]
            getattr(st, kind)(msg)

    tab1, tab2, tab3 = st.tabs([
        f"✅ Renamed ({n_ok})",
        f"🔍 Not found ({len(res['not_found'])})",
        f"⚠️ Missing ID ({len(res['no_id'])})",
    ])
    with tab1:
        if res["renamed"]:
            st.dataframe(pd.DataFrame(res["renamed"]), hide_index=True)
        else:
            st.info("No photos were renamed.")
    with tab2:
        if res["not_found"]:
            st.dataframe(pd.DataFrame(res["not_found"]), hide_index=True)
        else:
            st.success("Every student with a Photo ID had a matching photo.")
    with tab3:
        if res["no_id"]:
            st.dataframe(pd.DataFrame(res["no_id"]), hide_index=True)
        else:
            st.success("All rows have a Photo ID.")