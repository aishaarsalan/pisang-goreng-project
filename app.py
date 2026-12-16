import io
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from docxtpl import DocxTemplate

# --- KONFIGURASI HALAMAN ---
HEADER_IMAGE = "Pisang Goreng Project.png"

st.set_page_config(
    page_title="Pisang Goreng Project - Auto Mail Merge",
    page_icon=HEADER_IMAGE if os.path.exists(HEADER_IMAGE) else "🍌",
    layout="centered",
)

# --- STYLING KUSTOM (MENYATU DENGAN HEADER PIXEL) ---
st.markdown(
    """
    <style>
    /* Sembunyikan toolbar & tombol Deploy bawaan Streamlit */
    #MainMenu {visibility: hidden;}
    header {visibility: hidden;}
    footer {visibility: hidden;}

    /* Rapikan jarak atas halaman */
    .block-container {
        padding-top: 2rem;
        padding-bottom: 3rem;
    }

    /* Beri bingkai tegas warna cokelat pisang goreng pada kotak upload & tombol */
    [data-testid="stFileUploaderDropzone"] {
        border: 2px dashed #4A1508 !important;
        border-radius: 10px !important;
    }

    .stButton > button[kind="primary"],
    .stDownloadButton > button[kind="primary"] {
        border: 2px solid #4A1508 !important;
        box-shadow: 3px 3px 0px #4A1508 !important;
        font-weight: 700 !important;
        color: #4A1508 !important;
        border-radius: 8px !important;
    }

    .stButton > button[kind="primary"]:hover,
    .stDownloadButton > button[kind="primary"]:hover {
        transform: translate(1px, 1px);
        box-shadow: 2px 2px 0px #4A1508 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# --- FUNGSI BANTU ---
def normalize_key(key: str) -> str:
    """Ubah nama variabel agar aman untuk Jinja2 (spasi -> underscore)."""
    return re.sub(r"\s+", "_", key.strip().lower())


def iter_all_paragraphs(doc: Document):
    """Ambil semua paragraf dari isi dokumen, tabel, header, dan footer."""
    for p in doc.paragraphs:
        yield p

    def iter_table_paragraphs(tables):
        for table in tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        yield p
                    if cell.tables:
                        yield from iter_table_paragraphs(cell.tables)

    yield from iter_table_paragraphs(doc.tables)

    for section in doc.sections:
        for p in section.header.paragraphs:
            yield p
        yield from iter_table_paragraphs(section.header.tables)
        for p in section.footer.paragraphs:
            yield p
        yield from iter_table_paragraphs(section.footer.tables)


def extract_placeholders(docx_bytes: bytes) -> list[str]:
    """Deteksi semua kode [variabel] yang ada di dalam template Word."""
    doc = Document(io.BytesIO(docx_bytes))
    found = []
    for p in iter_all_paragraphs(doc):
        full_text = "".join(run.text for run in p.runs)
        matches = re.findall(r"\[([^\[\]]+)\]", full_text)
        for m in matches:
            clean_m = m.strip()
            if clean_m and clean_m not in found:
                found.append(clean_m)
    return found


def prepare_template_for_docxtpl(docx_bytes: bytes) -> io.BytesIO:
    """
    Gabungkan pecahan run XML pada [kode] dan ubah menjadi {{ kode }}
    agar docxtpl merender surat tanpa merusak formatting asli Word.
    """
    doc = Document(io.BytesIO(docx_bytes))
    for p in iter_all_paragraphs(doc):
        full_text = "".join(run.text for run in p.runs)
        if "[" not in full_text or "]" not in full_text:
            continue

        runs = p.runs
        i = 0
        while i < len(runs):
            text = runs[i].text
            open_idx = text.rfind("[")
            close_idx = text.find("]", open_idx) if open_idx != -1 else -1
            if open_idx != -1 and close_idx == -1:
                j = i + 1
                while j < len(runs) and "]" not in runs[j].text:
                    runs[i].text += runs[j].text
                    runs[j].text = ""
                    j += 1
                if j < len(runs) and "]" in runs[j].text:
                    end_pos = runs[j].text.find("]") + 1
                    runs[i].text += runs[j].text[:end_pos]
                    runs[j].text = runs[j].text[end_pos:]
            else:
                i += 1

        for run in runs:
            if "[" in run.text and "]" in run.text:
                run.text = re.sub(
                    r"\[([^\[\]]+)\]",
                    lambda m: f"{{{{ {normalize_key(m.group(1))} }}}}",
                    run.text,
                )

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def sanitize_filename(name: str) -> str:
    """Hapus karakter yang dilarang sistem operasi pada nama file."""
    cleaned = re.sub(r'[\\/*?:"<>|]', "_", name).strip()
    return cleaned if cleaned else "surat_tanpa_nama"


def build_filename(pattern: str, row_dict: dict, index: int) -> str:
    """Ganti pola nama file seperti [nama_pt]_surat menjadi nama file asli."""
    result = pattern
    for col_name, val in row_dict.items():
        result = re.sub(
            rf"\[\s*{re.escape(str(col_name))}\s*\]",
            str(val),
            result,
            flags=re.IGNORECASE,
        )
    if result == pattern and "[" not in pattern:
        result = f"{pattern}_{index + 1}"
    return sanitize_filename(result)


def convert_folder_to_pdf(docx_dir: str, pdf_dir: str, docx_paths: list[str]):
    """Konversi semua file .docx ke .pdf menggunakan LibreOffice atau MS Word."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", pdf_dir, *docx_paths],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        return

    from docx2pdf import convert

    convert(docx_dir, pdf_dir)


# --- TAMPILAN ANTARMUKA (UI) ---
if os.path.exists(HEADER_IMAGE):
    st.image(HEADER_IMAGE, use_container_width=True)
else:
    st.title("🍌 Pisang Goreng Project")

st.markdown(
    "<p style='text-align: center; font-size: 1.05rem; margin-top: -0.5rem;'>"
    "Halow! ini Aplikasi <i>auto mail-merge</i> untuk membuat puluhan hingga ratusan surat sekaligus"
    "dari template Word dan database Excel. "
    "Mohon Perhatikan format penamaan kolom di Excel agar sesuai dengan kode di surat, contoh: [nama_pt], [nama_dir]. "
    "Thank you! - Aisha"
    "</p>",
    unsafe_allow_html=True,
)
st.divider()

# LANGKAH 1: UPLOAD FILE
st.subheader("1. Upload Template Surat & Database")
col1, col2 = st.columns(2)

with col1:
    template_file = st.file_uploader(
        "Upload Template Surat (.docx)",
        type=["docx"],
        help="Gunakan tanda kurung siku di surat, contoh: [nama_pt], [nama_dir]",
    )

with col2:
    db_file = st.file_uploader(
        "Upload Database (.xlsx / .csv)",
        type=["xlsx", "csv"],
        help="Pastikan nama kolom di baris pertama sama dengan kode di surat.",
    )

# PREVIEW & VALIDASI OTOMATIS
df = None
placeholders = []

if template_file:
    placeholders = extract_placeholders(template_file.getvalue())
    if placeholders:
        st.info(f"**Kode ditemukan di surat:** `{'`, `'.join(placeholders)}`")
    else:
        st.warning("Tidak ditemukan kode kurung siku seperti `[nama_pt]` di dalam surat.")

if db_file:
    if db_file.name.endswith(".csv"):
        df = pd.read_csv(db_file).fillna("")
    else:
        df = pd.read_excel(db_file).fillna("")

    st.caption(f"Preview Database ({len(df)} baris data ditemukan):")
    st.dataframe(df.head(5), use_container_width=True)

    if placeholders:
        db_cols_lower = {c.strip().lower() for c in df.columns}
        missing = [p for p in placeholders if p.lower() not in db_cols_lower]
        if missing:
            st.warning(
                f"⚠️ Kode berikut ada di surat tapi belum ada kolomnya di Excel: "
                f"`{'`, `'.join(missing)}`"
            )
        else:
            st.success("✅ Semua kode di surat cocok dengan kolom database!")

st.divider()

# LANGKAH 2: PENGATURAN FILE HASIL
st.subheader("2. Atur Nama File & Format Output")

filename_pattern = st.text_input(
    "Format Nama File Final",
    value="[nama_pt]_surat penawaran SLE",
    help="Gunakan nama kolom dalam kurung siku agar nama file otomatis menyesuaikan tiap penerima.",
)

output_format = st.radio(
    "Pilih Format Simpan:",
    options=["Word (.docx)", "PDF (.pdf)"],
    horizontal=True,
)

st.divider()

# LANGKAH 3: PROSES & DOWNLOAD
st.subheader("3. Generate & Download")

ready_to_merge = template_file is not None and df is not None and len(df) > 0

if st.button(
    "🚀 Proses & Siapkan Semua Surat (.ZIP)",
    type="primary",
    use_container_width=True,
    disabled=not ready_to_merge,
):
    with st.spinner(f"Sedang memproses {len(df)} surat..."):
        try:
            template_bytes = template_file.getvalue()
            prepared_template_stream = prepare_template_for_docxtpl(template_bytes)

            with tempfile.TemporaryDirectory() as tmpdir:
                docx_dir = os.path.join(tmpdir, "docx_out")
                pdf_dir = os.path.join(tmpdir, "pdf_out")
                os.makedirs(docx_dir, exist_ok=True)
                os.makedirs(pdf_dir, exist_ok=True)

                used_names = {}
                generated_docx_paths = []

                for idx, row in df.iterrows():
                    raw_row = {str(k).strip(): str(v) for k, v in row.items()}
                    context = {normalize_key(k): v for k, v in raw_row.items()}

                    base_name = build_filename(filename_pattern, raw_row, idx)
                    if base_name in used_names:
                        used_names[base_name] += 1
                        final_base = f"{base_name}_{used_names[base_name]}"
                    else:
                        used_names[base_name] = 1
                        final_base = base_name

                    prepared_template_stream.seek(0)
                    doc = DocxTemplate(prepared_template_stream)
                    doc.render(context)

                    out_docx = os.path.join(docx_dir, f"{final_base}.docx")
                    doc.save(out_docx)
                    generated_docx_paths.append(out_docx)

                if output_format == "PDF (.pdf)":
                    convert_folder_to_pdf(docx_dir, pdf_dir, generated_docx_paths)
                    final_folder = pdf_dir
                else:
                    final_folder = docx_dir

                zip_buffer = io.BytesIO()
                with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                    for file_path in sorted(Path(final_folder).iterdir()):
                        zf.write(file_path, arcname=file_path.name)
                zip_buffer.seek(0)

            st.success(f"Selesai! {len(df)} surat berhasil dibuat.")
            st.download_button(
                label=f"⬇️ Download Semua Surat ({len(df)} File .ZIP)",
                data=zip_buffer,
                file_name="Hasil_Surat_Pisang_Goreng_Project.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True,
            )

        except Exception as e:
            st.error(
                f"Terjadi kendala saat memproses surat: {e}\n\n"
                "Catatan: Jika memilih output PDF, pastikan Microsoft Word (Windows/Mac) "
                "atau LibreOffice sudah terinstal di komputer/server."
            )
