import streamlit as st
import pandas as pd
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn
from google import genai
from google.genai import types
import io
import json
import os

# Konfigurasi Halaman Streamlit
st.set_page_config(page_title="Generator Kartu Soal AI", layout="wide")

st.title("✨ Generator Kartu Soal Otomatis Berbasis AI")
st.write("Upload file Excel Kisi-kisi dan Word Soal Anda, AI Gemini akan menyusun Kartu Soal siap cetak.")

# --- FUNGSI GENERATE TEMPLATE OTOMATIS (PENGAMAN) ---
def generate_excel_template():
    """Membuat file excel template instan di memori"""
    kolom = [
        'NO', 'CAPAIAN PEMBELAJARAN (CP)', 'TUJUAN PEMBELAJARAN (TP)', 
        'MATERI', 'INDIKATOR SOAL', 'LEVEL KOGNITIF', 'BENTUK SOAL', 
        'NO SOAL', 'SKOR', 'KUNCI JAWABAN'
    ]
    # Beri 1 baris contoh kosong/dummy
    data = [{k: "" for k in kolom}]
    data[0]['NO'] = 1
    data[0]['MATERI'] = "Contoh: Jaringan Komputer"
    data[0]['NO SOAL'] = 1
    
    df = pd.DataFrame(data)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Kisi-kisi')
    buffer.seek(0)
    return buffer

def generate_word_template():
    """Membuat file word template instan di memori"""
    doc = Document()
    doc.add_heading('TEMPLATE DOKUMEN BANK SOAL', level=1)
    doc.add_paragraph("Petunjuk: Tuliskan soal Anda di bawah ini secara berurutan. Anda tidak perlu menggunakan format kaku, cukup pastikan nomor soal tertulis jelas agar AI mudah menjodohkannya.")
    doc.add_paragraph("\n")
    
    doc.add_heading('Soal 1', level=2)
    doc.add_paragraph("Berikut ini yang merupakan komponen perangkat keras (hardware) komputer adalah...\nA. Operating System\nB. Central Processing Unit (CPU)\nC. Microsoft Office\nD. Web Browser")
    
    doc.add_heading('Soal 2', level=2)
    doc.add_paragraph("Jelaskan perbedaan utama antara LAN dan WAN!")
    
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# --- FUNGSI FORMATTING WORD ---
def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=120, bottom=120, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def proses_dengan_gemini(api_key, kisi_kisi_text, soal_text):
    try:
        client = genai.Client(api_key=api_key)
        prompt = f"""
        Anda adalah seorang pakar evaluasi pembelajaran dan Kurikulum Merdeka.
        Jodohkan butir soal dari Word ke kisi-kisi Excel yang sesuai.
        Untuk kolom "level", klasifikasikan ke: L1 (Mengingat/C1 atau Memahami/C2), L2 (Mengaplikasikan/C3), atau L3 (Menganalisis/C4, Mengevaluasi/C5, Mengkreasi/C6).
        Format level wajib: "LX (Nama Kemampuan/CX)"
        
        DATA KISI-KISI:
        {kisi_kisi_text}
        
        KUMPULAN SOAL:
        {soal_text}
        
        Berikan output HARUS JSON array of objek:
        [
          {{"no_urut": 1, "cp": "..", "tp": "..", "materi": "..", "indikator": "..", "level": "L3 (Menganalisis/C4)", "bentuk": "Pilihan Ganda", "no_soal": 1, "skor": 2, "kunci": "A", "butir_soal": ".."}}
        ]
        """
        response = client.models.generate_content(
            model='gemini-2.5-flash',
            contents=prompt,
            config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.2)
        )
        return json.loads(response.text)
    except Exception as e:
        st.error(f"Gagal menghubungi Gemini API: {e}")
        return None

def buat_docx(kartu_soal_list, iden):
    doc = Document()
    for idx, kartu in enumerate(kartu_soal_list):
        p_judul = doc.add_paragraph()
        p_judul.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_judul = p_judul.add_run('KARTU SOAL ASESMEN SUMATIF')
        run_judul.font.bold = True
        
        table_id = doc.add_table(rows=3, cols=6)
        table_id.style = 'Normal Table'
        id_data = [
            ["Satuan Pendidikan", ":", iden['satuan_pendidikan'], "Kurikulum", ":", "Kurikulum Merdeka"],
            ["Mata Pelajaran", ":", iden['mata_pelajaran'], "Tahun Ajaran", ":", iden['tahun_ajaran']],
            ["Kelas / Semester", ":", iden['kelas_semester'], "Penyusun", ":", iden['penyusun']]
        ]
        for r_idx, row_data in enumerate(id_data):
            for c_idx, text in enumerate(row_data):
                table_id.rows[r_idx].cells[c_idx].text = str(text)
                
        doc.add_paragraph()
        table_main = doc.add_table(rows=8, cols=4)
        table_main.style = 'Table Grid'
        
        table_main.rows[0].cells[0].text = "Capaian Pembelajaran"
        table_main.rows[0].cells[1].merge(table_main.rows[0].cells[2]).merge(table_main.rows[0].cells[3]).text = str(kartu['cp'])
        table_main.rows[1].cells[0].text = "Tujuan Pembelajaran"
        table_main.rows[1].cells[1].merge(table_main.rows[1].cells[2]).merge(table_main.rows[1].cells[3]).text = str(kartu['tp'])
        table_main.rows[2].cells[0].text = "Materi Pembelajaran"
        table_main.rows[2].cells[1].merge(table_main.rows[2].cells[2]).merge(table_main.rows[2].cells[3]).text = str(kartu['materi'])
        table_main.rows[3].cells[0].text = "Indikator Soal"
        table_main.rows[3].cells[1].merge(table_main.rows[3].cells[2]).merge(table_main.rows[3].cells[3]).text = str(kartu['indikator'])
        
        headers = ["Level Kognitif", "Bentuk Soal", "Nomor Soal", "Skor"]
        for i, h_text in enumerate(headers):
            table_main.rows[4].cells[i].text = h_text
            set_cell_background(table_main.rows[4].cells[i], "F2F2F2")
            
        table_main.rows[5].cells[0].text = str(kartu['level'])
        table_main.rows[5].cells[1].text = str(kartu['bentuk'])
        table_main.rows[5].cells[2].text = str(kartu['no_soal'])
        table_main.rows[5].cells[3].text = str(kartu['skor'])
        
        table_main.rows[6].cells[0].merge(table_main.rows[6].cells[1]).merge(table_main.rows[6].cells[2]).merge(table_main.rows[6].cells[3]).text = "RUMUSAN BUTIR SOAL:"
        set_cell_background(table_main.rows[6].cells[0], "F2F2F2")
        
        table_main.rows[7].cells[0].merge(table_main.rows[7].cells[1]).merge(table_main.rows[7].cells[2]).merge(table_main.rows[7].cells[3]).text = str(kartu['butir_soal'])
        
        row_kunci = table_main.add_row()
        row_kunci.cells[0].text = "KUNCI JAWABAN"
        set_cell_background(row_kunci.cells[0], "F2F2F2")
        row_kunci.cells[1].merge(row_kunci.cells[2]).merge(row_kunci.cells[3]).text = str(kartu['kunci'])
        
        for r in table_main.rows:
            for cell in r.cells:
                set_cell_margins(cell)
                
        if idx < len(kartu_soal_list) - 1:
            doc.add_page_break()
            
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# --- TAMPILAN SIDEBAR INPUT & TEMPLATE DOWLOAD ---
with st.sidebar:
    st.header("📥 Download Template")
    st.write("Silakan unduh format di bawah ini agar data Anda terbaca sempurna oleh AI:")
    
    # Tombol Unduh Template Excel
    excel_tpl = generate_excel_template()
    st.download_button(
        label="📊 Download Template Kisi-kisi (Excel)",
        data=excel_tpl,
        file_name="Template_Kisi_Kisi.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    
    # Tombol Unduh Template Word
    word_tpl = generate_word_template()
    st.download_button(
        label="📄 Download Template Soal (Word)",
        data=word_tpl,
        file_name="Template_Dokumen_Soal.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    
    st.markdown("---")
    st.header("📋 Identitas Ujian")
    api_key = st.text_input("Gemini API Key", type="password", help="Dapatkan gratis di Google AI Studio")
    satuan_pendidikan = st.text_input("Satuan Pendidikan", "SMA NEGERI REKAP")
    mata_pelajaran = st.text_input("Mata Pelajaran")
    kelas_semester = st.text_input("Kelas / Semester")
    tahun_ajaran = st.text_input("Tahun Ajaran", "2025/2026")
    penyusun = st.text_input("Nama Guru Penyusun")

# --- TAMPILAN UTAMA ---
col1, col2 = st.columns(2)
with col1:
    file_excel = st.file_uploader("1. Unggah Kisi-kisi (Excel)", type=["xlsx"])
with col2:
    file_word = st.file_uploader("2. Unggah Kumpulan Soal (Word)", type=["docx"])

if st.button("🚀 Proses & Generate Kartu Soal", type="primary"):
    if not api_key:
        st.warning("Masukkan Gemini API Key terlebih dahulu di sidebar kiri!")
    elif file_excel and file_word:
        with st.spinner("AI Gemini sedang menganalisis dan menjodohkan data..."):
            try:
                df = pd.read_excel(file_excel)
                df.dropna(how='all', inplace=True)
                kisi_text = df.to_string()
                
                doc = Document(file_word)
                soal_text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
                
                hasil_ai = proses_dengan_gemini(api_key, kisi_text, soal_text)
                
                if hasil_ai:
                    st.session_state['hasil_ai'] = hasil_ai
                    st.success("Berhasil diproses oleh AI!")
            except Exception as e:
                st.error(f"Terjadi kesalahan: {e}")

# Tampilkan Hasil dan Tombol Download jika data sudah ada
if 'hasil_ai' in st.session_state:
    identitas_dict = {
        'satuan_pendidikan': satuan_pendidikan, 'mata_pelajaran': mata_pelajaran,
        'kelas_semester': kelas_semester, 'tahun_ajaran': tahun_ajaran, 'penyusun': penyusun
    }
    
    # Tombol Download Word Hasil
    docx_buffer = buat_docx(st.session_state['hasil_ai'], identitas_dict)
    st.download_button(
        label="📥 Download Hasil Kartu Soal (Word .docx)",
        data=docx_buffer,
        file_name="Hasil_Kartu_Soal_AI.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
    
    # Preview di Web
    st.write("### Preview Kartu Soal:")
    for kartu in st.session_state['hasil_ai']:
        with st.expander(f"Nomor Soal {kartu['no_soal']} - {kartu['materi']}"):
            st.write(f"**CP:** {kartu['cp']}")
            st.write(f"**Indikator:** {kartu['indikator']}")
            st.write(f"**Level Kognitif:** {kartu['level']}")
            st.info(f"**Butir Soal:**\n{kartu['butir_soal']}")
            st.success(f"**Kunci Jawaban:** {kartu['kunci']}")
