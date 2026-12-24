import io
import os
import re
import tempfile
import streamlit as st
import pypdf
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# =========================================================
# AÇIK YEŞİL FORMAT SABİTLERİ
# =========================================================
GREEN_BORDER = "2E7D32"
GREEN_HEADER_BG = "E8F5E9"
GREEN_TEXT = RGBColor(0x1B, 0x5E, 0x20)
DARK_TEXT = RGBColor(0x1F, 0x29, 0x37)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=80, bottom=80, left=130, right=130):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    )
    tcPr.append(tcMar)


def set_table_borders(table, color=GREEN_BORDER, sz="6", val="single"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_table_fixed_width(table, width_dxa: int):
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{width_dxa}" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def set_section_columns(section, num_cols=2, space_dxa=341, sep=True):
    sectPr = section._sectPr
    for el in sectPr.findall(qn("w:cols")):
        sectPr.remove(el)
    cols = OxmlElement("w:cols")
    cols.set(qn("w:num"), str(num_cols))
    cols.set(qn("w:space"), str(space_dxa))
    cols.set(qn("w:equalWidth"), "1")
    if sep and num_cols > 1:
        cols.set(qn("w:sep"), "1")
    sectPr.append(cols)


def add_header_box(doc, text: str, width_dxa=5215):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_fixed_width(tbl, width_dxa)
    set_table_borders(tbl, color=GREEN_BORDER, sz="8")
    row = tbl.rows[0]
    set_row_cant_split(row)
    cell = row.cells[0]
    cell.width = width_dxa
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    set_cell_shading(cell, GREEN_HEADER_BG)
    set_cell_margins(cell, top=75, bottom=75, left=130, right=130)
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(text)
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(10.5)
    run.font.color.rgb = GREEN_TEXT
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_question_box(doc, block: str, width_dxa=5215):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_fixed_width(tbl, width_dxa)
    set_table_borders(tbl, color=GREEN_BORDER, sz="6")
    row = tbl.rows[0]
    set_row_cant_split(row)
    cell = row.cells[0]
    cell.width = width_dxa
    set_cell_shading(cell, "FFFFFF")
    set_cell_margins(cell, top=85, bottom=85, left=130, right=130)
    lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2 if idx < len(lines) - 1 else 0)
        p.paragraph_format.line_spacing = 1.15
        run = p.add_run(line)
        run.font.name = "Calibri"
        run.font.size = Pt(9.5)
        if line.startswith(("Çözüm:", "Cevap:")):
            run.bold = True
            run.font.color.rgb = GREEN_TEXT
        else:
            run.font.color.rgb = DARK_TEXT
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(5)


# =========================================================
# PDF KONU TARAMA VE AYIKLAMA
# =========================================================
KNOWN_TOPICS = [
    "SÖZCÜKTE ANLAM",
    "CÜMLEDE ANLAM",
    "PARAGRAFTA ANLAM",
    "SES BİLGİSİ",
    "SÖZCÜKTE YAPI",
    "YAZIM KURALLARI",
    "NOKTALAMA İŞARETLERİ",
    "İSİM SOYLU SÖZCÜKLER",
    "FİİLLER",
    "TAMLAMALAR",
    "CÜMLENİN ÖGELERİ",
    "CÜMLE TÜRLERİ",
    "ANLATIM BOZUKLUKLARI",
]


def normalize_tr(s: str) -> str:
    return (
        s.upper()
        .replace("İ", "I")
        .replace("I", "I")
        .replace("Ş", "S")
        .replace("Ğ", "G")
        .replace("Ü", "U")
        .replace("Ö", "O")
        .replace("Ç", "C")
    )


def detect_topics_in_pdf(pdf_bytes: bytes) -> dict:
    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    found = {t: [] for t in KNOWN_TOPICS}
    for idx, page in enumerate(reader.pages):
        txt = page.extract_text() or ""
        norm = normalize_tr(txt)
        # Cevap anahtarı sayfalarını atla
        if "CEVAP ANAHTARI" in norm and len(norm) < 2500:
            continue
        for topic in KNOWN_TOPICS:
            if normalize_tr(topic) in norm:
                found[topic].append(idx)
    return {k: v for k, v in found.items() if v}


def parse_answer_key_for_topic(pdf_bytes: bytes, topic: str) -> dict:
    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    target = normalize_tr(topic)
    result = {}
    for page in reader.pages:
        txt = page.extract_text() or ""
        if target in normalize_tr(txt) and "TEST" in normalize_tr(txt):
            lines = [ln.strip() for ln in txt.splitlines() if ln.strip()]
            for i, ln in enumerate(lines):
                m = re.match(r"^(\d+)\.\s*TEST\s+(.+)$", ln, re.IGNORECASE)
                if m:
                    t_label = f"TEST {m.group(1)}"
                    tokens = re.findall(r" [A-E] ", m.group(2).upper())
                    if tokens:
                        result[t_label] = tokens
    return result


def split_into_question_blocks(page_texts: list) -> list:
    full_text = "\n".join(page_texts)
    # Sayfa numarası ve üst/alt bilgi satırlarını temizle
    cleaned = []
    for ln in full_text.splitlines():
        s = ln.strip()
        if not s or re.fullmatch(r"\d+(\s*PB)?", s):
            continue
        cleaned.append(s)
    joined = "\n".join(cleaned)
    parts = re.split(r"(?m)(?=^\d{1,2}\.\s+)", joined)
    blocks = [p.strip() for p in parts if re.match(r"^\d{1,2}\.\s+", p.strip())]
    return blocks



def build_topic_docx(pdf_bytes: bytes, topic: str, page_indices: list) -> bytes:
    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    pages_txt = [reader.pages[i].extract_text() or "" for i in page_indices]
    blocks = split_into_question_blocks(pages_txt)
    answers_by_test = parse_answer_key_for_topic(pdf_bytes, topic)

    doc = docx.Document()
    sec0 = doc.sections[0]
    sec0.page_width = Cm(21.0)
    sec0.page_height = Cm(29.7)
    sec0.top_margin = Cm(1.0)
    sec0.bottom_margin = Cm(1.0)
    sec0.left_margin = Cm(1.0)
    sec0.right_margin = Cm(1.0)
    set_section_columns(sec0, num_cols=2, space_dxa=341, sep=True)

    add_header_box(doc, f"TYT TÜRKÇE — {topic} (TEST 0–TEST 4)")
    for b in blocks:
        add_question_box(doc, b)

    # Son sayfa: Tek sütun 6 sütunlu cevap anahtarı
    sec_ans = doc.add_section()
    sec_ans.page_width = Cm(21.0)
    sec_ans.page_height = Cm(29.7)
    sec_ans.top_margin = Cm(1.0)
    sec_ans.bottom_margin = Cm(1.0)
    sec_ans.left_margin = Cm(1.0)
    sec_ans.right_margin = Cm(1.0)
    set_section_columns(sec_ans, num_cols=1, space_dxa=0, sep=False)

    total_w = 10771
    add_header_box(doc, f"{topic} — CEVAP ANAHTARI", width_dxa=total_w)
    if not answers_by_test:
        answers_by_test = {"TEST 1": [], "TEST 2": [], "TEST 3": [], "TEST 4": []}

    for t_name, ans_list in answers_by_test.items():
        cols = 6
        rows_needed = max(1, (len(ans_list) + cols - 1) // cols)
        tbl = doc.add_table(rows=rows_needed * 2, cols=cols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_fixed_width(tbl, total_w)
        set_table_borders(tbl, color=GREEN_BORDER, sz="6")
        col_w = total_w // cols
        for r in range(rows_needed):
            hdr_row = tbl.rows[r * 2]
            val_row = tbl.rows[r * 2 + 1]
            set_row_cant_split(hdr_row)
            set_row_cant_split(val_row)
            for c in range(cols):
                q_idx = r * cols + c
                hc, vc = hdr_row.cells[c], val_row.cells[c]
                hc.width = vc.width = col_w
                set_cell_shading(hc, GREEN_HEADER_BG)
                set_cell_shading(vc, "FFFFFF")
                set_cell_margins(hc, top=45, bottom=45, left=60, right=60)
                set_cell_margins(vc, top=45, bottom=45, left=60, right=60)
                hp, vp = hc.paragraphs[0], vc.paragraphs[0]
                hp.alignment = vp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if q_idx < len(ans_list):
                    hr = hp.add_run(f"{t_name} · {q_idx + 1}. Soru")
                    hr.bold = True
                    hr.font.size = Pt(8.5)
                    hr.font.color.rgb = GREEN_TEXT
                    vr = vp.add_run(ans_list[q_idx])
                    vr.bold = True
                    vr.font.size = Pt(9.5)
                    vr.font.color.rgb = DARK_TEXT
                else:
                    hp.add_run("-")
                    vp.add_run("-")
        doc.add_paragraph().paragraph_format.space_after = Pt(6)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# =========================================================
# STREAMLIT ARAYÜZÜ
# =========================================================
st.set_page_config(page_title="PDF -> Açık Yeşil Word Üretici", layout="wide")
st.title("PDF Yükle → Konu Seç → Açık Yeşil Word (.docx) İndir")

uploaded_pdf = st.file_uploader("PDF dosyasını seçin ve yükleyin", type=["pdf"])

if uploaded_pdf is not None:
    pdf_bytes = uploaded_pdf.getvalue()
    topics_map = detect_topics_in_pdf(pdf_bytes)

    if not topics_map:
        st.warning("PDF içinde tanımlı konu başlığı bulunamadı.")
    else:
        selected_topic = st.selectbox("Konu seçin", list(topics_map.keys()))
        pages = topics_map[selected_topic]
        st.info(f"Seçilen konu: **{selected_topic}** ({len(pages)} sayfa eşleşti)")

        if st.button("Word Belgesi Oluştur", type="primary"):
            with st.spinner("Word belgesi hazırlanıyor..."):
                docx_bytes = build_topic_docx(pdf_bytes, selected_topic, pages)
                safe_name = re.sub(r"[^A-Za-z0-9_]+", "_", normalize_tr(selected_topic))
                st.download_button(
                    label=f"{safe_name}_AcikYesil.docx İndir",
                    data=docx_bytes,
                    file_name=f"{safe_name}_AcikYesil.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                )
