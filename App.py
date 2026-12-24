import io
import re
import fitz  # PyMuPDF
import streamlit as st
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
    table = str.maketrans({
        "İ": "I", "I": "I", "ı": "I",
        "Ş": "S", "ş": "S",
        "Ğ": "G", "ğ": "G",
        "Ü": "U", "ü": "U",
        "Ö": "O", "ö": "O",
        "Ç": "C", "ç": "C",
    })
    return s.translate(table).upper()


# =========================================================
# WORD (DOCX) YARDIMCI FONKSİYONLARI
# =========================================================
def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_width_dxa(cell, width_dxa: int):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcW")):
        tcPr.remove(old)
    tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{width_dxa}" w:type="dxa"/>'))


def set_cell_margins(cell, top=80, bottom=80, left=130, right=130):
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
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
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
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
    for tag in ("w:tblW", "w:tblLayout"):
        for old in tblPr.findall(qn(tag)):
            tblPr.remove(old)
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
    set_cell_width_dxa(cell, width_dxa)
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
    set_cell_width_dxa(cell, width_dxa)
    set_cell_shading(cell, "FFFFFF")
    set_cell_margins(cell, top=80, bottom=80, left=120, right=120)

    lines = [ln.strip() for ln in block.splitlines() if ln.strip()]
    for idx, line in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2 if idx < len(lines) - 1 else 0)
        p.paragraph_format.line_spacing = 1.12
        run = p.add_run(line)
        run.font.name = "Calibri"
        run.font.size = Pt(9.0)
        norm_ln = normalize_tr(line)
        if norm_ln.startswith(("COZUM:", "CEVAP:")):
            run.bold = True
            run.font.color.rgb = GREEN_TEXT
        else:
            run.font.color.rgb = DARK_TEXT

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


# =========================================================
# İKİ SÜTUNLU PDF OKUMA VE AYIKLAMA (PyMuPDF)
# =========================================================
def extract_two_column_text(page: fitz.Page) -> str:
    rect = page.rect
    mid_x = rect.width * 0.5
    top_cut = rect.height * 0.065
    bot_cut = rect.height * 0.945

    blocks = page.get_text("blocks")
    left_col, right_col = [], []

    for b in blocks:
        x0, y0, x1, y1, txt, *_ = b
        if not txt or not txt.strip():
            continue
        if y1 < top_cut or y0 > bot_cut:
            continue
        center_x = (x0 + x1) / 2.0
        if (x1 - x0) > rect.width * 0.68 or center_x < mid_x:
            left_col.append((y0, x0, txt.strip()))
        else:
            right_col.append((y0, x0, txt.strip()))

    left_col.sort(key=lambda item: (round(item[0], 1), item[1]))
    right_col.sort(key=lambda item: (round(item[0], 1), item[1]))
    return "\n".join([t for _, _, t in left_col] + [t for _, _, t in right_col])


def is_skip_page(norm_text: str) -> bool:
    skip_markers = (
        "ICINDEKILER",
        "SORU DAGILIM TABLOSU",
        "CEVAP ANAHTARI",
        "ISTIKLAL MARSI",
        "GENCLIGE HITABE",
        "ON SOZ",
    )
    return any(m in norm_text for m in skip_markers)


def detect_topics_in_pdf(pdf_bytes: bytes) -> dict:
    doc_pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    norm_topics = {t: normalize_tr(t) for t in KNOWN_TOPICS}
    found = {t: [] for t in KNOWN_TOPICS}

    for idx, page in enumerate(doc_pdf):
        full_norm = normalize_tr(page.get_text("text") or "")
        if is_skip_page(full_norm):
            continue

        header_clip = fitz.Rect(0, 0, page.rect.width, page.rect.height * 0.12)
        header_norm = normalize_tr(page.get_text("text", clip=header_clip) or "")

        matched_header = [t for t, nt in norm_topics.items() if nt in header_norm]
        if matched_header:
            for t in matched_header:
                found[t].append(idx)
            continue

        footer_clip = fitz.Rect(0, page.rect.height * 0.90, page.rect.width, page.rect.height)
        footer_norm = normalize_tr(page.get_text("text", clip=footer_clip) or "")
        for t, nt in norm_topics.items():
            if nt in footer_norm:
                found[t].append(idx)

    doc_pdf.close()
    return {k: v for k, v in found.items() if v}


def parse_answer_key_for_topic(pdf_bytes: bytes, topic: str) -> dict:
    doc_pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    target = normalize_tr(topic)
    result = {}

    for page in doc_pdf:
        raw = page.get_text("text") or ""
        norm_page = normalize_tr(raw)
        if "CEVAP ANAHTARI" not in norm_page or target not in norm_page:
            continue

        lines = [ln.strip() for ln in raw.splitlines() if ln.strip()]
        in_target = False
        for ln in lines:
            norm_ln = normalize_tr(ln)
            if target in norm_ln:
                in_target = True
                continue
            if in_target and any(
                normalize_tr(other) in norm_ln for other in KNOWN_TOPICS if other != topic
            ):
                break
            if not in_target:
                continue

            m = re.match(r"^(\d+\.\s*TEST(?:\s*-\s*[AB])?)\s+(.+)$", norm_ln)
            if m:
                label = re.sub(r"\s+", " ", m.group(1)).strip()
                answers = re.findall(r"\b[A-E]\b", m.group(2))
                if answers:
                    result[label] = answers

    doc_pdf.close()
    return result


def split_page_into_sections_and_questions(doc_pdf: fitz.Document, page_indices: list) -> list:
    items = []
    current_label = None

    for p_idx in page_indices:
        page = doc_pdf[p_idx]
        header_clip = fitz.Rect(0, 0, page.rect.width, page.rect.height * 0.11)
        header_raw = normalize_tr(page.get_text("text", clip=header_clip) or "")

        if "COZUMLU" in header_raw:
            sec_label = "ÇÖZÜMLÜ SORULAR (TEST 0)"
        else:
            m_test = re.search(r"(\d)\s*(?:\.\s*)?TEST(?:\s*-\s*([AB]))?", header_raw)
            if m_test:
                suffix = f" - {m_test.group(2)}" if m_test.group(2) else ""
                sec_label = f"TEST {m_test.group(1)}{suffix}"
            else:
                sec_label = current_label or "SORULAR"

        if sec_label != current_label:
            items.append(("header", sec_label))
            current_label = sec_label

        col_text = extract_two_column_text(page)
        cleaned_lines = []
        for ln in col_text.splitlines():
            s = ln.strip()
            if not s or s.lower() == "notlarım":
                continue
            if re.fullmatch(r"\d+(\s*PB)?", s):
                continue
            cleaned_lines.append(s)

        joined = "\n".join(cleaned_lines)
        parts = re.split(r"(?m)(?=^\d{1,2}\.\s+)", joined)
        for p in parts:
            block = p.strip()
            if re.match(r"^\d{1,2}\.\s+", block):
                items.append(("question", block))

    return items


def build_topic_docx(pdf_bytes: bytes, topic: str, page_indices: list) -> bytes:
    doc_pdf = fitz.open(stream=pdf_bytes, filetype="pdf")
    items = split_page_into_sections_and_questions(doc_pdf, page_indices)
    doc_pdf.close()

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

    add_header_box(doc, f"TYT TÜRKÇE — {topic}")
    for kind, content in items:
        if kind == "header":
            add_header_box(doc, f"{topic} · {content}")
        else:
            add_question_box(doc, content)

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

    if answers_by_test:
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
                    set_cell_width_dxa(hc, col_w)
                    set_cell_width_dxa(vc, col_w)
                    set_cell_shading(hc, GREEN_HEADER_BG)
                    set_cell_shading(vc, "FFFFFF")
                    set_cell_margins(hc, top=45, bottom=45, left=60, right=60)
                    set_cell_margins(vc, top=45, bottom=45, left=60, right=60)
                    hp, vp = hc.paragraphs[0], vc.paragraphs[0]
                    hp.alignment = vp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    hp.paragraph_format.space_after = Pt(0)
                    vp.paragraph_format.space_after = Pt(0)
                    if q_idx < len(ans_list):
                        hr = hp.add_run(f"{t_name} · {q_idx + 1}. Soru")
                        hr.bold = True
                        hr.font.name = "Calibri"
                        hr.font.size = Pt(8.5)
                        hr.font.color.rgb = GREEN_TEXT
                        vr = vp.add_run(ans_list[q_idx])
                        vr.bold = True
                        vr.font.name = "Calibri"
                        vr.font.size = Pt(9.5)
                        vr.font.color.rgb = DARK_TEXT
                    else:
                        hp.add_run("-")
                        vp.add_run("-")
            doc.add_paragraph().paragraph_format.space_after = Pt(6)
    else:
        p = doc.add_paragraph("Bu konu için PDF sonunda otomatik cevap anahtarı eşleşmedi.")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# =========================================================
# STREAMLIT ARAYÜZÜ
# =========================================================
st.set_page_config(page_title="PDF → Açık Yeşil Word Üretici", layout="wide")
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
        st.info(
            f"Seçilen konu: **{selected_topic}** — "
            f"{len(pages)} sayfa (PDF sayfa no: {pages[0] + 1}–{pages[-1] + 1})"
        )

        if st.button("Word Belgesi Oluştur", type="primary"):
            with st.spinner("İki sütunlu sorular ve cevap anahtarı hazırlanıyor..."):
                docx_bytes = build_topic_docx(pdf_bytes, selected_topic, pages)
                safe_name = re.sub(r"[^A-Za-z0-9_]+", "_", normalize_tr(selected_topic)).strip("_")
                st.session_state["ready_docx"] = docx_bytes
                st.session_state["ready_name"] = f"{safe_name}_AcikYesil.docx"

        if "ready_docx" in st.session_state:
            st.download_button(
                label=f"{st.session_state['ready_name']} İndir",
                data=st.session_state["ready_docx"],
                file_name=st.session_state["ready_name"],
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
