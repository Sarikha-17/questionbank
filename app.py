import streamlit as st
import re, random
from io import BytesIO
from copy import deepcopy
from collections import defaultdict
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
import zipfile

# -----------------------
# Regex Patterns
# -----------------------
NUM_PREFIX_RE = re.compile(r'^\s*(\d+)\s*[\.\)]?') 
BLOOM_RE = re.compile(r'K\s*([1-6])', re.I)
CO_STRICT_RE = re.compile(r'(CO[1-6])[:\-\s]+(.*?)(?=CO[1-6]|$)', re.I | re.DOTALL)

# -----------------------
# Helper Functions
# -----------------------
def clean_xml_for_images(element):
    for drawing in element.xpath(".//*[local-name()='drawing']"):
        p = drawing.getparent()
        if p is not None: p.remove(drawing)

def replace_cell_with_cell(target_cell, src_cell):
    t_tc, s_tc = target_cell._tc, deepcopy(src_cell._tc)
    clean_xml_for_images(s_tc)
    for child in list(t_tc):
        if child.tag != qn('w:tcPr'): t_tc.remove(child)
    for child in list(s_tc):
        if child.tag != qn('w:tcPr'): t_tc.append(child)

def extract_images_from_cell(cell):
    images = []
    for blip in cell._element.xpath(".//*[local-name()='blip']"):
        rId = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
        if rId:
            try:
                part = cell.part.related_parts[rId]
                images.append(BytesIO(part.blob))
            except Exception: pass
    return images

def extract_month_only(full_header):
    match = re.search(r'^(.*?)(?=\s+REGULAR|\s+ARREAR|\s+EXAMINATIONS)', full_header, re.I)
    return match.group(1).strip() if match else "APR/MAY"

# -----------------------
# Logic: Data Extraction
# -----------------------
def extract_bank_data(uploaded_file):
    doc = Document(BytesIO(uploaded_file.read()))
    questions = []
    co_map = {} 
    header_info = {
        "reg": "2021", 
        "branch": "Common", 
        "semester": "", 
        "course_code": "COURSE", 
        "course_title": "", 
        "exam_month": "APR/MAY", 
        "degree": "B.E",
        "full_course_info": "",
        "common": ""
    }
    
    def find_cos_in_text(text):
        matches = CO_STRICT_RE.finditer(text)
        for m in matches:
            co_id = m.group(1).upper().strip()
            co_desc = re.sub(r'\s+', ' ', m.group(2)).strip()
            co_map[co_id] = co_desc

    # Scan Paragraphs for Header Info
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for i, text in enumerate(paras):
        u_text = text.upper()
        find_cos_in_text(text)
        
        if "REGULATION" in u_text or "REG " in u_text:
            m = re.search(r'(\d{4,})', text)
            if m: header_info["reg"] = m.group(1)
        
        elif "EXAMINATIONS" in u_text: 
            header_info["exam_month"] = extract_month_only(u_text)
            
        elif any(x in u_text for x in ["B.E", "B.TECH"]):
            header_info["degree"] = text
            # Logic: Branch name is usually the line after the Degree
            if i + 1 < len(paras) and "SEMESTER" not in paras[i+1].upper():
                header_info["branch"] = paras[i+1]
        
        elif "SEMESTER" in u_text:
            header_info["semester"] = text.replace("Semester", "").replace("semester", "").strip()
            # Fallback Logic: If branch not found after Degree, check line above Semester
            if header_info["branch"] == "Common" and i > 0:
                prev = paras[i-1].upper()
                if not any(x in prev for x in ["B.E", "B.TECH", "EXAMINATIONS"]):
                    header_info["branch"] = paras[i-1]

    # Scan Tables for Course Info and Questions
    for table in doc.tables:
        for i, row in enumerate(table.rows):
            cells_text = [c.text.strip() for c in row.cells]
            for txt in cells_text: find_cos_in_text(txt)

            if len(cells_text) < 2: continue
            row_blob = " ".join(cells_text).upper()
            
            if "COURSE CODE" in row_blob and i + 1 < len(table.rows):
                header_info["course_code"] = table.rows[i+1].cells[0].text.strip()
                header_info["course_title"] = table.rows[i+1].cells[1].text.strip()
                header_info["full_course_info"] = f"{header_info['course_code']} – {header_info['course_title']}"
            
            if len(cells_text) >= 4:
                tag_match = re.search(r'([1-5])\s*([ABC])', row_blob)
                if tag_match and "ANS" not in cells_text[0].upper():
                    tag = f"{tag_match.group(1)}{tag_match.group(2)}"
                    ans_text = ""
                    if i + 1 < len(table.rows):
                        next_row = table.rows[i+1].cells
                        if len(next_row) > 1 and "ANS" in next_row[0].text.upper():
                            ans_text = next_row[1].text.strip()
                    
                    questions.append({
                        "id": random.random(),
                        "tag": tag,
                        "bloom": f"K{BLOOM_RE.search(row_blob).group(1)}" if BLOOM_RE.search(row_blob) else "K1",
                        "q_cell": row.cells[1],
                        "ans_text": ans_text,
                        "images": extract_images_from_cell(row.cells[1])
                    })
    return questions, header_info, co_map

def get_tag_for_slot(slot_num, exam_type, unit_part_c):
    if exam_type == "CAT 1":
        if 1 <= slot_num <= 2: return "1A"
        if 3 <= slot_num <= 4: return "2A"
        if slot_num == 5:      return random.choice(["1A", "2A"])
        if 6 <= slot_num <= 7: return "1B"
        if 8 <= slot_num <= 9: return "2B"
        if 10 <= slot_num <= 11: return f"{unit_part_c}C"
    elif exam_type == "CAT 2":
        if 1 <= slot_num <= 2: return "3A"
        if 3 <= slot_num <= 4: return "4A"
        if slot_num == 5:      return random.choice(["3A", "4A"])
        if 6 <= slot_num <= 7: return "3B"
        if 8 <= slot_num <= 9: return "4B"
        if 10 <= slot_num <= 11: return f"{unit_part_c}C"
    elif exam_type == "EndSem":
        if 1 <= slot_num <= 10: return f"{(slot_num-1)//2 + 1}A"
        if 11 <= slot_num <= 20: return f"{(slot_num-11)//2 + 1}B"
        if 21 <= slot_num <= 22: return f"{unit_part_c}C"
    return None

# -----------------------
# Logic: Document Assembly
# -----------------------
def assemble_doc(template_bytes, selected_map, header_info, co_map, mode, qp_code):
    doc = Document(BytesIO(template_bytes))
    
    def process_container(container):
        for p in container.paragraphs:
            orig, mod = p.text, False
            u_orig = orig.upper()
            
            if "QUESTION PAPER CODE" in u_orig:
                orig = f"Question Paper Code : {qp_code}"; mod = True
            elif "EXAMINATIONS" in u_orig:
                cat = "ARREAR" if "ARREAR" in u_orig else "REGULAR"
                orig = f"{header_info['exam_month']} {cat} EXAMINATIONS"; mod = True
            elif "DEGREE" in u_orig:
                orig = re.sub(r'_+\s*Degree', header_info["degree"], orig, flags=re.I); mod = True
            elif "BRANCH NAME" in u_orig:
                orig = re.sub(r'_+\s*Branch\s*Name', header_info["branch"], orig, flags=re.I); mod = True
            elif "SEMESTER" in u_orig:
                orig = re.sub(r'_+\s*Semester', f"{header_info['semester']} Semester", orig, flags=re.I); mod = True
            elif "REGULATION" in u_orig:
                orig = re.sub(r'_{2,}', f"R{header_info['reg']}", orig); mod = True
            elif "COURSE CODE – COURSE TITLE" in u_orig:
                orig = orig.replace("Course Code – Course Title", header_info["full_course_info"]); mod = True
            elif "COMMON TO" in u_orig:
                orig = re.sub(r'\(Common to [_\s]*\)', f"(Common to {header_info['common']})", orig, flags=re.I); mod = True

            if mod:
                p.text = ""; run = p.add_run(re.sub(r'\s{2,}', ' ', orig))
                if "CO" not in orig: 
                    run.bold = True
                    p.alignment = 1

    process_container(doc)

    # Replace CO Table
    for table in doc.tables:
        for row in table.rows:
            raw_t = row.cells[0].text.strip().upper()
            co_match = re.match(r'^CO([1-6])', raw_t)
            if co_match:
                co_id = f"CO{co_match.group(1)}"
                desc = co_map.get(co_id, f"{co_id} description not found")
                main_cell = row.cells[0]
                for other in row.cells[1:]: main_cell = main_cell.merge(other)
                main_cell.text = f"{co_id}: {desc}"
                for p in main_cell.paragraphs:
                    for r in p.runs: r.font.size = Pt(10)
            else:
                for cell in row.cells: process_container(cell)

    # Fill Questions
    for (ti, ri), q in selected_map.items():
        if ti >= len(doc.tables) or ri >= len(doc.tables[ti].rows): continue
        cells = doc.tables[ti].rows[ri].cells
        if q == "TAG_NOT_FOUND":
            cells[1].text = "QUESTION NOT FOUND"; continue
        
        replace_cell_with_cell(cells[1], q["q_cell"])
        if q["images"]:
            for img in q["images"]:
                img.seek(0)
                cells[1].add_paragraph().add_run().add_picture(img, width=Inches(2.5))
        
        if mode == "Faculty" and q["ans_text"]:
            cells[1].add_paragraph().add_run(f"\nAns: {q['ans_text']}").bold = True
        
        cells[2].text = f"CO{q['tag'][0]}"
        if len(cells) > 3: cells[3].text = q["bloom"]

    buf = BytesIO(); doc.save(buf); return buf.getvalue()

# -----------------------
# Streamlit UI
# -----------------------
st.set_page_config("Smart QP Generator", layout="wide")
st.title("📑 Smart QP Generator")

if 's_zip_data' not in st.session_state: st.session_state.s_zip_data = None
if 'f_zip_data' not in st.session_state: st.session_state.f_zip_data = None

with st.sidebar:
    st.header("Upload Files")
    t_file = st.file_uploader("1. Template (.docx)", type="docx")
    b_file = st.file_uploader("2. Question Bank (.docx)", type="docx")
    st.divider()
    exam_mode = st.radio("3. Exam Mode", ["CAT 1", "CAT 2", "EndSem"])
    
    col_a, col_b = st.columns(2)
    with col_a:
        c1 = st.text_input("Set 1: Common to", "All")
        qp1 = st.text_input("Set 1: QP Code", "1001")
    with col_b:
        c2 = st.text_input("Set 2: Common to", "All")
        qp2 = st.text_input("Set 2: QP Code", "1002")

    u_opts = [1,2] if exam_mode=="CAT 1" else [3,4] if exam_mode=="CAT 2" else [1,2,3,4,5]
    pc1 = st.selectbox("Set 1 Part C Unit", u_opts)
    pc2 = st.selectbox("Set 2 Part C Unit", u_opts, index=len(u_opts)-1)

if st.button("🚀 Generate Papers"):
    if t_file and b_file:
        qs, h_info, co_map = extract_bank_data(b_file)
        course_slug = re.sub(r'[^\w\-]', '_', h_info["course_code"])
        
        with st.expander("Extracted Metadata"):
            st.write(f"**Degree:** {h_info['degree']} | **Branch:** {h_info['branch']}")
            st.table([{"CO": k, "Description": v} for k, v in sorted(co_map.items())])
            
        t_bytes = t_file.getvalue()
        doc_t = Document(BytesIO(t_bytes))
        
        # Identify slots in template
        all_slots = []
        for ti, table in enumerate(doc_t.tables):
            for ri, row in enumerate(table.rows):
                if row.cells:
                    m = NUM_PREFIX_RE.match(row.cells[0].text.strip())
                    if m: all_slots.append({"ti": ti, "ri": ri, "sn": int(m.group(1))})

        sz_buf, fz_buf = BytesIO(), BytesIO()
        with zipfile.ZipFile(sz_buf, "w") as sz, zipfile.ZipFile(fz_buf, "w") as fz:
            for i in range(2):
                set_num = i + 1
                u_ids = set()
                cur_pc, cur_qp = (pc1, qp1) if i==0 else (pc2, qp2)
                
                h = h_info.copy()
                h["common"] = c1 if i==0 else c2
                
                sel = {}
                by_tag = defaultdict(list)
                for q in qs: by_tag[q["tag"]].append(q)

                for s in all_slots:
                    tag = get_tag_for_slot(s["sn"], exam_mode, cur_pc)
                    pool = [q for q in by_tag.get(tag, []) if q["id"] not in u_ids]
                    if not pool: pool = by_tag.get(tag, [])
                    chosen = random.choice(pool) if pool else "TAG_NOT_FOUND"
                    if isinstance(chosen, dict): u_ids.add(chosen["id"])
                    sel[(s["ti"], s["ri"])] = chosen

                base_name = f"{course_slug}_Set{set_num}"
                sz.writestr(f"{base_name}_Student.docx", assemble_doc(t_bytes, sel, h, co_map, "Student", cur_qp))
                fz.writestr(f"{base_name}_Faculty.docx", assemble_doc(t_bytes, sel, h, co_map, "Faculty", cur_qp))

        st.session_state.s_zip_data = sz_buf.getvalue()
        st.session_state.f_zip_data = fz_buf.getvalue()
        st.session_state.course_slug = course_slug
        st.success(f"Successfully generated papers for {h_info['branch']}!")

if st.session_state.s_zip_data:
    st.divider()
    col1, col2 = st.columns(2)
    col1.download_button("📥 Download Student ZIP", st.session_state.s_zip_data, f"{st.session_state.course_slug}_Student.zip", use_container_width=True)
    col2.download_button("📥 Download Faculty ZIP", st.session_state.f_zip_data, f"{st.session_state.course_slug}_Faculty.zip", use_container_width=True)