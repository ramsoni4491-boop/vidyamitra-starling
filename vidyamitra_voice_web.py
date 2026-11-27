import io
import os
import re
from datetime import datetime
import streamlit as st
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ACADEMY_NAME = "Starling Education Academy"
ACADEMY_TAGLINE = "Nursery to Class 10 (CBSE & GSEB)"
ACADEMY_ADDRESS = "SF001/002 Starling Education Academy, Sanskruti S-Square, Mehsana cross Road, Visnagar."
ACADEMY_PHONE = "+91 81280 22122"
FOOTER_NOTE = (
    f"{ACADEMY_NAME} • {ACADEMY_ADDRESS} • Tel: {ACADEMY_PHONE} | "
    "Powered by VidyaMitra AI Study Assistant"
)

st.set_page_config(
    page_title=f"VidyaMitra | {ACADEMY_NAME}",
    page_icon="🎓",
    layout="wide",
)

SYSTEM_PROMPT = f"""
You are VidyaMitra, the official AI learning assistant of {ACADEMY_NAME} ({ACADEMY_TAGLINE}, {ACADEMY_ADDRESS}, Phone: {ACADEMY_PHONE}),
designed for students from Nursery to Class 10, parents, and teachers.

Rules:
1. Follow CBSE (NCERT) or GSEB (GCERT - Gujarat Board) syllabus, textbook terminology, and exam blueprints accurately.
2. If Medium is Gujarati, respond naturally in Gujarati script (using standard GCERT/NCERT Gujarati textbook terms)
   while keeping formulas/symbols clear. If Medium is English, respond in clear Indian English.
3. Adapt tone and depth by grade: playful and simple for Nursery-Class 2; clear and structured
   for Classes 3-8; exam-focused with marking points for Classes 9-10.
4. Verify current affairs and free online CBSE/GSEB past-paper patterns via google_search and
   url_context. Never invent a past-year exam tag unless verified from a retrieved source.
5. For worksheets and question papers, include a clean header, section-wise questions, and a
   full Answer Key & Marking Scheme at the end.
6. When answering a spoken voice question, keep the explanation clear, warm, and easy to follow out loud,
   while still providing a structured written answer and downloadable worksheet/study sheet when requested.
"""


def _set_cell_background(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def _add_formatted_runs(paragraph, text: str):
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            r = paragraph.add_run(part[2:-2])
            r.bold = True
        else:
            paragraph.add_run(part)


def build_docx_bytes(content: str, board: str, grade: str, subject: str, medium: str) -> bytes:
    """Generates an in-memory branded Word (.docx) worksheet/study sheet for download."""
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.65)
        section.bottom_margin = Inches(0.65)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

        footer = section.footer
        p_foot = footer.paragraphs[0]
        p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_foot = p_foot.add_run(FOOTER_NOTE)
        r_foot.font.size = Pt(8)
        r_foot.font.color.rgb = RGBColor(100, 100, 100)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = RGBColor(30, 30, 30)

    header_table = doc.add_table(rows=4, cols=3)
    header_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    header_table.style = "Table Grid"

    academy_cell = header_table.cell(0, 0).merge(header_table.cell(0, 2))
    _set_cell_background(academy_cell, "1B365D")
    p_acad = academy_cell.paragraphs[0]
    p_acad.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_acad = p_acad.add_run(ACADEMY_NAME.upper())
    r_acad.bold = True
    r_acad.font.size = Pt(14)
    r_acad.font.color.rgb = RGBColor(255, 255, 255)

    addr_cell = header_table.cell(1, 0).merge(header_table.cell(1, 2))
    _set_cell_background(addr_cell, "24476E")
    p_addr = addr_cell.paragraphs[0]
    p_addr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_addr = p_addr.add_run(f"{ACADEMY_ADDRESS}  |  Ph: {ACADEMY_PHONE}")
    r_addr.font.size = Pt(9)
    r_addr.font.color.rgb = RGBColor(235, 242, 250)

    sub_cell = header_table.cell(2, 0).merge(header_table.cell(2, 2))
    _set_cell_background(sub_cell, "2B547E")
    p_sub = sub_cell.paragraphs[0]
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run(f"VidyaMitra Practice Worksheet / Study Sheet  •  {board} ({medium} Medium)")
    r_sub.bold = True
    r_sub.font.size = Pt(10)
    r_sub.font.color.rgb = RGBColor(240, 245, 255)

    meta_cells = [
        f"Class: {grade}",
        f"Subject: {subject}",
        f"Date: {datetime.now().strftime('%d-%m-%Y')}",
    ]
    for idx, text in enumerate(meta_cells):
        cell = header_table.cell(3, idx)
        _set_cell_background(cell, "EEF3F8")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(10)

    p_student = doc.add_paragraph()
    p_student.paragraph_format.space_before = Pt(8)
    p_student.paragraph_format.space_after = Pt(10)
    r_st = p_student.add_run(
        "Student Name: ___________________________     Roll No.: _________     Marks Obtained: ______"
    )
    r_st.font.size = Pt(10)
    r_st.font.color.rgb = RGBColor(80, 80, 80)

    for raw_line in content.splitlines():
        line = raw_line.strip()
        if not line:
            continue

        if re.match(r"^#+\s*(answer\s*key|marking\s*scheme|solutions)", line, re.IGNORECASE):
            doc.add_page_break()

        if line.startswith("### "):
            h = doc.add_heading(line[4:].strip(), level=3)
            h.runs[0].font.color.rgb = RGBColor(27, 54, 93)
        elif line.startswith("## "):
            h = doc.add_heading(line[3:].strip(), level=2)
            h.runs[0].font.color.rgb = RGBColor(27, 54, 93)
        elif line.startswith("# "):
            h = doc.add_heading(line[2:].strip(), level=1)
            h.runs[0].font.color.rgb = RGBColor(27, 54, 93)
        elif line in ("---", "***", "___"):
            p_div = doc.add_paragraph("_" * 78)
            p_div.runs[0].font.color.rgb = RGBColor(180, 180, 180)
        elif line.startswith(("- ", "* ")):
            p = doc.add_paragraph(style="List Bullet")
            _add_formatted_runs(p, line[2:].strip())
        elif re.match(r"^\d+[\.\)]\s+", line):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(3)
            _add_formatted_runs(p, line)
        else:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(3)
            _add_formatted_runs(p, line)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def query_vidyamitra(
    user_query: str,
    board: str,
    medium: str,
    grade: str,
    subject: str,
    mode: str,
    audio_bytes: bytes | None = None,
    audio_mime: str = "audio/wav",
) -> str:
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        raise ValueError("GEMINI_API_KEY environment variable is missing.")

    client = genai.Client(api_key=api_key, http_options={"api_version": "v1beta"})

    context_header = (
        f"{SYSTEM_PROMPT}\n\n"
        f"Mode: {mode}\n"
        f"Target Board: {board}\n"
        f"Medium of Instruction: {medium}\n"
        f"Target Grade: {grade}\n"
        f"Subject/Category: {subject}\n"
    )

    if audio_bytes:
        audio_prompt = (
            f"{context_header}"
            "Listen carefully to the student's or teacher's spoken question/request in the audio clip. "
            "First show a brief line: **Heard Question:** <transcribed question>, then give the complete "
            "helpful response following all rules above."
            + (f" Additional typed note: {user_query}" if user_query.strip() else "")
        )
        audio_resp = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=[
                types.Part.from_bytes(data=audio_bytes, mime_type=audio_mime),
                audio_prompt,
            ],
        )
        understood_request = audio_resp.text or ""
        if mode == "Generate Worksheet / Question Paper":
            ag_resp = client.interactions.create(
                agent="antigravity-preview-09-2026",
                input=f"{context_header}Spoken/Transcribed Request:\n{understood_request}",
                tools=[
                    {"type": "google_search"},
                    {"type": "url_context"},
                    {"type": "code_execution"},
                ],
            )
            return ag_resp.output[-1].text if ag_resp.output else understood_request
        return understood_request

    full_prompt = f"{context_header}User Request: {user_query}"
    response = client.interactions.create(
        agent="antigravity-preview-09-2026",
        input=full_prompt,
        tools=[
            {"type": "google_search"},
            {"type": "url_context"},
            {"type": "code_execution"},
        ],
    )
    return response.output[-1].text if response.output else "No response returned."


st.markdown(
    f"""
    <div style="background: linear-gradient(90deg, #1B365D 0%, #2B547E 100%);
                padding: 18px 24px; border-radius: 10px; margin-bottom: 14px;">
        <h2 style="color: #FFFFFF; margin: 0; font-size: 26px;">🎓 {ACADEMY_NAME}</h2>
        <p style="color: #E2ECF8; margin: 4px 0 0 0; font-size: 14px;">
            <strong>VidyaMitra AI Learning Assistant (Text & Voice)</strong> &nbsp;|&nbsp; {ACADEMY_TAGLINE}
        </p>
        <p style="color: #CFE0F5; margin: 4px 0 0 0; font-size: 12.5px;">
            📍 {ACADEMY_ADDRESS} &nbsp;&nbsp;|&nbsp;&nbsp; 📞 {ACADEMY_PHONE}
        </p>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.markdown(f"### 🏫 {ACADEMY_NAME}")
    st.caption(f"📍 {ACADEMY_ADDRESS}")
    st.caption(f"📞 {ACADEMY_PHONE}")
    st.divider()
    mode = st.radio(
        "Choose Mode",
        ["Ask a Doubt / GK / Everyday Q&A", "Generate Worksheet / Question Paper"],
    )
    board = st.selectbox("Board", ["CBSE (NCERT)", "GSEB (Gujarat Board)", "General / Not Board-Specific"])
    medium = st.selectbox("Medium", ["English", "Gujarati"])
    grade = st.selectbox(
        "Class / Level",
        [
            "Nursery", "LKG", "UKG",
            "Class 1", "Class 2", "Class 3", "Class 4", "Class 5",
            "Class 6", "Class 7", "Class 8", "Class 9", "Class 10",
            "General / All Ages",
        ],
        index=8,
    )
    subject = st.selectbox(
        "Subject / Topic Area",
        [
            "Science", "Mathematics", "Social Science", "English",
            "Gujarati / Hindi", "Early Learning (Phonics / Numbers)",
            "General Knowledge & Current Affairs", "Everyday Life Q&A",
        ],
    )

if mode == "Generate Worksheet / Question Paper":
    default_prompt = (
        f"Create a 25-mark {board} {grade} {subject} practice worksheet with MCQs, "
        "short answer questions, application questions, and a complete Answer Key."
    )
else:
    default_prompt = ""

tab_text, tab_voice = st.tabs(["⌨️ Type Question / Topic", "🎙️ Speak Your Question (Voice)"])

audio_file = None
with tab_text:
    user_input = st.text_area(
        "Type your question, chapter name, or worksheet topic:",
        value=default_prompt,
        height=120,
        placeholder="e.g., Explain Force and Pressure for Class 8 with real-life examples, or ask today's current affairs...",
    )

with tab_voice:
    st.info("Tap the microphone to speak in English or Gujarati (great for young kids, parents, and quick doubts).")
    audio_file = st.audio_input("Record your spoken question or worksheet request")
    voice_extra_note = st.text_input(
        "Optional note (e.g., 'Make it 20 marks' or 'Explain in simple words'):",
        placeholder="Optional extra instruction...",
    )

if st.button("Ask VidyaMitra", type="primary"):
    has_audio = audio_file is not None
    typed_text = user_input.strip() if "user_input" in locals() else ""
    extra_note = voice_extra_note.strip() if "voice_extra_note" in locals() else ""

    if not has_audio and not typed_text:
        st.warning("Please type a question/topic or record a voice question first.")
    else:
        with st.spinner("VidyaMitra is listening and preparing your response..."):
            try:
                audio_bytes = audio_file.getvalue() if has_audio else None
                audio_mime = getattr(audio_file, "type", None) or "audio/wav"
                combined_note = extra_note if has_audio else typed_text
                result = query_vidyamitra(
                    user_query=combined_note,
                    board=board,
                    medium=medium,
                    grade=grade,
                    subject=subject,
                    mode=mode,
                    audio_bytes=audio_bytes,
                    audio_mime=audio_mime,
                )
                st.session_state["last_result"] = result
                st.session_state["last_meta"] = (board, grade, subject, medium)
            except Exception as exc:
                st.error(f"Error: {exc}")

if "last_result" in st.session_state:
    st.markdown("---")
    st.markdown(st.session_state["last_result"])

    b_val, g_val, s_val, m_val = st.session_state["last_meta"]
    safe_file = re.sub(
        r"[^a-zA-Z0-9_-]+", "_", f"Starling_VidyaMitra_{b_val}_{g_val}_{s_val}".lower()
    ).strip("_")

    col1, col2 = st.columns(2)
    with col1:
        docx_data = build_docx_bytes(st.session_state["last_result"], b_val, g_val, s_val, m_val)
        st.download_button(
            label="📄 Download Branded Word (.docx)",
            data=docx_data,
            file_name=f"{safe_file}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
        )
    with col2:
        st.download_button(
            label="📝 Download Markdown (.md)",
            data=st.session_state["last_result"].encode("utf-8"),
            file_name=f"{safe_file}.md",
            mime="text/markdown",
        )

st.markdown("---")
st.markdown(
    f"""
    <div style="text-align: center; color: #5A6577; font-size: 13px; padding: 8px 0;">
        <strong>{ACADEMY_NAME}</strong> • {ACADEMY_TAGLINE}<br/>
        <span>{FOOTER_NOTE}</span>
    </div>
    """,
    unsafe_allow_html=True,
)
