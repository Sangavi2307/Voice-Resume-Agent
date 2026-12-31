
import io
import re
import os
import json
import hashlib
import tempfile
import html
from copy import deepcopy

import streamlit as st
import fitz

from google import genai
from google.genai import types

from docx import Document
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from docx.shared import Pt

from pdf2docx import Converter

from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.lib.units import mm
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph as PDFParagraph,
    Spacer,
    Table,
    TableStyle,
    KeepTogether
)

from gtts import gTTS


# =========================================================
# 1. STREAMLIT CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="Voice Resume Agent",
    page_icon="🎙️",
    layout="wide"
)

st.title("🎙️ Voice Resume Agent")

st.caption(
    "Your Personal AI Resume Editor | "
    "Tamil • Tanglish • English"
)

st.divider()


# =========================================================
# 2. GEMINI CONFIGURATION
# =========================================================

if "GEMINI_API_KEY" not in st.secrets:
    st.error(
        "Gemini API key not found. "
        "Please configure it in Streamlit Secrets."
    )
    st.stop()

API_KEY = st.secrets["GEMINI_API_KEY"]

MODEL = st.secrets.get(
    "GEMINI_MODEL",
    "gemini-3.5-flash-lite"
)

client = genai.Client(
    api_key=API_KEY
)


# =========================================================
# 3. SESSION STATE
# =========================================================

DEFAULTS = {
    "docx_bytes": None,
    "resume_hash": None,
    "resume_name": None,

    "stage": "upload",

    "edit_audio_hash": None,
    "approval_audio_hash": None,

    "approved": False,

    "edit_log": [],

    "ats_score": None,
    "ats_tips": [],

    "preview_pdf": None,

    "clarification": None,

    "approval_audio": None
}

for key, value in DEFAULTS.items():

    if key not in st.session_state:
        st.session_state[key] = value


def reset_session():

    for key, value in DEFAULTS.items():
        st.session_state[key] = value


# =========================================================
# 4. GEMINI JSON FUNCTION
# =========================================================

def ask_gemini_json(prompt, audio_bytes=None):

    contents = [prompt]

    if audio_bytes:

        contents.append(
            types.Part.from_bytes(
                data=audio_bytes,
                mime_type="audio/wav"
            )
        )

    response = client.models.generate_content(
        model=MODEL,
        contents=contents,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.1
        )
    )

    if not response.text:
        raise ValueError(
            "Gemini returned an empty response."
        )

    result = json.loads(response.text)

    if not isinstance(result, dict):
        raise ValueError(
            "Invalid Gemini response format."
        )

    return result


# =========================================================
# 5. PDF TO DOCX
# =========================================================

def convert_pdf_to_docx(pdf_bytes):

    with tempfile.TemporaryDirectory() as temp:

        pdf_path = os.path.join(
            temp,
            "original.pdf"
        )

        docx_path = os.path.join(
            temp,
            "converted.docx"
        )

        with open(pdf_path, "wb") as file:
            file.write(pdf_bytes)

        converter = Converter(pdf_path)

        try:

            converter.convert(docx_path)

        finally:

            converter.close()

        with open(docx_path, "rb") as file:
            return file.read()


# =========================================================
# 6. DOCUMENT PARAGRAPH EXTRACTION
# =========================================================

def get_cell_paragraphs(cell):

    result = list(cell.paragraphs)

    for table in cell.tables:

        for row in table.rows:

            for nested_cell in row.cells:

                result.extend(
                    get_cell_paragraphs(nested_cell)
                )

    return result


def get_all_paragraphs(doc):

    result = list(doc.paragraphs)

    for table in doc.tables:

        for row in table.rows:

            for cell in row.cells:

                result.extend(
                    get_cell_paragraphs(cell)
                )

    return result


def extract_resume_text(doc):

    lines = []

    for paragraph in get_all_paragraphs(doc):

        value = paragraph.text.strip()

        if value:
            lines.append(value)

    return "\n".join(lines)


# =========================================================
# 7. SECTION DETECTION
# =========================================================

SECTION_NAMES = [
    "professional summary",
    "summary",
    "career objective",
    "objective",
    "technical skills",
    "skills",
    "education",
    "work experience",
    "experience",
    "internship",
    "projects",
    "certifications",
    "certificates",
    "achievements",
    "languages",
    "activities"
]


def normalize_text(text):

    return re.sub(
        r"[^a-z0-9 ]",
        "",
        text.lower()
    ).strip()


def is_heading(paragraph):

    text = paragraph.text.strip()

    if not text:
        return False

    style = paragraph.style.name.lower()

    if style.startswith("heading"):
        return True

    normalized = normalize_text(text)

    if normalized in SECTION_NAMES:
        return True

    if (
        text.isupper()
        and len(text) <= 65
        and len(text.split()) <= 7
    ):
        return True

    return False


def find_section(paragraphs, section):

    target = normalize_text(section)

    for index, paragraph in enumerate(paragraphs):

        if not is_heading(paragraph):
            continue

        heading = normalize_text(
            paragraph.text
        )

        if (
            heading == target
            or heading in target
            or target in heading
        ):

            return index

    return None


# =========================================================
# 8. SAFE TEXT REPLACEMENT
# =========================================================

def replace_paragraph_text(
    paragraph,
    old_text,
    new_text
):

    original = paragraph.text

    if old_text not in original:
        return False

    updated = original.replace(
        old_text,
        new_text,
        1
    )

    runs = paragraph.runs

    if not runs:

        paragraph.add_run(updated)

        return True

    # Preserve the first run's formatting.
    runs[0].text = updated

    # Clear the remaining runs.
    for run in runs[1:]:

        run.text = ""

    return True


def replace_text(doc, old_text, new_text):

    for paragraph in get_all_paragraphs(doc):

        if replace_paragraph_text(
            paragraph,
            old_text,
            new_text
        ):

            return True

    return False


# =========================================================
# 9. ADD PARAGRAPH AFTER EXISTING PARAGRAPH
# =========================================================

def insert_paragraph_after(
    paragraph,
    text
):

    new_element = OxmlElement("w:p")

    paragraph._p.addnext(new_element)

    new_paragraph = Paragraph(
        new_element,
        paragraph._parent
    )

    new_paragraph.style = paragraph.style

    new_run = new_paragraph.add_run(text)

    if paragraph.runs:

        source_run = paragraph.runs[-1]

        if source_run._r.rPr is not None:

            new_run._r.insert(
                0,
                deepcopy(source_run._r.rPr)
            )

    return new_paragraph


# =========================================================
# 10. ADD CONTENT TO EXISTING SECTION
# =========================================================

def add_to_section(
    doc,
    section,
    new_text
):

    paragraphs = list(doc.paragraphs)

    section_index = find_section(
        paragraphs,
        section
    )

    if section_index is None:
        return False

    heading = paragraphs[section_index]

    section_content = []

    for paragraph in paragraphs[section_index + 1:]:

        if is_heading(paragraph):
            break

        if paragraph.text.strip():
            section_content.append(paragraph)

    # Prevent duplicates inside the same section.
    for paragraph in section_content:

        if new_text.lower() in paragraph.text.lower():
            return True

    if "skill" in section.lower():

        if section_content:

            last = section_content[-1]

            last.add_run(", " + new_text)

            return True

        insert_paragraph_after(
            heading,
            new_text
        )

        return True

    if section_content:

        last = section_content[-1]

        insert_paragraph_after(
            last,
            new_text
        )

        return True

    insert_paragraph_after(
        heading,
        new_text
    )

    return True


# =========================================================
# 11. REMOVE EXISTING TEXT
# =========================================================

def remove_text(doc, target):

    for paragraph in get_all_paragraphs(doc):

        if target not in paragraph.text:
            continue

        return replace_paragraph_text(
            paragraph,
            target,
            ""
        )

    return False


# =========================================================
# 12. GEMINI VOICE INSTRUCTION
# =========================================================

def understand_voice_instruction(
    audio_bytes,
    resume_text
):

    prompt = f"""
You are a precise AI resume editing agent.

Understand the attached voice recording.

The user may speak in:

- Tamil
- Tanglish
- English
- Mixed Tamil and English

The user will explain only the changes
they want in their existing resume.

STRICT RULES:

1. Do not rewrite the complete resume.
2. Do not improve unrelated sentences.
3. Do not invent qualifications.
4. Do not invent certificates.
5. Do not invent experience.
6. Do not invent dates or phone numbers.
7. Do not change existing information unless requested.
8. Use the existing resume as the source of truth.
9. Change only explicitly requested information.
10. Never delete unrelated information.
11. Use existing sections for new information.
12. If the request is unclear, ask for clarification.
13. If required information is missing, ask for it.
14. Do not assume a section or detail.

SUPPORTED OPERATIONS:

Replacement:

{{
 "type": "replace",
 "old": "exact existing text",
 "new": "replacement text"
}}

Addition:

{{
 "type": "add",
 "section": "Skills",
 "text": "Streamlit"
}}

Removal:

{{
 "type": "remove",
 "text": "exact existing text"
}}

Return JSON only:

{{
 "understood": true,
 "clarification_needed": false,
 "clarification": "",
 "operations": []
}}

EXISTING RESUME:

{resume_text}

Listen to the attached audio and identify
only the changes requested by the user.
"""

    return ask_gemini_json(
        prompt,
        audio_bytes
    )


# =========================================================
# 13. APPLY EDITING OPERATIONS
# =========================================================

def apply_edit_operations(
    doc,
    operations
):

    results = []

    if not isinstance(operations, list):

        raise ValueError(
            "Invalid editing instructions."
        )

    if len(operations) > 10:

        raise ValueError(
            "Maximum 10 editing operations per recording."
        )

    for operation in operations:

        if not isinstance(operation, dict):
            continue

        action = operation.get("type")

        if action == "replace":

            old = str(
                operation.get("old", "")
            ).strip()

            new = str(
                operation.get("new", "")
            ).strip()

            if not old or not new:
                continue

            success = replace_text(
                doc,
                old,
                new
            )

            if success:

                results.append(
                    f"Updated: {old} → {new}"
                )

            else:

                results.append(
                    f"Not found: {old}"
                )

        elif action == "add":

            section = str(
                operation.get("section", "")
            ).strip()

            content = str(
                operation.get("text", "")
            ).strip()

            if not section or not content:
                continue

            success = add_to_section(
                doc,
                section,
                content
            )

            if success:

                results.append(
                    f"Added under {section}: {content}"
                )

            else:

                results.append(
                    f"Section not found: {section}"
                )

        elif action == "remove":

            target = str(
                operation.get("text", "")
            ).strip()

            if not target:
                continue

            success = remove_text(
                doc,
                target
            )

            if success:

                results.append(
                    f"Removed: {target}"
                )

            else:

                results.append(
                    f"Not found: {target}"
                )

    return results


# =========================================================
# 14. ATS ANALYSIS
# =========================================================

def calculate_ats_score(doc):

    text = extract_resume_text(doc)

    lower = text.lower()

    score = 0

    tips = []

    # Contact details
    email = bool(
        re.search(
            r"[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}",
            text
        )
    )

    phone = bool(
        re.search(
            r"\b(?:\+?\d[\d\s().-]{7,}\d)\b",
            text
        )
    )

    if email:
        score += 10
    else:
        tips.append(
            "Add a valid email address."
        )

    if phone:
        score += 10
    else:
        tips.append(
            "Add a valid phone number."
        )

    # Standard sections
    sections = [
        "education",
        "skills",
        "experience",
        "projects",
        "certifications"
    ]

    for section in sections:

        if section in lower:

            score += 10

        else:

            tips.append(
                f"Consider including a {section.title()} section."
            )

    # Basic keywords
    keywords = [
        "python",
        "communication",
        "problem solving",
        "technical",
        "project"
    ]

    keyword_count = sum(
        1 for keyword in keywords
        if keyword in lower
    )

    score += min(
        keyword_count * 2,
        10
    )

    if keyword_count < 3:

        tips.append(
            "Include relevant job-description keywords "
            "where they accurately describe your skills."
        )

    # Content length
    word_count = len(text.split())

    if word_count >= 100:

        score += 5

    else:

        tips.append(
            "Check whether your resume contains enough "
            "relevant professional information."
        )

    # Table check
    if len(doc.tables) == 0:

        score += 5

    else:

        tips.append(
            "Complex tables may affect ATS readability. "
            "Consider a simple single-column layout."
        )

    score = min(score, 100)

    if not tips:

        tips.append(
            "Your basic resume structure looks good. "
            "Tailor keywords to each job description."
        )

    return score, tips


# =========================================================
# 15. CREATE DOCX OUTPUT
# =========================================================

def create_docx_bytes(doc):

    buffer = io.BytesIO()

    doc.save(buffer)

    buffer.seek(0)

    return buffer.getvalue()


# =========================================================
# 16. CREATE PDF OUTPUT
# =========================================================

def create_pdf(docx_bytes):

    doc = Document(
        io.BytesIO(docx_bytes)
    )

    buffer = io.BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=17 * mm,
        leftMargin=17 * mm,
        topMargin=15 * mm,
        bottomMargin=15 * mm
    )

    styles = getSampleStyleSheet()

    normal = ParagraphStyle(
        "ResumeNormal",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        leading=12,
        alignment=TA_LEFT,
        spaceAfter=4
    )

    heading = ParagraphStyle(
        "ResumeHeading",
        parent=normal,
        fontName="Helvetica-Bold",
        fontSize=11,
        leading=15,
        spaceBefore=8,
        spaceAfter=5
    )

    story = []

    for paragraph in doc.paragraphs:

        value = paragraph.text.strip()

        if not value:
            continue

        safe = html.escape(value)

        if is_heading(paragraph):

            story.append(
                PDFParagraph(
                    safe,
                    heading
                )
            )

        else:

            story.append(
                PDFParagraph(
                    safe,
                    normal
                )
            )

    # Include document tables.
    for table in doc.tables:

        data = []

        for row in table.rows:

            cells = []

            for cell in row.cells:

                cell_text = html.escape(
                    cell.text.strip()
                )

                cells.append(
                    PDFParagraph(
                        cell_text,
                        normal
                    )
                )

            data.append(cells)

        if data:

            pdf_table = Table(
                data,
                repeatRows=1
            )

            pdf_table.setStyle(
                TableStyle([
                    (
                        "GRID",
                        (0, 0),
                        (-1, -1),
                        0.3,
                        colors.grey
                    ),
                    (
                        "VALIGN",
                        (0, 0),
                        (-1, -1),
                        "TOP"
                    ),
                    (
                        "LEFTPADDING",
                        (0, 0),
                        (-1, -1),
                        4
                    ),
                    (
                        "RIGHTPADDING",
                        (0, 0),
                        (-1, -1),
                        4
                    )
                ])
            )

            story.append(
                pdf_table
            )

            story.append(
                Spacer(1, 6)
            )

    pdf.build(story)

    buffer.seek(0)

    return buffer.getvalue()


# =========================================================
# 17. VISUAL PDF PREVIEW
# =========================================================

def render_pdf_preview(pdf_bytes):

    pdf = fitz.open(
        stream=pdf_bytes,
        filetype="pdf"
    )

    images = []

    for page in pdf:

        pix = page.get_pixmap(
            matrix=fitz.Matrix(
                1.4,
                1.4
            ),
            alpha=False
        )

        images.append(
            pix.tobytes("png")
        )

    pdf.close()

    return images


# =========================================================
# 18. GENERATE VOICE APPROVAL QUESTION
# =========================================================

def generate_approval_audio():

    buffer = io.BytesIO()

    speech = gTTS(
        text="Download pannalama?",
        lang="ta"
    )

    speech.write_to_fp(buffer)

    buffer.seek(0)

    return buffer.getvalue()


# =========================================================
# 19. VERIFY VOICE APPROVAL
# =========================================================

def verify_voice_approval(audio_bytes):

    prompt = """
Listen to the user's audio.

The user must clearly approve downloading
their edited resume.

Expected approval:

"Sari, download pannu."

Tamil/Tanglish accepted examples:

Sari, download pannu.
சரி, டவுன்லோட் பண்ணு.

Do not accept:

No.
Maybe.
Later.
Not now.
Unclear speech.
Silence.
A question about downloading.

Return JSON:

{
    "transcript": "recognized words",
    "approved": true
}

Set approved to true ONLY if the user
clearly gives explicit download approval.

Otherwise set approved to false.
"""

    return ask_gemini_json(
        prompt,
        audio_bytes
    )


# =========================================================
# 20. STEP 1 - RESUME UPLOAD
# =========================================================

st.header("1. Upload your previous resume")

uploaded = st.file_uploader(
    "Choose your existing resume",
    type=["pdf", "docx"],
    help="Upload your previous PDF or DOCX resume."
)

if uploaded:

    uploaded_bytes = uploaded.getvalue()

    file_hash = hashlib.sha256(
        uploaded_bytes
    ).hexdigest()

    if file_hash != st.session_state.resume_hash:

        try:

            with st.spinner(
                "Reading your existing resume..."
            ):

                if uploaded.name.lower().endswith(".pdf"):

                    docx_bytes = convert_pdf_to_docx(
                        uploaded_bytes
                    )

                else:

                    docx_bytes = uploaded_bytes

                    Document(
                        io.BytesIO(docx_bytes)
                    )

                reset_session()

                st.session_state.docx_bytes = docx_bytes

                st.session_state.resume_hash = file_hash

                st.session_state.resume_name = uploaded.name

                st.session_state.stage = "edit"

            st.success(
                "Your resume has been uploaded successfully!"
            )

        except Exception as error:

            st.error(
                f"Resume reading error: {error}"
            )

            st.stop()


# =========================================================
# 21. STEP 2 - VOICE EDITING
# =========================================================

if st.session_state.docx_bytes:

    st.divider()

    st.header("2. Tell me the changes using your voice")

    st.info(
        "You can speak in Tamil, Tanglish or English.\n\n"
        "Example: En resume la Streamlit skill add pannu."
    )

    st.write(
        "**Record your instruction below:**"
    )

    edit_audio = st.audio_input(
        "🎤 Record editing instruction",
        sample_rate=16000,
        key="resume_edit_recording"
    )

    if edit_audio:

        audio_bytes = edit_audio.getvalue()

        audio_hash = hashlib.sha256(
            audio_bytes
        ).hexdigest()

        if audio_hash != st.session_state.edit_audio_hash:

            try:

                with st.spinner(
                    "Gemini is listening to your instruction..."
                ):

                    doc = Document(
                        io.BytesIO(
                            st.session_state.docx_bytes
                        )
                    )

                    resume_text = extract_resume_text(
                        doc
                    )

                    result = understand_voice_instruction(
                        audio_bytes,
                        resume_text
                    )

                    st.session_state.edit_audio_hash = audio_hash

                    if result.get("clarification_needed"):

                        st.session_state.clarification = (
                            result.get(
                                "clarification",
                                "Please explain your request again."
                            )
                        )

                        st.warning(
                            st.session_state.clarification
                        )

                    elif not result.get("understood"):

                        st.warning(
                            "I could not understand your instruction. "
                            "Please record it again."
                        )

                    else:

                        operations = result.get(
                            "operations",
                            []
                        )

                        if not operations:

                            st.warning(
                                "No changes were identified."
                            )

                        else:

                            edit_results = apply_edit_operations(
                                doc,
                                operations
                            )

                            successful = [
                                item
                                for item in edit_results
                                if item.startswith(
                                    (
                                        "Updated:",
                                        "Added under",
                                        "Removed:"
                                    )
                                )
                            ]

                            if successful:

                                updated_bytes = create_docx_bytes(
                                    doc
                                )

                                # Update resume only when an
                                # operation was successfully applied.
                                st.session_state.docx_bytes = (
                                    updated_bytes
                                )

                                st.session_state.edit_log = (
                                    edit_results
                                )

                                score, tips = calculate_ats_score(
                                    doc
                                )

                                st.session_state.ats_score = score

                                st.session_state.ats_tips = tips

                                pdf_bytes = create_pdf(
                                    updated_bytes
                                )

                                st.session_state.preview_pdf = (
                                    pdf_bytes
                                )

                                # Any new edit requires new approval.
                                st.session_state.approved = False

                                st.session_state.approval_audio_hash = None

                                st.session_state.approval_audio = None

                                st.session_state.stage = "review"

                                st.success(
                                    "Your requested changes have been applied!"
                                )

                            else:

                                st.warning(
                                    "No changes were applied. "
                                    "Please check the requested information."
                                )

                            for item in edit_results:

                                st.write("•", item)

                st.rerun()

            except Exception as error:

                st.error(
                    f"Editing error: {error}"
                )


# =========================================================
# 22. STEP 3 - ATS ANALYSIS
# =========================================================

if st.session_state.stage == "review":

    st.divider()

    st.header("3. ATS Compatibility Analysis")

    score = st.session_state.ats_score

    if score is not None:

        col1, col2 = st.columns(2)

        with col1:

            st.metric(
                "Estimated ATS Score",
                f"{score}/100"
            )

        with col2:

            if score >= 80:

                st.success(
                    "Good basic compatibility"
                )

            elif score >= 60:

                st.warning(
                    "Some improvements recommended"
                )

            else:

                st.error(
                    "Several improvements recommended"
                )

        st.progress(
            score / 100
        )

    st.caption(
        "This is an estimated rule-based score, "
        "not a real employer ATS evaluation."
    )

    st.subheader(
        "Suggestions to improve your resume"
    )

    for tip in st.session_state.ats_tips:

        st.write(
            "💡",
            tip
        )

    st.subheader(
        "Changes made"
    )

    for item in st.session_state.edit_log:

        st.write(
            "✅",
            item
        )


# =========================================================
# 23. STEP 4 - FINAL RESUME PREVIEW
# =========================================================

if st.session_state.stage == "review":

    st.divider()

    st.header("4. Final Resume Preview")

    st.write(
        "Review your edited resume before approving the download."
    )

    if st.session_state.preview_pdf:

        try:

            pages = render_pdf_preview(
                st.session_state.preview_pdf
            )

            for index, page_image in enumerate(pages):

                st.image(
                    page_image,
                    caption=f"Resume Page {index + 1}",
                    use_container_width=True
                )

        except Exception as error:

            st.error(
                f"Preview error: {error}"
            )

    st.divider()

    st.header("5. Voice Approval")

    st.subheader(
        "Agent asks: Download pannalama?"
    )

    if st.session_state.approval_audio is None:

        try:

            st.session_state.approval_audio = (
                generate_approval_audio()
            )

        except Exception:

            st.session_state.approval_audio = None

    if st.session_state.approval_audio:

        st.audio(
            st.session_state.approval_audio,
            format="audio/mp3"
        )

    st.write(
        "**Please say: Sari, download pannu.**"
    )

    approval_audio = st.audio_input(
        "🎤 Record your download approval",
        sample_rate=16000,
        key="resume_approval_recording"
    )

    if approval_audio:

        approval_bytes = approval_audio.getvalue()

        approval_hash = hashlib.sha256(
            approval_bytes
        ).hexdigest()

        if approval_hash != st.session_state.approval_audio_hash:

            try:

                with st.spinner(
                    "Checking your voice approval..."
                ):

                    result = verify_voice_approval(
                        approval_bytes
                    )

                    st.session_state.approval_audio_hash = (
                        approval_hash
                    )

                    if result.get("approved") is True:

                        st.session_state.approved = True

                        st.success(
                            "Voice approval confirmed!"
                        )

                    else:

                        st.session_state.approved = False

                        st.warning(
                            "Approval not detected. "
                            "Please say: Sari, download pannu."
                        )

                st.rerun()

            except Exception as error:

                st.error(
                    f"Voice approval error: {error}"
                )


# =========================================================
# 24. STEP 5 - DOWNLOAD
# =========================================================

if (
    st.session_state.stage == "review"
    and st.session_state.approved
):

    st.divider()

    st.header("6. Download Your Updated Resume")

    st.success(
        "Your voice approval has been received. "
        "Your resume is ready!"
    )

    try:

        final_docx = st.session_state.docx_bytes

        final_pdf = st.session_state.preview_pdf

        col1, col2 = st.columns(2)

        with col1:

            st.download_button(
                label="📄 Download DOCX",
                data=final_docx,
                file_name="Updated_Resume.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                use_container_width=True
            )

        with col2:

            st.download_button(
                label="📕 Download PDF",
                data=final_pdf,
                file_name="Updated_Resume.pdf",
                mime="application/pdf",
                use_container_width=True
            )

    except Exception as error:

        st.error(
            f"Download error: {error}"
        )


# =========================================================
# 25. RESET APPLICATION
# =========================================================

if st.session_state.docx_bytes:

    st.divider()

    if st.button(
        "🔄 Start with another resume",
        use_container_width=True
    ):

        reset_session()

        st.rerun()


# =========================================================
# 26. FOOTER
# =========================================================

st.divider()

st.caption(
    "Voice Resume Agent | Powered by Google Gemini AI | "
    "Your resume, your voice, your control."
)
