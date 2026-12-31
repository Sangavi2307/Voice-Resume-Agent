import io
import os
import re
import json
import hashlib
import tempfile
from datetime import datetime

import streamlit as st
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph as PDFParagraph
from reportlab.lib import colors
from reportlab.lib.enums import TA_LEFT
from gtts import gTTS
import fitz
from pdf2docx import Converter


# ============================================================
# AINA — PERSONAL AI ASSISTANT
# ============================================================

st.set_page_config(
    page_title="AINA | Your Personal AI Assistant",
    page_icon="💙",
    layout="wide",
)

st.markdown("""
<style>
.stApp {
    background: linear-gradient(
        135deg, #07152c 0%, #0c2342 55%, #102b4c 100%
    );
}
.block-container {
    max-width: 1120px;
    padding-top: 1.4rem;
}
h1, h2, h3, p, label,
div[data-testid="stMarkdownContainer"] {
    color: #eef6ff;
}
.aina-subtitle {
    color: #a9c9e8;
    font-size: 0.95rem;
}
.aina-card {
    background: rgba(18, 43, 72, .88);
    border: 1px solid rgba(89, 183, 255, .30);
    border-radius: 18px;
    padding: 18px;
    margin-bottom: 12px;
}
.aina-glow {
    border: 1px solid #38bdf8;
    border-radius: 18px;
    padding: 14px;
    box-shadow: 0 0 18px rgba(56,189,248,.18);
}
.stButton button,
.stDownloadButton button {
    border-radius: 12px;
    border: 1px solid #38bdf8;
}
</style>
""", unsafe_allow_html=True)


# ============================================================
# GEMINI CONFIGURATION
# ============================================================

if "GEMINI_API_KEY" not in st.secrets:
    st.error(
        "Gemini API key not found. "
        "Add GEMINI_API_KEY in Streamlit → App settings → Secrets."
    )
    st.stop()

API_KEY = st.secrets["GEMINI_API_KEY"]
MODEL = st.secrets.get(
    "GEMINI_MODEL",
    "gemini-3.5-flash-lite"
)

client = genai.Client(api_key=API_KEY)


# ============================================================
# SESSION STATE
# ============================================================

DEFAULTS = {
    "messages": [],
    "docx_bytes": None,
    "resume_name": None,
    "resume_hash": None,
    "resume_changes": [],
    "download_approved": False,
    "last_audio_hash": None,
    "last_text": None,
    "last_reply_audio": None,
    "resume_preview_text": "",
    "last_action_message": "",
}

for key, value in DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ============================================================
# RESET RESUME
# ============================================================

def reset_resume():
    st.session_state.docx_bytes = None
    st.session_state.resume_name = None
    st.session_state.resume_hash = None
    st.session_state.resume_changes = []
    st.session_state.download_approved = False
    st.session_state.resume_preview_text = ""
    st.session_state.last_action_message = ""


# ============================================================
# RESUME TEXT EXTRACTION
# ============================================================

def all_paragraphs(doc):
    result = list(doc.paragraphs)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                result.extend(cell.paragraphs)

    return result


def resume_text(doc):
    lines = []

    for paragraph in all_paragraphs(doc):
        value = paragraph.text.strip()

        if value:
            lines.append(value)

    return "\n".join(lines)


# ============================================================
# PDF TO DOCX CONVERSION
# ============================================================

def pdf_to_docx(pdf_bytes):

    with tempfile.TemporaryDirectory() as folder:

        pdf_path = os.path.join(folder, "source.pdf")
        docx_path = os.path.join(folder, "converted.docx")

        with open(pdf_path, "wb") as file:
            file.write(pdf_bytes)

        converter = Converter(pdf_path)

        try:
            converter.convert(docx_path)
        finally:
            converter.close()

        with open(docx_path, "rb") as file:
            return file.read()


# ============================================================
# ADD CONTENT AFTER A PARAGRAPH
# ============================================================

def add_after(paragraph, text):

    element = OxmlElement("w:p")
    paragraph._p.addnext(element)

    new_paragraph = Paragraph(
        element,
        paragraph._parent
    )

    new_paragraph.style = paragraph.style
    new_paragraph.add_run(text)

    return new_paragraph


# ============================================================
# IDENTIFY RESUME HEADINGS
# ============================================================

def heading_match(text):

    cleaned = re.sub(
        r"[^a-z0-9 ]",
        "",
        text.lower()
    ).strip()

    known = {
        "projects",
        "project",
        "technical skills",
        "skills",
        "education",
        "experience",
        "work experience",
        "internship",
        "certifications",
        "certificates",
        "summary",
        "professional summary",
        "career objective",
        "objective",
        "achievements",
        "languages"
    }

    return (
        cleaned in known
        or (
            text.strip().isupper()
            and len(text.split()) <= 6
            and len(text) < 60
        )
    )


# ============================================================
# RESUME EDITING OPERATIONS
# ============================================================

def apply_resume_operations(doc, operations):

    results = []

    for operation in operations:

        if not isinstance(operation, dict):
            continue

        kind = str(
            operation.get("type", "")
        ).lower().strip()

        # ADD CONTENT
        if kind == "add":

            section = str(
                operation.get("section", "")
            ).strip()

            content = str(
                operation.get("text", "")
            ).strip()

            if not section or not content:
                continue

            paragraphs = list(doc.paragraphs)
            section_index = None

            for index, paragraph in enumerate(paragraphs):

                if paragraph.text.strip().lower() == section.lower():
                    section_index = index
                    break

            if section_index is None:

                results.append(
                    f"Could not find the '{section}' section. "
                    "No content was added."
                )
                continue

            section_items = []

            for paragraph in paragraphs[section_index + 1:]:

                if heading_match(paragraph.text):
                    break

                if paragraph.text.strip():
                    section_items.append(paragraph)

            if any(
                content.lower() in paragraph.text.lower()
                for paragraph in section_items
            ):
                results.append(
                    f"That information already appears under {section}."
                )
                continue

            anchor = (
                section_items[-1]
                if section_items
                else paragraphs[section_index]
            )

            add_after(anchor, content)

            results.append(
                f"Added under {section}: {content}"
            )

        # REPLACE CONTENT
        elif kind == "replace":

            old = str(
                operation.get("old", "")
            ).strip()

            new = str(
                operation.get("new", "")
            ).strip()

            if not old or not new:
                continue

            done = False

            for paragraph in all_paragraphs(doc):

                if old in paragraph.text:

                    updated = paragraph.text.replace(
                        old,
                        new,
                        1
                    )

                    if paragraph.runs:

                        paragraph.runs[0].text = updated

                        for run in paragraph.runs[1:]:
                            run.text = ""

                    else:
                        paragraph.add_run(updated)

                    done = True
                    break

            if done:
                results.append(f"Updated: {old} → {new}")
            else:
                results.append(
                    f"Could not find this text: {old}"
                )

        # REMOVE CONTENT
        elif kind == "remove":

            target = str(
                operation.get("text", "")
            ).strip()

            if not target:
                continue

            done = False

            for paragraph in all_paragraphs(doc):

                if target in paragraph.text:

                    updated = paragraph.text.replace(
                        target,
                        "",
                        1
                    )

                    if paragraph.runs:

                        paragraph.runs[0].text = updated

                        for run in paragraph.runs[1:]:
                            run.text = ""

                    done = True
                    break

            if done:
                results.append(f"Removed: {target}")
            else:
                results.append(
                    f"Could not find this text: {target}"
                )

    return results
    # ============================================================
# COMPACT RESUME TO HELP FIT ONE PAGE
# ============================================================

def compact_docx(doc):

    for section in doc.sections:
        section.top_margin = Inches(0.42)
        section.bottom_margin = Inches(0.42)
        section.left_margin = Inches(0.55)
        section.right_margin = Inches(0.55)

    for paragraph in all_paragraphs(doc):

        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(1.5)
        paragraph.paragraph_format.line_spacing = 1.0

        for run in paragraph.runs:

            if (
                run.font.size is None
                or run.font.size.pt > 9
            ):
                run.font.size = Pt(9)

    return doc


# ============================================================
# CREATE PDF
# ============================================================

def make_pdf(docx_bytes):

    doc = Document(io.BytesIO(docx_bytes))
    buffer = io.BytesIO()

    pdf = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=13 * mm,
        leftMargin=13 * mm,
        topMargin=10 * mm,
        bottomMargin=10 * mm
    )

    styles = getSampleStyleSheet()

    normal = ParagraphStyle(
        "AINANormal",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8.3,
        leading=9.5,
        spaceAfter=2,
        alignment=TA_LEFT
    )

    heading = ParagraphStyle(
        "AINAHeading",
        parent=normal,
        fontName="Helvetica-Bold",
        fontSize=9.5,
        leading=11,
        spaceBefore=4,
        spaceAfter=2,
        textColor=colors.HexColor("#17365D")
    )

    story = []

    for paragraph in all_paragraphs(doc):

        value = paragraph.text.strip()

        if not value:
            continue

        safe = (
            value
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )

        style = (
            heading
            if heading_match(value)
            else normal
        )

        story.append(
            PDFParagraph(safe, style)
        )

    pdf.build(story)

    buffer.seek(0)

    return buffer.getvalue()


# ============================================================
# RENDER PDF PREVIEW
# ============================================================

def render_pdf(pdf_bytes):

    pdf = fitz.open(
        stream=pdf_bytes,
        filetype="pdf"
    )

    images = []

    for page in pdf:

        pix = page.get_pixmap(
            matrix=fitz.Matrix(1.2, 1.2),
            alpha=False
        )

        images.append(
            pix.tobytes("png")
        )

    pdf.close()

    return images


# ============================================================
# GEMINI JSON RESPONSE
# ============================================================

def gemini_json(prompt, audio_bytes=None):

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
            temperature=0.25,
        ),
    )

    if not response.text:
        raise ValueError(
            "AINA did not receive a usable AI response."
        )

    return json.loads(response.text)


# ============================================================
# AINA INTENT ROUTER
# ============================================================

def route_user_message(user_text, audio_bytes=None):

    current_resume = ""

    if st.session_state.docx_bytes:

        current_resume = resume_text(
            Document(
                io.BytesIO(
                    st.session_state.docx_bytes
                )
            )
        )

    history = st.session_state.messages[-8:]

    history_text = "\n".join(
        f"{message['role'].upper()}: {message['content']}"
        for message in history
    )

    prompt = f"""
You are AINA, the user's friendly personal AI assistant.

Understand Tamil, Tanglish, and English.
Reply in the same language style the user uses.

Be warm, practical, and concise.
Never claim a task was completed unless an operation
is provided and successfully applied.

Choose exactly one intent:

- "chat": answer a question or have a conversation.
  Do not edit the resume.

- "resume_edit": the user explicitly asks to add,
  change, or remove resume information.

- "make_one_page": the user asks to make the resume one page.

- "download_approval": the user clearly says yes to
  downloading the currently prepared resume.

- "other_task": request is outside available actions.
  Explain what you can help with or ask for needed input.

Resume editing rules:

- Do not invent qualifications, dates, skills,
  certificates, project details, or experience.

- If the user says add a project but has not supplied
  enough project facts, and the facts are not already
  in the resume or conversation, ask for the missing
  details in reply and return no operations.

- If the user asks to add a project and enough facts
  are available, add it to the Projects section as
  a concise factual entry.

- Only edit the resume when the user explicitly asks.

- Use operation types "add", "replace", or "remove".

- For add, use:
  {{"type":"add","section":"Projects","text":"..."}}

- For replace, use:
  {{"type":"replace","old":"exact text from resume","new":"replacement"}}

- For remove, use:
  {{"type":"remove","text":"exact text from resume"}}

- For make_one_page, set intent to make_one_page.
  Do not remove important content. Tell the user that
  layout compaction may need review.

- For download_approval, accept only clear affirmative
  approval to download, such as:
  "sari download pannu", "yes download", "download it".

- A question like "download pannalama?" is NOT approval.

- If the user asks a general question, answer it.
  Do not treat it as a resume edit.

Return JSON only in this shape:

{{
  "intent": "chat|resume_edit|make_one_page|download_approval|other_task",
  "reply": "AINA's response to the user",
  "operations": [],
  "needs_more_info": false
}}

Conversation so far:

{history_text}

Current resume text (if uploaded):

{current_resume[:12000]}

User message:

{user_text}
"""

    return gemini_json(prompt, audio_bytes)


# ============================================================
# TEXT TO SPEECH
# ============================================================

def speak(text, language_hint="en"):

    try:

        lang = (
            "ta"
            if re.search(r"[\u0B80-\u0BFF]", text)
            else "en"
        )

        output = io.BytesIO()

        gTTS(
            text=text[:1800],
            lang=lang
        ).write_to_fp(output)

        output.seek(0)

        return output.getvalue()

    except Exception:
        return None


# ============================================================
# PROCESS USER MESSAGE
# ============================================================

def process_user_message(text, audio_bytes=None):

    st.session_state.messages.append({
        "role": "user",
        "content": text
    })

    result = route_user_message(
        text,
        audio_bytes
    )

    intent = result.get("intent", "chat")

    reply = str(
        result.get(
            "reply",
            "I'm here. Tell me what you'd like help with."
        )
    )

    operations = result.get("operations", [])

    # RESUME EDIT
    if intent == "resume_edit":

        if not st.session_state.docx_bytes:

            reply = (
                "Please upload your existing resume first. "
                "Then I can update it for you."
            )

        elif operations:

            doc = Document(
                io.BytesIO(
                    st.session_state.docx_bytes
                )
            )

            results = apply_resume_operations(
                doc,
                operations
            )

            successful = [
                item
                for item in results
                if item.startswith((
                    "Added under",
                    "Updated:",
                    "Removed:"
                ))
            ]

            if successful:

                buffer = io.BytesIO()
                doc.save(buffer)

                st.session_state.docx_bytes = (
                    buffer.getvalue()
                )

                st.session_state.resume_changes.extend(
                    successful
                )

                st.session_state.download_approved = False

                reply += (
                    "\n\n" + "\n".join(successful)
                )

            else:

                reply += (
                    "\n\n" + "\n".join(results)
                )

        else:
            # AINA needs more information.
            # No resume change is made.
            pass

    # MAKE ONE PAGE
    elif intent == "make_one_page":

        if not st.session_state.docx_bytes:

            reply = (
                "Upload your existing resume first. "
                "Then I can help compact it into a one-page layout."
            )

        else:

            doc = Document(
                io.BytesIO(
                    st.session_state.docx_bytes
                )
            )

            compact_docx(doc)

            buffer = io.BytesIO()
            doc.save(buffer)

            st.session_state.docx_bytes = (
                buffer.getvalue()
            )

            st.session_state.download_approved = False

            reply += (
                "\n\nI applied compact margins, spacing "
                "and font sizing. Please review the preview: "
                "a one-page result is not guaranteed for "
                "every original layout."
            )

    # DOWNLOAD APPROVAL
    elif intent == "download_approval":

        if st.session_state.docx_bytes:

            st.session_state.download_approved = True

            reply = (
                "Okay! Your download is approved. "
                "The download buttons are now available below."
            )

        else:

            reply = (
                "There isn't a prepared resume to download yet. "
                "Upload your resume first."
            )

    st.session_state.messages.append({
        "role": "assistant",
        "content": reply
    })

    st.session_state.last_reply_audio = speak(reply)
    st.session_state.last_action_message = reply
    # ============================================================
# HEADER / AVATAR
# ============================================================

left, right = st.columns(
    [1, 3],
    vertical_alignment="center"
)

with left:

    # Keep aina_avatar.png in the same folder as app.py.

    if os.path.exists("aina_avatar.png"):

        st.image(
            "aina_avatar.png",
            use_container_width=True
        )

    else:

        st.markdown(
            """
            <div class="aina-glow"
                 style="text-align:center;font-size:5rem">
                🤖💙
            </div>
            """,
            unsafe_allow_html=True
        )

with right:

    st.title("AINA")

    st.markdown(
        """
        <p class="aina-subtitle">
            Your Personal AI Assistant · Tamil · Tanglish · English
        </p>
        """,
        unsafe_allow_html=True
    )

    st.markdown(
        """
        **Hi! I'm AINA. Speak to me naturally.
        I can chat, help with your career, and update
        your resume when you ask.**
        """
    )

st.divider()


# ============================================================
# SIDEBAR: RESUME UPLOAD
# ============================================================

with st.sidebar:

    st.header("📄 My Resume")

    uploaded = st.file_uploader(
        "Upload your existing resume",
        type=["pdf", "docx"]
    )

    if uploaded:

        raw = uploaded.getvalue()

        digest = hashlib.sha256(raw).hexdigest()

        if digest != st.session_state.resume_hash:

            try:

                with st.spinner(
                    "AINA is reading your resume..."
                ):

                    if uploaded.name.lower().endswith(".pdf"):

                        converted = pdf_to_docx(raw)

                    else:

                        converted = raw

                        Document(
                            io.BytesIO(converted)
                        )

                    st.session_state.docx_bytes = converted

                    st.session_state.resume_name = uploaded.name

                    st.session_state.resume_hash = digest

                    st.session_state.resume_changes = []

                    st.session_state.download_approved = False

                st.success("Resume uploaded.")

            except Exception as exc:

                st.error(
                    f"Could not read this file: {exc}"
                )

    if st.session_state.docx_bytes:

        st.success(
            f"Loaded: {st.session_state.resume_name}"
        )

        if st.button(
            "Clear resume",
            use_container_width=True
        ):

            reset_resume()
            st.rerun()

        st.caption(
            "Ask AINA to add a project, update a skill, "
            "or compact your resume."
        )


# ============================================================
# CHAT WITH AINA
# ============================================================

st.subheader("💬 Chat with AINA")

st.caption(
    "Ask questions or give a task. AINA will decide "
    "whether to answer or edit your resume."
)


# Display conversation history

for message in st.session_state.messages:

    with st.chat_message(
        message["role"],
        avatar=(
            "💙"
            if message["role"] == "assistant"
            else "🧑"
        )
    ):

        st.write(message["content"])


# ============================================================
# AINA VOICE RESPONSE
# ============================================================

if st.session_state.last_reply_audio:

    st.audio(
        st.session_state.last_reply_audio,
        format="audio/mp3"
    )


# ============================================================
# VOICE INPUT
# ============================================================

voice_col, hint_col = st.columns(
    [1, 2],
    vertical_alignment="center"
)

with voice_col:

    audio = st.audio_input(
        "🎙️ Speak to AINA",
        sample_rate=16000,
        key="aina_voice_input"
    )

with hint_col:

    st.markdown(
        """
        <div class="aina-card">
            <b>Try saying:</b><br>
            • AINA, explain AI Automation Developer.<br>
            • AINA, add my FoodChef project to my resume.<br>
            • AINA, make my resume one page.<br>
            • AINA, what skills should I learn next?
        </div>
        """,
        unsafe_allow_html=True
    )


# Process recorded voice

if audio:

    audio_bytes = audio.getvalue()

    digest = hashlib.sha256(
        audio_bytes
    ).hexdigest()

    if digest != st.session_state.last_audio_hash:

        try:

            with st.spinner(
                "AINA is listening and thinking..."
            ):

                process_user_message(
                    "Please listen to the attached voice message "
                    "and respond to the spoken request.",
                    audio_bytes
                )

                st.session_state.last_audio_hash = digest

            st.rerun()

        except Exception as exc:

            st.error(
                f"AINA voice error: {exc}"
            )


# ============================================================
# TEXT INPUT
# ============================================================

typed = st.chat_input(
    "You can also type a message to AINA..."
)

if typed:

    try:

        with st.spinner("AINA is thinking..."):

            process_user_message(typed)

        st.rerun()

    except Exception as exc:

        st.error(
            f"AINA error: {exc}"
        )


# ============================================================
# RESUME PREVIEW AND DOWNLOAD
# ============================================================

if st.session_state.docx_bytes:

    st.divider()

    st.subheader("📑 Resume workspace")

    doc = Document(
        io.BytesIO(
            st.session_state.docx_bytes
        )
    )

    current_text = resume_text(doc)

    with st.expander(
        "View extracted resume content",
        expanded=False
    ):

        st.text(current_text)


    # Show recent resume changes

    if st.session_state.resume_changes:

        st.markdown("**Recent resume changes**")

        for item in st.session_state.resume_changes[-10:]:

            st.write("✅ " + item)


    # Generate PDF preview

    try:

        pdf_bytes = make_pdf(
            st.session_state.docx_bytes
        )

        pages = render_pdf(pdf_bytes)

        st.markdown("**PDF preview**")

        st.caption(
            f"Preview contains {len(pages)} page(s)."
        )

        for index, page in enumerate(pages):

            st.image(
                page,
                caption=f"Page {index + 1}",
                use_container_width=True
            )

    except Exception as exc:

        st.warning(
            f"PDF preview could not be created: {exc}"
        )

        pdf_bytes = None


    # Download buttons appear only after approval.

    if st.session_state.download_approved:

        st.success(
            "AINA has received your download approval."
        )

        c1, c2 = st.columns(2)

        with c1:

            st.download_button(
                "⬇️ Download DOCX",
                data=st.session_state.docx_bytes,
                file_name="AINA_Updated_Resume.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                use_container_width=True
            )

        with c2:

            if pdf_bytes:

                st.download_button(
                    "⬇️ Download PDF",
                    data=pdf_bytes,
                    file_name="AINA_Updated_Resume.pdf",
                    mime="application/pdf",
                    use_container_width=True
                )

    else:

        st.info(
            'When your resume is ready, tell AINA: '
            '"Sari, download pannu." AINA will then enable '
            'the download buttons.'
        )


# ============================================================
# FOOTER
# ============================================================

st.divider()

st.caption(
    "AINA · Your personal assistant. "
    "It performs supported actions only and asks "
    "when information or permission is missing."
)
