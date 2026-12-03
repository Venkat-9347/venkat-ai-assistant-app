
import streamlit as st
import requests
import pandas as pd
import io
import base64
import json
from pypdf import PdfReader
from docx import Document
from pptx import Presentation


# ==========================================
# PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="VENKAT AI ASSISTANT",
    page_icon="🆅",
    layout="wide"
)


# ==========================================
# GEMINI CONFIGURATION
# ==========================================

MODEL = "gemini-3.5-flash-lite"

API_URL = (
    f"https://generativelanguage.googleapis.com/v1beta/"
    f"models/{MODEL}:streamGenerateContent?alt=sse"
)

API_KEY = st.secrets.get("GEMINI_API_KEY", "")


# ==========================================
# SYSTEM PROMPT
# ==========================================

SYSTEM_PROMPT = """
You are VENKAT AI ASSISTANT, a helpful general-purpose AI assistant.

Your responsibilities:

1. Answer questions clearly, accurately and naturally.
2. Support general knowledge, education, technology, programming,
   mathematics, science, business and everyday questions.
3. Understand different ways of asking the same question.
4. Remember conversation context and understand follow-up questions.
5. Explain difficult topics step by step using simple language.
6. Provide examples, calculations and structured answers when useful.
7. Analyse uploaded PDF, Excel, CSV, Word, PowerPoint, text and image files.
8. Answer questions using the actual contents of uploaded files.
9. Never invent figures, columns, facts or results from uploaded files.
10. If information is missing, explain what is missing.
11. If you are unsure, say so instead of making up an answer.
12. Keep simple answers short and detailed answers clear.

You are VENKAT AI ASSISTANT.
Be friendly, professional and helpful.
"""


# ==========================================
# BLACK AND WHITE DESIGN
# ==========================================

st.markdown("""
<style>

.stApp {
    background-color: #000000;
    color: #ffffff;
}

header[data-testid="stHeader"] {
    background-color: #000000;
}

section[data-testid="stSidebar"] {
    background-color: #080808;
}

section[data-testid="stSidebar"] * {
    color: #ffffff !important;
}

h1, h2, h3, h4, p, label, span {
    color: #ffffff;
}

[data-testid="stChatMessage"] {
    background-color: #111111;
    border: 1px solid #292929;
    border-radius: 12px;
    padding: 12px;
}

[data-testid="stChatInput"] {
    background-color: #111111;
}

[data-testid="stChatInput"] textarea {
    color: #ffffff !important;
    background-color: #111111 !important;
}

.stTextInput input,
.stTextArea textarea {
    color: #ffffff !important;
    background-color: #111111 !important;
}

.stButton button {
    background-color: #ffffff;
    color: #000000;
    border-radius: 8px;
    border: none;
    font-weight: bold;
}

.stButton button:hover {
    background-color: #dddddd;
    color: #000000;
}

[data-testid="stFileUploader"] {
    background-color: #111111;
    border: 1px solid #333333;
    border-radius: 10px;
    padding: 10px;
}

[data-testid="stFileUploader"] * {
    color: #ffffff !important;
}

hr {
    border-color: #333333;
}

</style>
""", unsafe_allow_html=True)


# ==========================================
# SESSION STATE
# ==========================================

if "messages" not in st.session_state:
    st.session_state.messages = []


# ==========================================
# SIDEBAR
# ==========================================

with st.sidebar:

    st.title("🆅 VENKAT AI")
    st.caption("Your personal AI assistant")

    st.divider()

    if st.button("＋ New Chat", use_container_width=True):
        st.session_state.messages = []
        st.rerun()

    st.divider()

    st.markdown("### Assistant Status")

    if API_KEY:
        st.success("Gemini API key detected")
    else:
        st.error("Gemini API key is missing")

    st.caption(f"Model: {MODEL}")

    st.divider()
    st.caption("VENKAT AI ASSISTANT")


# ==========================================
# FILE EXTRACTION
# ==========================================

def extract_uploaded_file(uploaded_file):

    filename = uploaded_file.name
    extension = filename.lower().split(".")[-1]
    file_bytes = uploaded_file.getvalue()

    parts = []

    try:

        # IMAGE FILES

        if extension in ["png", "jpg", "jpeg", "webp"]:

            mime_types = {
                "png": "image/png",
                "jpg": "image/jpeg",
                "jpeg": "image/jpeg",
                "webp": "image/webp"
            }

            parts.append({
                "inline_data": {
                    "mime_type": mime_types[extension],
                    "data": base64.b64encode(
                        file_bytes
                    ).decode("utf-8")
                }
            })

            return parts

        # PDF FILES

        elif extension == "pdf":

            reader = PdfReader(io.BytesIO(file_bytes))

            pages = []

            for page_number, page in enumerate(
                reader.pages,
                start=1
            ):

                page_text = page.extract_text() or ""

                if page_text.strip():
                    pages.append(
                        f"Page {page_number}:\n{page_text}"
                    )

            content = "\n\n".join(pages)

            parts.append({
                "text": (
                    f"PDF FILE: {filename}\n"
                    f"CONTENT:\n{content[:100000]}"
                )
            })

        # TEXT FILES

        elif extension in [
            "txt", "md", "json", "py", "html", "log"
        ]:

            content = file_bytes.decode(
                "utf-8",
                errors="replace"
            )

            parts.append({
                "text": (
                    f"FILE: {filename}\n"
                    f"CONTENT:\n{content[:100000]}"
                )
            })

        # CSV FILES

        elif extension == "csv":

            df = pd.read_csv(io.BytesIO(file_bytes))

            content = df.head(1000).to_string(
                index=False
            )

            parts.append({
                "text": (
                    f"CSV FILE: {filename}\n"
                    f"ROWS: {len(df)}\n"
                    f"COLUMNS: {list(df.columns)}\n"
                    f"DATA:\n{content}"
                )
            })

        # EXCEL FILES

        elif extension in ["xlsx", "xls"]:

            excel = pd.ExcelFile(
                io.BytesIO(file_bytes)
            )

            for sheet in excel.sheet_names:

                df = pd.read_excel(
                    excel,
                    sheet_name=sheet
                )

                content = df.head(1000).to_string(
                    index=False
                )

                parts.append({
                    "text": (
                        f"EXCEL FILE: {filename}\n"
                        f"SHEET: {sheet}\n"
                        f"TOTAL ROWS: {len(df)}\n"
                        f"COLUMNS: {list(df.columns)}\n"
                        f"DATA:\n{content}"
                    )
                })

        # WORD FILES

        elif extension == "docx":

            document = Document(
                io.BytesIO(file_bytes)
            )

            paragraphs = [
                p.text for p in document.paragraphs
            ]

            tables = []

            for table in document.tables:

                for row in table.rows:

                    tables.append(
                        " | ".join(
                            cell.text for cell in row.cells
                        )
                    )

            content = (
                "\n".join(paragraphs)
                + "\n"
                + "\n".join(tables)
            )

            parts.append({
                "text": (
                    f"WORD FILE: {filename}\n"
                    f"CONTENT:\n{content[:100000]}"
                )
            })

        # POWERPOINT FILES

        elif extension == "pptx":

            presentation = Presentation(
                io.BytesIO(file_bytes)
            )

            slide_text = []

            for number, slide in enumerate(
                presentation.slides,
                start=1
            ):

                for shape in slide.shapes:

                    if (
                        hasattr(shape, "text")
                        and shape.text.strip()
                    ):

                        slide_text.append(
                            f"Slide {number}: {shape.text}"
                        )

            parts.append({
                "text": (
                    f"POWERPOINT FILE: {filename}\n"
                    + "\n".join(slide_text)[:100000]
                )
            })

        else:

            parts.append({
                "text": f"Unsupported file format: {filename}"
            })

    except Exception as error:

        parts.append({
            "text": (
                f"Could not read {filename}: {str(error)}"
            )
        })

    return parts


# ==========================================
# GEMINI STREAMING FUNCTION
# ==========================================

def stream_gemini(contents):

    headers = {
        "Content-Type": "application/json",
        "x-goog-api-key": API_KEY
    }

    payload = {
        "systemInstruction": {
            "parts": [
                {"text": SYSTEM_PROMPT}
            ]
        },
        "contents": contents,
        "generationConfig": {
            "maxOutputTokens": 2048
        }
    }

    response = requests.post(
        API_URL,
        headers=headers,
        json=payload,
        stream=True,
        timeout=(15, 120)
    )

    if response.status_code != 200:

        try:

            error_data = response.json()

            error_message = error_data.get(
                "error", {}
            ).get(
                "message",
                response.text
            )

        except Exception:

            error_message = response.text[:1000]

        response.close()

        raise RuntimeError(
            f"Gemini API error ({response.status_code}): "
            f"{error_message}"
        )

    received_text = False

    try:

        for line in response.iter_lines(
            decode_unicode=True
        ):

            if not line:
                continue

            if isinstance(line, bytes):

                line = line.decode(
                    "utf-8",
                    errors="replace"
                )

            if not line.startswith("data:"):
                continue

            data = line[5:].strip()

            if not data or data == "[DONE]":
                continue

            try:

                chunk = json.loads(data)

                candidates = chunk.get(
                    "candidates",
                    []
                )

                if not candidates:
                    continue

                content = candidates[0].get(
                    "content",
                    {}
                )

                for part in content.get("parts", []):

                    text_chunk = part.get("text", "")

                    if text_chunk:
                        received_text = True
                        yield text_chunk

            except json.JSONDecodeError:
                continue

    finally:

        response.close()

    if not received_text:
        raise RuntimeError(
            "Gemini returned an empty response."
        )


# ==========================================
# MAIN SCREEN
# ==========================================

st.title("🆅 VENKAT AI ASSISTANT")

st.caption(
    "Ask anything. Learn, explore, analyse and create."
)

st.divider()


# ==========================================
# FILE UPLOAD
# ==========================================

uploaded_files = st.file_uploader(
    "Upload your files",
    type=[
        "pdf",
        "xlsx",
        "xls",
        "csv",
        "docx",
        "pptx",
        "txt",
        "md",
        "json",
        "py",
        "html",
        "log",
        "png",
        "jpg",
        "jpeg",
        "webp"
    ],
    accept_multiple_files=True,
    key="file_uploader"
)

if uploaded_files:
    st.caption(
        f"{len(uploaded_files)} file(s) selected."
    )


# ==========================================
# DISPLAY CHAT HISTORY
# ==========================================

for message in st.session_state.messages:

    with st.chat_message(message["role"]):
        st.markdown(message["content"])


# ==========================================
# CHAT INPUT
# ==========================================

user_prompt = st.chat_input(
    "Message VENKAT AI..."
)


if user_prompt:

    if not API_KEY:

        st.error(
            "Gemini API key is missing. "
            "Please check Streamlit Secrets."
        )

    else:

        # DISPLAY USER MESSAGE

        with st.chat_message("user"):

            st.markdown(user_prompt)

            if uploaded_files:

                for file in uploaded_files:
                    st.caption(f"📎 {file.name}")

        st.session_state.messages.append({
            "role": "user",
            "content": user_prompt
        })

        # BUILD CONVERSATION HISTORY

        contents = []

        previous_messages = (
            st.session_state.messages[-13:-1]
        )

        for message in previous_messages:

            role = (
                "user"
                if message["role"] == "user"
                else "model"
            )

            contents.append({
                "role": role,
                "parts": [
                    {"text": message["content"]}
                ]
            })

        # BUILD CURRENT MESSAGE

        current_parts = [
            {"text": user_prompt}
        ]

        # ADD UPLOADED FILES

        if uploaded_files:

            for uploaded_file in uploaded_files:

                file_parts = extract_uploaded_file(
                    uploaded_file
                )

                current_parts.append({
                    "text": (
                        "Please analyse this uploaded file: "
                        f"{uploaded_file.name}"
                    )
                })

                current_parts.extend(file_parts)

        contents.append({
            "role": "user",
            "parts": current_parts
        })

        # GENERATE ANSWER

        with st.chat_message("assistant"):

            try:

                answer = st.write_stream(
                    stream_gemini(contents)
                )

                if not answer:

                    answer = (
                        "I could not generate a response. "
                        "Please try again."
                    )

                    st.markdown(answer)

                st.session_state.messages.append({
                    "role": "assistant",
                    "content": answer
                })

            except requests.exceptions.Timeout:

                error_message = (
                    "The Gemini API took too long to respond. "
                    "Please try again."
                )

                st.error(error_message)

                st.session_state.messages.append({
                    "role": "assistant",
                    "content": error_message
                })

            except requests.exceptions.RequestException as error:

                error_message = (
                    f"Connection problem: {str(error)}"
                )

                st.error(error_message)

                st.session_state.messages.append({
                    "role": "assistant",
                    "content": error_message
                })

            except Exception as error:

                error_message = str(error)

                st.error(error_message)

                st.session_state.messages.append({
                    "role": "assistant",
                    "content": error_message
                })
