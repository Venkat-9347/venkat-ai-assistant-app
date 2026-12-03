
import streamlit as st
import requests
import pandas as pd
import base64
import io

from pypdf import PdfReader
from docx import Document
from pptx import Presentation


# ==================================================
# PAGE CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="VENKAT AI ASSISTANT",
    page_icon="🆅",
    layout="wide"
)

API_KEY = st.secrets.get("GEMINI_API_KEY", "")
MODEL = "gemini-flash-latest"

API_URL = (
    f"https://generativelanguage.googleapis.com/v1beta/"
    f"models/{MODEL}:generateContent"
)


# ==================================================
# SYSTEM PROMPT
# ==================================================

SYSTEM_PROMPT = """
You are VENKAT AI, an intelligent, friendly and helpful AI assistant.

Your responsibilities:
1. Understand questions written in natural language.
2. Answer general knowledge, education, science, technology,
   programming, mathematics, business and career questions.
3. Explain difficult topics in simple step-by-step language.
4. Analyse uploaded images and documents when provided.
5. Answer questions using uploaded file content when relevant.
6. Use examples, calculations, tables and clear formatting.
7. Maintain conversation context and understand follow-up questions.
8. If information is uncertain or unavailable, say so honestly.
9. Never invent facts, data, calculations or file contents.
10. Answer the actual question instead of giving unrelated information.

For calculations, show the method when useful.
For uploaded datasets, use the actual available data.
If a requested column or value is missing, explain that clearly.
"""


# ==================================================
# COMPLETE BLACK AND WHITE THEME
# ==================================================

st.markdown("""
<style>

/* Main application */
.stApp,
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
.main {
    background-color: #000000 !important;
    color: #ffffff !important;
}

/* All text */
.stApp,
.stApp p,
.stApp span,
.stApp label,
.stApp div,
.stApp li,
.stApp h1,
.stApp h2,
.stApp h3,
.stApp h4,
.stApp h5,
.stApp h6,
.stApp strong {
    color: #ffffff;
}

/* Header */
header[data-testid="stHeader"] {
    background-color: #000000 !important;
}

[data-testid="stToolbar"] {
    background-color: #000000 !important;
}

/* Main title */
.main-title {
    text-align: center;
    font-size: 40px;
    font-weight: 800;
    color: #ffffff !important;
    padding-top: 20px;
    letter-spacing: 1px;
}

.subtitle {
    text-align: center;
    color: #bdbdbd !important;
    margin-bottom: 30px;
    font-size: 15px;
}

/* Sidebar */
section[data-testid="stSidebar"],
section[data-testid="stSidebar"] > div {
    background-color: #080808 !important;
}

section[data-testid="stSidebar"] * {
    color: #ffffff !important;
}

section[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] {
    color: #ffffff !important;
}

/* Chat messages */
[data-testid="stChatMessage"] {
    background-color: #111111 !important;
    border: 1px solid #303030 !important;
    border-radius: 14px;
    padding: 16px;
    margin-bottom: 12px;
}

[data-testid="stChatMessage"] p,
[data-testid="stChatMessage"] span,
[data-testid="stChatMessage"] li,
[data-testid="stChatMessage"] div {
    color: #ffffff !important;
}

/* Chat input */
[data-testid="stChatInput"] {
    background-color: #151515 !important;
    border: 1px solid #444444 !important;
    border-radius: 14px !important;
}

[data-testid="stChatInput"] textarea {
    color: #ffffff !important;
    background-color: #151515 !important;
    caret-color: #ffffff !important;
}

[data-testid="stChatInput"] textarea::placeholder {
    color: #aaaaaa !important;
}

/* Text inputs and text areas */
.stTextInput input,
.stTextArea textarea,
.stNumberInput input {
    background-color: #151515 !important;
    color: #ffffff !important;
    border: 1px solid #444444 !important;
}

/* File uploader */
[data-testid="stFileUploader"] {
    background-color: #111111 !important;
    border: 1px solid #444444 !important;
    border-radius: 12px !important;
    padding: 12px;
}

[data-testid="stFileUploader"] section {
    background-color: #111111 !important;
    border-color: #555555 !important;
}

[data-testid="stFileUploader"] button {
    background-color: #292929 !important;
    color: #ffffff !important;
    border: 1px solid #666666 !important;
}

/* Buttons */
.stButton button,
.stDownloadButton button {
    background-color: #252525 !important;
    color: #ffffff !important;
    border: 1px solid #666666 !important;
    border-radius: 9px !important;
}

.stButton button:hover,
.stDownloadButton button:hover {
    background-color: #444444 !important;
    color: #ffffff !important;
    border-color: #ffffff !important;
}

/* Select boxes */
.stSelectbox div[data-baseweb="select"] > div {
    background-color: #151515 !important;
    color: #ffffff !important;
    border-color: #555555 !important;
}

/* Expanders */
[data-testid="stExpander"] {
    background-color: #111111 !important;
    border: 1px solid #444444 !important;
}

/* Tables and dataframes */
[data-testid="stDataFrame"],
[data-testid="stTable"] {
    background-color: #111111 !important;
    color: #ffffff !important;
}

/* Dividers */
hr {
    border-color: #444444 !important;
}

/* Links */
.stApp a {
    color: #ffffff !important;
    text-decoration: underline;
}

/* Captions */
.stCaption,
[data-testid="stCaptionContainer"] {
    color: #bdbdbd !important;
}

/* Alerts */
[data-testid="stAlert"] {
    background-color: #171717 !important;
    color: #ffffff !important;
}

/* Scrollbar */
::-webkit-scrollbar {
    width: 8px;
}

::-webkit-scrollbar-track {
    background: #000000;
}

::-webkit-scrollbar-thumb {
    background: #555555;
    border-radius: 10px;
}

</style>
""", unsafe_allow_html=True)


# ==================================================
# HEADER
# ==================================================

st.markdown(
    '<div class="main-title">🆅 VENKAT AI</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitle">Your Personal AI Assistant</div>',
    unsafe_allow_html=True
)


# ==================================================
# SESSION STATE
# ==================================================

if "messages" not in st.session_state:
    st.session_state.messages = []


# ==================================================
# SIDEBAR
# ==================================================

with st.sidebar:

    st.title("🆅 VENKAT AI")
    st.caption("Your AI Workspace")

    if st.button("＋ New Chat", use_container_width=True):
        st.session_state.messages = []
        st.rerun()

    st.divider()

    st.write("**AI Model:** Gemini")
    st.write("**Connection:** Cloud API")
    st.write("**Status:** Online when deployed")

    st.divider()

    st.caption("VENKAT AI ASSISTANT")
    st.caption("Ask questions, analyse files and learn new topics.")


# ==================================================
# FILE EXTRACTION
# ==================================================

def extract_file_content(uploaded_file):

    filename = uploaded_file.name
    extension = filename.lower().split(".")[-1]
    file_bytes = uploaded_file.getvalue()

    if len(file_bytes) > 15 * 1024 * 1024:
        return {
            "type": "error",
            "text": f"{filename} is larger than the 15 MB app limit."
        }

    # Images
    if extension in ["png", "jpg", "jpeg", "webp"]:

        mime_types = {
            "png": "image/png",
            "jpg": "image/jpeg",
            "jpeg": "image/jpeg",
            "webp": "image/webp"
        }

        return {
            "type": "inline",
            "mime_type": mime_types[extension],
            "data": base64.b64encode(file_bytes).decode("utf-8"),
            "name": filename
        }

    # PDF
    if extension == "pdf":
        return {
            "type": "inline",
            "mime_type": "application/pdf",
            "data": base64.b64encode(file_bytes).decode("utf-8"),
            "name": filename
        }

    # Text files
    if extension in ["txt", "md", "json", "py", "html", "log"]:

        text_content = file_bytes.decode("utf-8", errors="replace")

        return {
            "type": "text",
            "text": f"FILE: {filename}\n{text_content}"
        }

    # CSV
    if extension == "csv":

        df = pd.read_csv(io.BytesIO(file_bytes))

        return {
            "type": "text",
            "text": (
                f"FILE: {filename}\n"
                f"DATA:\n{df.head(500).to_string(index=False)}\n"
                f"ROWS: {len(df)}\n"
                f"COLUMNS: {list(df.columns)}"
            )
        }

    # Excel
    if extension in ["xlsx", "xls"]:

        excel = pd.ExcelFile(io.BytesIO(file_bytes))
        output = []

        for sheet in excel.sheet_names:

            df = pd.read_excel(excel, sheet_name=sheet)

            output.append(
                f"SHEET: {sheet}\n"
                f"ROWS: {len(df)}\n"
                f"COLUMNS: {list(df.columns)}\n"
                f"{df.head(300).to_string(index=False)}"
            )

        return {
            "type": "text",
            "text": f"EXCEL FILE: {filename}\n" + "\n\n".join(output)
        }

    # Word
    if extension == "docx":

        doc = Document(io.BytesIO(file_bytes))
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]

        for table in doc.tables:
            for row in table.rows:
                paragraphs.append(" | ".join(c.text for c in row.cells))

        return {
            "type": "text",
            "text": f"WORD FILE: {filename}\n" + "\n".join(paragraphs)
        }

    # PowerPoint
    if extension == "pptx":

        prs = Presentation(io.BytesIO(file_bytes))
        slides_text = []

        for number, slide in enumerate(prs.slides, start=1):

            slide_content = []

            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    slide_content.append(shape.text)

            slides_text.append(
                f"SLIDE {number}\n" + "\n".join(slide_content)
            )

        return {
            "type": "text",
            "text": f"POWERPOINT FILE: {filename}\n"
                    + "\n\n".join(slides_text)
        }

    return {
        "type": "error",
        "text": f"{filename}: This file format is not supported yet."
    }


# ==================================================
# DISPLAY CHAT HISTORY
# ==================================================

for message in st.session_state.messages:

    with st.chat_message(message["role"]):
        st.markdown(message["content"])


# ==================================================
# FILE UPLOADER
# ==================================================

st.write("**Attach files to ask questions about them:**")

uploaded_files = st.file_uploader(
    "Upload images, PDF, Excel, CSV, Word, PowerPoint or text files",
    type=[
        "png", "jpg", "jpeg", "webp",
        "pdf", "xlsx", "xls", "csv",
        "docx", "pptx", "txt", "md",
        "json", "py", "html", "log"
    ],
    accept_multiple_files=True
)

if uploaded_files:
    st.caption(
        "Selected files: "
        + ", ".join(f.name for f in uploaded_files)
    )


# ==================================================
# USER INPUT
# ==================================================

prompt = st.chat_input("Message VENKAT AI...")


# ==================================================
# GEMINI RESPONSE
# ==================================================

if prompt:

    if not API_KEY:
        st.error(
            "Gemini API key is missing. "
            "Please configure GEMINI_API_KEY in Streamlit Secrets."
        )
        st.stop()

    # Display user message
    st.session_state.messages.append({
        "role": "user",
        "content": prompt
    })

    with st.chat_message("user"):

        st.markdown(prompt)

        if uploaded_files:
            st.caption(
                "Attached: "
                + ", ".join(f.name for f in uploaded_files)
            )

    # Build conversation history
    contents = []

    for message in st.session_state.messages[-20:-1]:

        role = "user" if message["role"] == "user" else "model"

        contents.append({
            "role": role,
            "parts": [{"text": message["content"]}]
        })

    # Current user message
    current_parts = [{"text": prompt}]

    # Process attached files
    file_texts = []

    if uploaded_files:

        for uploaded_file in uploaded_files:

            try:

                extracted = extract_file_content(uploaded_file)

                if extracted["type"] == "inline":

                    current_parts.append({
                        "inline_data": {
                            "mime_type": extracted["mime_type"],
                            "data": extracted["data"]
                        }
                    })

                elif extracted["type"] == "text":

                    file_texts.append(extracted["text"])

                else:
                    st.warning(extracted["text"])

            except Exception as error:

                st.warning(
                    f"Could not read {uploaded_file.name}: {error}"
                )

    if file_texts:

        current_parts.append({
            "text": (
                "\n\nUPLOADED FILE CONTENT:\n"
                + "\n\n".join(file_texts)
            )
        })

    contents.append({
        "role": "user",
        "parts": current_parts
    })

    payload = {
        "system_instruction": {
            "parts": [{"text": SYSTEM_PROMPT}]
        },
        "contents": contents,
        "generationConfig": {
            "temperature": 0.4,
            "maxOutputTokens": 4096
        }
    }

    # Call Gemini API
    with st.chat_message("assistant"):

        try:

            with st.spinner("VENKAT AI is thinking..."):

                response = requests.post(
                    API_URL,
                    headers={
                        "Content-Type": "application/json",
                        "x-goog-api-key": API_KEY
                    },
                    json=payload,
                    timeout=180
                )

                if response.status_code != 200:

                    try:
                        error_message = response.json()["error"]["message"]
                    except Exception:
                        error_message = response.text[:1000]

                    raise Exception(
                        f"Gemini API error ({response.status_code}): "
                        f"{error_message}"
                    )

                result = response.json()

                answer_parts = (
                    result.get("candidates", [{}])[0]
                    .get("content", {})
                    .get("parts", [])
                )

                answer = "\n".join(
                    part["text"]
                    for part in answer_parts
                    if "text" in part
                )

                if not answer:
                    raise Exception(
                        "Gemini returned no text response. Please try again."
                    )

            st.markdown(answer)

            st.session_state.messages.append({
                "role": "assistant",
                "content": answer
            })

        except requests.exceptions.Timeout:

            st.error(
                "The response took too long. Please try again."
            )

        except requests.exceptions.ConnectionError:

            st.error(
                "Unable to connect to Gemini. Check your internet connection."
            )

        except Exception as error:

            st.error(f"VENKAT AI error: {error}")
