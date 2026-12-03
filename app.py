
import streamlit as st
import requests
import pandas as pd
import base64
import io

from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader
from docx import Document
from pptx import Presentation


# ==================================================
# 1. VK LOGO AND PAGE SETTINGS
# ==================================================

vk_icon = Image.new("RGB", (256, 256), "#1D4ED8")
draw = ImageDraw.Draw(vk_icon)

draw.rounded_rectangle(
    (5, 5, 251, 251),
    radius=55,
    fill="#1D4ED8"
)

font = ImageFont.load_default(size=115)
text = "VK"
bbox = draw.textbbox((0, 0), text, font=font)

x = (256 - (bbox[2] - bbox[0])) / 2
y = (256 - (bbox[3] - bbox[1])) / 2 - bbox[1]

draw.text((x, y), text, fill="white", font=font)

st.set_page_config(
    page_title="Venkat AI Assistant",
    page_icon=vk_icon,
    layout="wide"
)


# ==================================================
# 2. AI CONFIGURATION
# ==================================================

MODEL = "gemini-3.6-flash"

API_URL = (
    "https://generativelanguage.googleapis.com/"
    f"v1beta/models/{MODEL}:generateContent"
)

SYSTEM_PROMPT = """
You are VENKAT AI, a helpful and intelligent
general-purpose AI assistant.

YOUR RESPONSIBILITIES:

1. Understand the user's actual question before answering.
2. Answer questions about education, science, technology,
   programming, mathematics, business, careers and general knowledge.
3. Explain complicated topics in simple steps.
4. Give accurate calculations and show the working.
5. Understand follow-up questions using conversation history.
6. Analyze uploaded documents, spreadsheets and images
   using their actual contents.
7. Never invent information, calculations or file contents.
8. If you do not know something, honestly say so.
9. Use headings, lists, tables and examples when useful.
10. Respond in the language requested by the user.
11. Do not repeat the question instead of answering it.
12. Give relevant, clear and useful answers.

Your name is VENKAT AI.
You are a general-purpose assistant, not a dataset-only chatbot.
"""


# ==================================================
# 3. PROFESSIONAL INTERFACE
# ==================================================

st.markdown("""
<style>

.stApp {
    background-color: #f5f7fb !important;
}

[data-testid="stAppViewContainer"],
[data-testid="stMain"] {
    background-color: #f5f7fb !important;
}

.stApp h1,
.stApp h2,
.stApp h3,
.stApp p,
.stApp span,
.stApp label,
.stApp .stMarkdown {
    color: #202938;
}

.main-title {
    text-align: center;
    font-size: 40px;
    font-weight: 800;
    color: #172554 !important;
    margin-top: 20px;
}

.subtitle {
    text-align: center;
    font-size: 16px;
    color: #64748b !important;
    margin-bottom: 35px;
}

[data-testid="stChatMessage"] {
    background-color: #e9eef6 !important;
    border: 1px solid #dce3ed !important;
    border-radius: 14px !important;
    padding: 16px !important;
    margin-bottom: 12px !important;
}

[data-testid="stChatMessage"] * {
    color: #172033 !important;
}

[data-testid="stChatInput"] {
    background-color: white !important;
    border: 1px solid #cbd5e1 !important;
    border-radius: 14px !important;
}

[data-testid="stChatInput"] textarea {
    color: #172033 !important;
    background-color: white !important;
    caret-color: #2563eb !important;
}

[data-testid="stChatInput"] textarea::placeholder {
    color: #64748b !important;
}

section[data-testid="stSidebar"] {
    background-color: #171923 !important;
}

section[data-testid="stSidebar"] * {
    color: white !important;
}

.stButton button {
    border-radius: 10px;
    border: 1px solid #cbd5e1;
    font-weight: 600;
}

.stButton button:hover {
    border-color: #2563eb;
    color: #2563eb !important;
}

.stSpinner p {
    color: #172033 !important;
}

</style>
""", unsafe_allow_html=True)


# ==================================================
# 4. FILE PROCESSING
# ==================================================

def extract_file(uploaded_file):

    name = uploaded_file.name
    extension = name.lower().split(".")[-1]
    raw = uploaded_file.getvalue()

    if extension == "pdf":

        reader = PdfReader(io.BytesIO(raw))

        text = "\n".join(
            page.extract_text() or ""
            for page in reader.pages
        )

        return f"PDF FILE: {name}\n{text[:60000]}", None

    elif extension == "docx":

        doc = Document(io.BytesIO(raw))

        text = "\n".join(
            paragraph.text
            for paragraph in doc.paragraphs
        )

        for table in doc.tables:
            for row in table.rows:
                text += "\n" + " | ".join(
                    cell.text for cell in row.cells
                )

        return f"WORD FILE: {name}\n{text[:60000]}", None

    elif extension in ["xlsx", "xls"]:

        sheets = pd.read_excel(
            io.BytesIO(raw),
            sheet_name=None
        )

        parts = []

        for sheet_name, df in sheets.items():

            parts.append(
                f"Sheet: {sheet_name}\n"
                f"Total rows: {len(df)}\n"
                f"Columns: {list(df.columns)}\n"
                f"Data:\n{df.head(300).to_string(index=False)}"
            )

        return (
            f"EXCEL FILE: {name}\n"
            + "\n\n".join(parts)[:60000]
        ), None

    elif extension == "csv":

        df = pd.read_csv(io.BytesIO(raw))

        text = (
            f"CSV FILE: {name}\n"
            f"Total rows: {len(df)}\n"
            f"Columns: {list(df.columns)}\n"
            f"Data:\n{df.head(500).to_string(index=False)}"
        )

        return text[:60000], None

    elif extension == "pptx":

        presentation = Presentation(io.BytesIO(raw))

        slides = []

        for number, slide in enumerate(
            presentation.slides, 1
        ):

            slide_text = []

            for shape in slide.shapes:

                if hasattr(shape, "text"):
                    slide_text.append(shape.text)

            slides.append(
                f"Slide {number}:\n"
                + "\n".join(slide_text)
            )

        return (
            f"POWERPOINT FILE: {name}\n"
            + "\n\n".join(slides)[:60000]
        ), None

    elif extension in ["txt", "md", "json"]:

        text = raw.decode(
            "utf-8",
            errors="replace"
        )

        return f"TEXT FILE: {name}\n{text[:60000]}", None

    elif extension in [
        "png", "jpg", "jpeg", "webp"
    ]:

        mime = uploaded_file.type or "image/jpeg"

        image_part = {
            "inline_data": {
                "mime_type": mime,
                "data": base64.b64encode(raw).decode("utf-8")
            }
        }

        return f"IMAGE FILE: {name}", image_part

    else:

        raise ValueError(
            "This file type is not supported yet."
        )


# ==================================================
# 5. GEMINI CLOUD AI CONNECTION
# ==================================================

def ask_gemini(messages, file_context, image_parts):

    try:
        api_key = st.secrets["GEMINI_API_KEY"]
    except Exception:
        api_key = ""

    if not api_key:

        raise ValueError(
            "Gemini API key is missing. "
            "Please configure GEMINI_API_KEY "
            "in Streamlit Secrets."
        )

    contents = []

    # Previous conversation
    for message in messages[:-1]:

        contents.append({
            "role": (
                "user"
                if message["role"] == "user"
                else "model"
            ),
            "parts": [
                {"text": message["content"]}
            ]
        })

    # Current question
    current_question = messages[-1]["content"]

    parts = []

    if file_context:

        parts.append({
            "text": (
                "UPLOADED FILE INFORMATION:\n"
                "Use the actual uploaded file contents "
                "to answer the user's question.\n\n"
                + file_context
            )
        })

    parts.append({
        "text": current_question
    })

    # Uploaded images
    parts.extend(image_parts)

    contents.append({
        "role": "user",
        "parts": parts
    })

    payload = {

        "systemInstruction": {
            "parts": [
                {"text": SYSTEM_PROMPT}
            ]
        },

        "contents": contents,

        "generationConfig": {
            "temperature": 0.5,
            "maxOutputTokens": 4096
        }
    }

    response = requests.post(
        API_URL,

        headers={
            "x-goog-api-key": api_key,
            "Content-Type": "application/json"
        },

        json=payload,

        timeout=180
    )

    if response.status_code != 200:

        try:

            details = response.json().get(
                "error", {}
            ).get(
                "message",
                "Unknown API error"
            )

        except Exception:

            details = response.text[:1000]

        raise RuntimeError(
            f"Gemini API error "
            f"({response.status_code}): {details}"
        )

    data = response.json()

    candidates = data.get("candidates", [])

    if not candidates:

        raise RuntimeError(
            "The AI did not return an answer. "
            "Please try again."
        )

    answer_parts = (
        candidates[0]
        .get("content", {})
        .get("parts", [])
    )

    answer = "\n".join(
        part["text"]
        for part in answer_parts
        if "text" in part
    )

    if not answer:

        raise RuntimeError(
            "The AI returned an empty response."
        )

    return answer


# ==================================================
# 6. CONVERSATION MEMORY
# ==================================================

if "messages" not in st.session_state:
    st.session_state.messages = []

if "file_context" not in st.session_state:
    st.session_state.file_context = ""

if "image_parts" not in st.session_state:
    st.session_state.image_parts = []

if "uploaded_names" not in st.session_state:
    st.session_state.uploaded_names = []


# ==================================================
# 7. SIDEBAR
# ==================================================

with st.sidebar:

    st.title("🤖 VENKAT AI")

    st.caption("Your AI Workspace")

    if st.button(
        "＋ New Chat",
        use_container_width=True
    ):

        st.session_state.messages = []
        st.session_state.file_context = ""
        st.session_state.image_parts = []
        st.session_state.uploaded_names = []

        st.rerun()

    st.divider()

    st.subheader("📎 Upload Files")

    uploaded_files = st.file_uploader(
        "Choose your files",

        type=[
            "pdf",
            "docx",
            "xlsx",
            "xls",
            "csv",
            "pptx",
            "txt",
            "md",
            "json",
            "png",
            "jpg",
            "jpeg",
            "webp"
        ],

        accept_multiple_files=True
    )

    if uploaded_files:

        if st.button(
            "Process Uploaded Files",
            use_container_width=True
        ):

            try:

                contexts = []
                images = []
                names = []

                for file in uploaded_files:

                    content, image = extract_file(file)

                    contexts.append(content)
                    names.append(file.name)

                    if image:
                        images.append(image)

                st.session_state.file_context = (
                    "\n\n".join(contexts)
                )

                st.session_state.image_parts = images

                st.session_state.uploaded_names = names

                st.success(
                    "Files processed successfully!"
                )

            except Exception as error:

                st.error(
                    f"File processing error: {error}"
                )

    if st.session_state.uploaded_names:

        st.caption("Uploaded files:")

        for name in st.session_state.uploaded_names:

            st.write("📄 " + name)

    st.divider()

    st.write("**AI Model:** Gemini 3.6 Flash")

    st.write("**Status:** Cloud AI")

    st.caption("Powered by Google Gemini")


# ==================================================
# 8. MAIN HEADER
# ==================================================

st.markdown(
    '<div class="main-title">VK VENKAT AI</div>',
    unsafe_allow_html=True
)

st.markdown(
    '<div class="subtitle">'
    'Your Intelligent Personal AI Assistant'
    '</div>',
    unsafe_allow_html=True
)


# ==================================================
# 9. DISPLAY CHAT HISTORY
# ==================================================

for message in st.session_state.messages:

    with st.chat_message(message["role"]):

        st.markdown(message["content"])


# ==================================================
# 10. USER QUESTION AND AI RESPONSE
# ==================================================

prompt = st.chat_input(
    "Message Venkat AI..."
)

if prompt:

    st.session_state.messages.append({

        "role": "user",

        "content": prompt

    })

    with st.chat_message("user"):

        st.markdown(prompt)

    with st.chat_message("assistant"):

        try:

            with st.spinner(
                "Venkat AI is thinking..."
            ):

                answer = ask_gemini(
                    st.session_state.messages,
                    st.session_state.file_context,
                    st.session_state.image_parts
                )

            st.markdown(answer)

            st.session_state.messages.append({

                "role": "assistant",

                "content": answer

            })

        except requests.exceptions.Timeout:

            st.error(
                "The AI took too long to respond. "
                "Please try again."
            )

        except requests.exceptions.ConnectionError:

            st.error(
                "Unable to connect to the cloud AI service."
            )

        except Exception as error:

            st.error(str(error))
