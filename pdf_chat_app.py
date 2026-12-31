"""
Document Assistant: professional chatbot for your PDF, Word and Excel files

Chalane ka tarika (CMD mein):
  1. pip install -U streamlit google-genai pypdf openpyxl python-docx
  2. set GEMINI_API_KEY=aapki-key
  3. python -m streamlit run pdf_chat_app.py
"""

import hmac
import html
import json
import os

import streamlit as st
from docx import Document
from google import genai
from openpyxl import load_workbook
from pypdf import PdfReader

# ---- Settings: yahan apne hisaab se badlo ----
APP_NAME = "Document Assistant"
APP_TAGLINE = "Ask questions. Get answers straight from your files."

# Pehla model busy ho to agla apne aap try hota hai (sab free tier par hain)
MODELS = ["gemini-4-hydrogen", "gemini-3.8-flash", "gemini-3.6-flash"]

# Memory: poori baatcheet is file mein save hoti hai, app band karke kholne par bhi yaad rehti hai
HISTORY_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "chat_history.json")
# Har sawaal ke saath pichhle kitne messages bot ko yaad dilaye jaayein
MEMORY_MESSAGES = 30

# Kaun si files upload ho sakti hain
FILE_TYPES = ["pdf", "docx", "xlsx", "csv", "txt"]

SUGGESTIONS = [
    "Summarize these documents",
    "List the key details",
    "What dates are mentioned?",
]

st.set_page_config(page_title=APP_NAME, page_icon="📄", layout="centered")

# ---------- Design ----------
st.markdown(
    """
    <style>
      @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

      :root {
        --ink: #0b1f44;
        --text: #1f2937;
        --muted: #6b7280;
        --line: #e3e8f2;
        --surface: #ffffff;
        --indigo: #1d5bd8;
        --violet: #1d5bd8;
        --pink: #db2777;
        --teal: #0d9488;
        --amber: #f59e0b;
        --grad: linear-gradient(120deg, #0b1f44 0%, #123a8c 55%, #1d5bd8 100%);
      }

      html, body, .stApp, [data-testid="stSidebar"], button, input, textarea {
        font-family: 'Inter', 'Segoe UI', system-ui, sans-serif !important;
      }
      .stApp {
        color: var(--text);
        background:
          radial-gradient(900px 520px at 100% -10%, rgba(29,91,216,0.09), transparent 60%),
          #f4f6fb;
      }

      /* Streamlit ka apna header/menu chhupao */
      [data-testid="stHeader"] { background: transparent; }
      [data-testid="stDecoration"], [data-testid="stMainMenu"],
      .stAppDeployButton, #MainMenu, footer { display: none !important; }

      .block-container { max-width: 840px; padding-top: 2rem; padding-bottom: 7rem; }

      /* ----- Top banner ----- */
      .topbar {
        display: flex; align-items: center; justify-content: space-between; gap: 16px;
        background: var(--grad); border-radius: 20px; padding: 20px 24px; margin-bottom: 24px;
        box-shadow: 0 14px 34px rgba(11, 31, 68, 0.28);
        position: relative; overflow: hidden;
      }
      .topbar::after {
        content: ""; position: absolute; right: -60px; top: -80px; width: 240px; height: 240px;
        border-radius: 50%; background: rgba(255,255,255,0.07);
      }
      .brand { display: flex; align-items: center; gap: 14px; position: relative; z-index: 1; }
      .logo {
        width: 46px; height: 46px; border-radius: 13px;
        background: rgba(255,255,255,0.2); border: 1px solid rgba(255,255,255,0.4);
        color: #fff; display: flex; align-items: center; justify-content: center;
        font-weight: 700; font-size: 1.2rem;
      }
      .brand-name { font-size: 1.25rem; font-weight: 700; color: #fff; line-height: 1.2; letter-spacing: -0.01em; }
      .brand-tag  { font-size: 0.86rem; color: rgba(255,255,255,0.88); margin-top: 3px; }
      .status {
        display: inline-flex; align-items: center; gap: 8px; position: relative; z-index: 1;
        font-size: 0.8rem; font-weight: 600; color: #fff;
        background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.35);
        padding: 7px 14px; border-radius: 999px; white-space: nowrap;
        max-width: 240px; overflow: hidden; text-overflow: ellipsis;
      }
      .dot { width: 8px; height: 8px; border-radius: 50%; background: rgba(255,255,255,0.6); flex: none; }
      .dot.on { background: #4ade80; box-shadow: 0 0 0 3px rgba(74,222,128,0.3); }

      /* ----- Empty state ----- */
      .empty {
        background: var(--surface); border: 1px solid var(--line);
        border-radius: 20px; padding: 44px 36px; text-align: center;
        box-shadow: 0 10px 30px rgba(11,31,68,0.07);
      }
      .empty-icon {
        width: 64px; height: 64px; border-radius: 18px; margin: 0 auto 18px;
        background: var(--grad); display: flex; align-items: center; justify-content: center;
        font-size: 1.7rem; box-shadow: 0 10px 22px rgba(29,91,216,0.3);
      }
      .empty h2 { font-size: 1.4rem; font-weight: 700; color: var(--ink); margin: 0 0 8px; padding: 0; }
      .empty p  { color: var(--muted); font-size: 0.96rem; margin: 0 auto; max-width: 460px; }
      .steps { display: flex; gap: 14px; margin-top: 30px; text-align: left; }
      .step { flex: 1; border-radius: 14px; padding: 16px; border: 1px solid transparent; }
      .step .num {
        width: 30px; height: 30px; border-radius: 9px; color: #fff; font-weight: 700; font-size: 0.9rem;
        display: flex; align-items: center; justify-content: center; margin-bottom: 10px;
      }
      .step span { font-size: 0.9rem; font-weight: 600; color: var(--ink); }
      .step.s1, .step.s2, .step.s3 { background: #f1f5fd; border-color: #dce6f8; }
      .step.s1 .num, .step.s2 .num, .step.s3 .num { background: var(--indigo); }

      /* ----- Chat bubbles ----- */
      [data-testid="stChatMessage"] {
        background: transparent !important; padding: 0 !important;
        margin-bottom: 14px; gap: 0 !important; width: 100%;
      }
      [data-testid^="stChatMessageAvatar"] { display: none !important; }
      [data-testid="stChatMessageContent"] {
        background: var(--surface); border: 1px solid var(--line);
        border-left: 4px solid var(--violet);
        border-radius: 6px 18px 18px 18px; padding: 14px 18px;
        box-shadow: 0 6px 18px rgba(11,31,68,0.07);
        flex: 0 1 auto; max-width: 88%; width: fit-content;
        margin-right: auto; margin-left: 0;
      }
      [data-testid="stChatMessageContent"] p,
      [data-testid="stChatMessageContent"] li { color: var(--text); font-size: 0.96rem; line-height: 1.6; }
      [data-testid="stChatMessageContent"] strong { color: var(--indigo); }
      .who {
        font-size: 0.72rem; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase;
        color: var(--indigo); display: inline-block;
      }
      [data-testid="stChatMessage"]:has(.role-user) { justify-content: flex-end; }
      [data-testid="stChatMessage"]:has(.role-user) [data-testid="stChatMessageContent"] {
        background: linear-gradient(120deg, #123a8c, #1d5bd8); border: none;
        border-radius: 18px 6px 18px 18px;
        box-shadow: 0 8px 20px rgba(29,91,216,0.28);
        margin-left: auto; margin-right: 0;
      }
      [data-testid="stChatMessage"]:has(.role-user) [data-testid="stChatMessageContent"] p { color: #fff; }

      /* ----- Suggestions and buttons ----- */
      .hint { font-size: 0.82rem; font-weight: 600; color: var(--muted); margin: 8px 0 8px; }
      .stButton > button {
        border-radius: 12px; border: 1px solid #cfdcf5; background: var(--surface);
        color: var(--indigo); font-weight: 600; font-size: 0.86rem; padding: 0.55rem 0.8rem;
        box-shadow: 0 3px 10px rgba(11,31,68,0.06);
        transition: transform .15s, box-shadow .15s, background .15s, color .15s;
      }
      .stButton > button:hover {
        background: var(--indigo); color: #fff; border-color: transparent;
        transform: translateY(-1px); box-shadow: 0 8px 18px rgba(29,91,216,0.3);
      }
      .stButton > button:hover p { color: #fff; }

      /* ----- Input box ----- */
      [data-testid="stBottom"] > div, [data-testid="stBottomBlockContainer"] { background: transparent !important; }
      [data-testid="stChatInput"] {
        border-radius: 16px; border: 2px solid #cfdcf5; background: var(--surface);
        box-shadow: 0 10px 28px rgba(11,31,68,0.12);
      }
      [data-testid="stChatInput"]:focus-within { border-color: var(--violet); }
      [data-testid="stChatInput"] > div, [data-testid="stChatInput"] > div > div {
        border-color: transparent !important; background: transparent !important;
        box-shadow: none !important;
      }
      [data-testid="stChatInput"] textarea { color: var(--text) !important; background: transparent !important; }
      [data-testid="stChatInputSubmitButton"] {
        background: var(--indigo) !important; color: #fff !important; border-radius: 10px;
      }
      [data-testid="stChatInputSubmitButton"]:disabled { opacity: 0.45; }

      /* ----- Sidebar ----- */
      [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #081a3a 0%, #0b1f44 55%, #102c63 100%);
        border-right: none;
      }
      .side-title {
        font-size: 0.74rem; font-weight: 700; letter-spacing: 0.1em;
        text-transform: uppercase; color: #9db8ee; margin: 4px 0 10px;
      }
      [data-testid="stFileUploaderDropzone"] {
        background: rgba(255,255,255,0.08); border: 1.5px dashed rgba(157,184,238,0.55);
        border-radius: 14px;
      }
      [data-testid="stFileUploaderDropzone"] * { color: #dbe6fb !important; }
      [data-testid="stFileUploaderDropzone"] button {
        background: #fff !important; border: none !important; border-radius: 10px;
      }
      [data-testid="stFileUploaderDropzone"] button, [data-testid="stFileUploaderDropzone"] button * {
        color: var(--indigo) !important; font-weight: 600;
      }
      [data-testid="stSidebar"] [data-testid="stFileChip"],
      [data-testid="stSidebar"] [data-testid="stFileUploaderFile"] { background: #fff; border-radius: 10px; }
      [data-testid="stSidebar"] [data-testid="stFileChip"] *,
      [data-testid="stSidebar"] [data-testid="stFileUploaderFile"] * { color: #0b1f44 !important; }
      .doc-card {
        border: 1px solid rgba(255,255,255,0.18); border-radius: 14px; padding: 14px 16px;
        background: rgba(255,255,255,0.1); margin: 6px 0 14px;
      }
      .doc-name { font-weight: 700; color: #fff; font-size: 0.94rem; word-break: break-word; }
      .doc-meta { color: #7fe3b0; font-size: 0.8rem; margin-top: 4px; font-weight: 600; }
      [data-testid="stSidebar"] .stButton > button {
        background: rgba(255,255,255,0.12); color: #fff; border: 1px solid rgba(255,255,255,0.3);
        box-shadow: none;
      }
      [data-testid="stSidebar"] .stButton > button p { color: #fff; }
      [data-testid="stSidebar"] .stButton > button:hover { background: #fff; }
      [data-testid="stSidebar"] .stButton > button:hover p { color: var(--indigo); }
      .types { color: #9db8ee; font-size: 0.74rem; margin: -6px 0 12px; }
      .doc-card + .types, [data-testid="stSidebar"] .types:not(:first-of-type) { margin-top: 6px; }
      .utext { color: #fff; font-size: 0.95rem; line-height: 1.6; }
      .attach { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 8px; }
      .file-chip {
        background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.35);
        color: #fff; border-radius: 8px; padding: 3px 9px; font-size: 0.78rem; font-weight: 600;
      }
      [data-testid="stForm"] {
        background: var(--surface); border: 1px solid var(--line); border-radius: 16px;
        padding: 26px 26px 22px; max-width: 420px; margin: 40px auto 0;
        box-shadow: 0 10px 30px rgba(11,31,68,0.07);
      }
      [data-testid="stForm"] p, [data-testid="stForm"] label { color: var(--ink) !important; }
      [data-testid="stFormSubmitButton"] button {
        background: var(--indigo) !important; border: none !important; border-radius: 10px;
      }
      [data-testid="stFormSubmitButton"] button p { color: #fff !important; font-weight: 600; }
      .pending {
        color: #0b1f44; background: #dbe6fb; border-radius: 10px; padding: 9px 12px;
        font-size: 0.78rem; font-weight: 600; line-height: 1.45; margin: 0 0 12px;
      }
      .note { color: #9db8ee; font-size: 0.76rem; line-height: 1.5; margin-top: 18px; opacity: 0.85; }
    </style>
    """,
    unsafe_allow_html=True,
)


def read_pdf(file):
    """PDF: har page ka text, page number ke saath."""
    reader = PdfReader(file)
    parts = []
    for number, page in enumerate(reader.pages, start=1):
        text = (page.extract_text() or "").strip()
        parts.append(f"--- Page {number} ---\n{text}")
    count = len(reader.pages)
    return "\n\n".join(parts), f"PDF · {count} page{'s' if count != 1 else ''}"


def read_word(file):
    """Word (.docx): saare paragraph aur tables."""
    document = Document(file)
    parts = [p.text for p in document.paragraphs if p.text.strip()]
    for number, table in enumerate(document.tables, start=1):
        parts.append(f"--- Table {number} ---")
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            if any(cells):
                parts.append(" | ".join(cells))
    return "\n".join(parts), "Word document"


def read_excel(file):
    """Excel (.xlsx): har sheet ki har row, cell reference ke saath."""
    workbook = load_workbook(file, data_only=True, read_only=True)
    parts = []
    for sheet in workbook.worksheets:
        parts.append(f"--- Sheet: {sheet.title} ---")
        for number, row in enumerate(sheet.iter_rows(values_only=True), start=1):
            cells = ["" if value is None else str(value) for value in row]
            if any(cell.strip() for cell in cells):
                parts.append(f"Row {number}: " + " | ".join(cells))
    count = len(workbook.worksheets)
    workbook.close()
    return "\n".join(parts), f"Excel · {count} sheet{'s' if count != 1 else ''}"


def read_text(file):
    """Text ya CSV file."""
    data = file.read()
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        text = data.decode("latin-1", errors="replace")
    kind = "CSV file" if file.name.lower().endswith(".csv") else "Text file"
    return text, kind


def read_file(file):
    """File ke type ke hisaab se sahi reader chunta hai."""
    name = file.name.lower()
    if name.endswith(".pdf"):
        return read_pdf(file)
    if name.endswith(".docx"):
        return read_word(file)
    if name.endswith(".xlsx"):
        return read_excel(file)
    return read_text(file)


def has_real_text(text):
    """Markers (--- Page 1 --- jaise) hata kar dekho ki asli text hai ya nahi."""
    lines = [l for l in text.splitlines() if not l.startswith("--- ")]
    return bool("".join(lines).strip())


def build_context(docs):
    """Saari files ka text ek saath, har file ke naam ke saath."""
    sections = []
    for name, doc in docs.items():
        sections.append(f"===== FILE: {name} ({doc['meta']}) =====\n{doc['text']}")
    return "\n\n".join(sections)


def load_files(files):
    """Upload ki hui files padhta hai. Wapas deta hai: (padhi gayi files, dikkat wali files)."""
    docs, problems = {}, []
    for file in files:
        try:
            text, meta = read_file(file)
        except Exception as err:
            problems.append(f"{file.name}: could not be read ({err})")
            continue
        if not has_real_text(text):
            problems.append(
                f"{file.name}: no text found (it may be a scanned or empty file)"
            )
            continue
        docs[file.name] = {"text": text, "meta": meta}
    return docs, problems


def get_setting(name):
    """Setting ko environment ya deploy ke Secrets se padhta hai."""
    value = os.environ.get(name)
    if value:
        return value
    try:
        return str(st.secrets[name])
    except Exception:
        return ""


# Password set ho to app "client mode" mein chalta hai:
# login zaroori, aur har user ki baatcheet alag (file mein save nahi hoti).
APP_PASSWORD = get_setting("APP_PASSWORD")
PRIVATE_MODE = bool(APP_PASSWORD)

# Public demo: bina password ke internet par chalane ke liye.
# Tab har visitor ki baatcheet sirf uske apne browser session mein rehti hai (file mein save nahi hoti),
# aur ek session mein sawaalon ki seema hoti hai taaki free Gemini limit jaldi khatm na ho.
ON_CLOUD = os.path.abspath(__file__).startswith("/mount/src")  # Streamlit Community Cloud
PUBLIC_DEMO = get_setting("PUBLIC_DEMO").strip().lower() == "yes" or (ON_CLOUD and not PRIVATE_MODE)
MAX_DEMO_QUESTIONS = 15
SHARED_FILE_MEMORY = not PRIVATE_MODE and not PUBLIC_DEMO  # sirf apne computer par


def load_history():
    """Pichhli baatcheet file se wapas laata hai."""
    if not SHARED_FILE_MEMORY:
        return []
    try:
        with open(HISTORY_FILE, encoding="utf-8") as handle:
            data = json.load(handle)
        messages = []
        for m in data:
            if m.get("role") in ("user", "assistant") and isinstance(m.get("content"), str):
                entry = {"role": m["role"], "content": m["content"]}
                if isinstance(m.get("files"), list):
                    entry["files"] = [str(name) for name in m["files"]]
                messages.append(entry)
        return messages
    except (OSError, ValueError, TypeError, AttributeError):
        return []


def save_history(messages):
    """Baatcheet ko file mein save karta hai."""
    if not SHARED_FILE_MEMORY:
        return
    try:
        with open(HISTORY_FILE, "w", encoding="utf-8") as handle:
            json.dump(messages, handle, ensure_ascii=False, indent=2)
    except OSError:
        pass


def ask_gemini(client, context, history, question):
    """Sawaal Gemini ko bhejta hai. Ek model busy ho to agla try karta hai."""
    system_prompt = (
        "You are a professional document assistant. Answer ONLY from the files "
        "below. Find the exact value or detail the user asks for and state it "
        "clearly. Always say where it came from: the file name, plus the page "
        "number (PDF), sheet name and row (Excel) or section (Word). If several "
        "files contain relevant information, combine them and name each source. "
        "If the answer is not in the files, say plainly that it was not found; "
        "never guess. You also remember the earlier conversation: if the user "
        "told you something before or refers to an earlier question or answer, "
        "use that. Reply in the same language the user writes in (Hindi, "
        "Hinglish or English). Keep answers short and well organised.\n\n"
        + context
    )

    # Pichhli thodi baatcheet saath bhejo taaki bot ko context yaad rahe
    lines = []
    for message in history[-MEMORY_MESSAGES:]:
        speaker = "User" if message["role"] == "user" else "Assistant"
        lines.append(f"{speaker}: {message['content']}")
    lines.append(f"User: {question}")
    prompt = (
        "Conversation so far is below. Answer the last User message.\n\n"
        + "\n".join(lines)
    )

    last_error = None
    for model in MODELS:
        try:
            interaction = client.interactions.create(
                model=model,
                system_instruction=system_prompt,
                input=prompt,
            )
            return interaction.output_text
        except Exception as err:
            last_error = err
    raise last_error


def show_message(role, content, files=None):
    with st.chat_message(role):
        if role == "user":
            safe = html.escape(content).replace("\n", "<br>")
            chips = ""
            if files:
                chips = '<div class="attach">' + "".join(
                    f'<span class="file-chip">📎 {html.escape(name)}</span>'
                    for name in files
                ) + "</div>"
            st.markdown(
                f'<span class="role-user"></span>{chips}<div class="utext">{safe}</div>',
                unsafe_allow_html=True,
            )
        else:
            st.markdown('<div class="who">Assistant</div>', unsafe_allow_html=True)
            st.markdown(content)


# ---------- State ----------
if "messages" not in st.session_state:
    st.session_state.messages = load_history()
if "docs" not in st.session_state:
    st.session_state.docs = {}
if "problems" not in st.session_state:
    st.session_state.problems = []
if "pending" not in st.session_state:
    st.session_state.pending = None
if "uploader_id" not in st.session_state:
    st.session_state.uploader_id = 0
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False

# ---------- Login (sirf tab jab APP_PASSWORD set ho) ----------
if PRIVATE_MODE and not st.session_state.logged_in:
    st.markdown(
        f"""
        <div class="topbar">
          <div class="brand">
            <div class="logo">{html.escape(APP_NAME[:1])}</div>
            <div>
              <div class="brand-name">{html.escape(APP_NAME)}</div>
              <div class="brand-tag">{html.escape(APP_TAGLINE)}</div>
            </div>
          </div>
          <span class="status"><span class="dot"></span>Locked</span>
        </div>
        <style>[data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {{ display: none; }}</style>
        """,
        unsafe_allow_html=True,
    )
    with st.form("login"):
        st.markdown("**Sign in**")
        entered = st.text_input("Password", type="password", placeholder="Enter the access password")
        submitted = st.form_submit_button("Continue", use_container_width=True)
    if submitted:
        if hmac.compare_digest(entered.encode(), APP_PASSWORD.encode()):
            st.session_state.logged_in = True
            st.rerun()
        else:
            st.error("Incorrect password. Please try again.")
    st.stop()

# ---------- Sidebar ----------
with st.sidebar:
    st.markdown('<div class="side-title">Documents</div>', unsafe_allow_html=True)
    uploaded = st.file_uploader(
        "Upload files",
        type=FILE_TYPES,
        accept_multiple_files=True,
        label_visibility="collapsed",
        key=f"uploader_{st.session_state.uploader_id}",
    )
    st.markdown(
        '<div class="types">PDF · Word (.docx) · Excel (.xlsx) · CSV · TXT</div>',
        unsafe_allow_html=True,
    )

    # Files tab tak box mein rehti hain jab tak sawaal bhej na diya jaaye (Enter).
    # Enter dabate hi woh padhi jaati hain aur box khaali ho jaata hai.
    if uploaded:
        count = len(uploaded)
        st.markdown(
            f'<div class="pending">{count} file{"s" if count != 1 else ""} attached. '
            "Add more if you like, then type your question and press Enter.</div>",
            unsafe_allow_html=True,
        )

    for problem in st.session_state.problems:
        st.error(problem)

    if st.session_state.docs:
        total = sum(len(d["text"]) for d in st.session_state.docs.values())
        if total > 400_000:
            st.warning(
                "These files are large. Answers may be slow and the free limit "
                "can run out quickly."
            )

    if st.session_state.messages:
        count = len(st.session_state.messages) // 2
        st.markdown(
            f'<div class="types">Memory: {count} question{"s" if count != 1 else ""} in this chat</div>',
            unsafe_allow_html=True,
        )
        if st.button("Clear chat history", use_container_width=True):
            st.session_state.messages = []
            save_history([])
            st.rerun()

    if PRIVATE_MODE:
        if st.button("Sign out", use_container_width=True):
            st.session_state.clear()
            st.rerun()

    st.markdown(
        '<div class="note">'
        + ("Public demo. " if PUBLIC_DEMO else "")
        + "File text is sent to Google Gemini to generate "
        "answers. Avoid uploading confidential files.</div>",
        unsafe_allow_html=True,
    )

doc_names = list(st.session_state.docs)

# ---------- Top bar ----------
if uploaded:
    count = len(uploaded)
    status = (
        f'<span class="status"><span class="dot on"></span>'
        f"{count} file{'s' if count != 1 else ''} attached</span>"
    )
elif len(doc_names) == 1:
    label = html.escape(doc_names[0])
    status = f'<span class="status"><span class="dot on"></span>{label}</span>'
elif doc_names:
    status = (
        f'<span class="status"><span class="dot on"></span>'
        f"{len(doc_names)} documents</span>"
    )
else:
    status = '<span class="status"><span class="dot"></span>No document</span>'

st.markdown(
    f"""
    <div class="topbar">
      <div class="brand">
        <div class="logo">{html.escape(APP_NAME[:1])}</div>
        <div>
          <div class="brand-name">{html.escape(APP_NAME)}</div>
          <div class="brand-tag">{html.escape(APP_TAGLINE)}</div>
        </div>
      </div>
      {status}
    </div>
    """,
    unsafe_allow_html=True,
)

# ---------- Key check ----------
# Deploy hone par key "Secrets" se aati hai; use environment mein rakh do
if not os.environ.get("GEMINI_API_KEY"):
    try:
        os.environ["GEMINI_API_KEY"] = st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass

if not os.environ.get("GEMINI_API_KEY"):
    st.error(
        "GEMINI_API_KEY is not set. Run this in CMD first, then start the app "
        "again:\n\n`set GEMINI_API_KEY=your-key`"
    )
    st.stop()

# ---------- Empty state ----------
if not doc_names and not uploaded:
    st.markdown(
        """
        <div class="empty">
          <div class="empty-icon">📄</div>
          <h2>Chat with your documents</h2>
          <p>Upload PDF, Word or Excel files from the panel on the left, one
          or many, and ask for any name, number, date or detail. Every answer
          tells you which file it came from.</p>
          <div class="steps">
            <div class="step s1"><div class="num">1</div><span>Upload your files</span></div>
            <div class="step s2"><div class="num">2</div><span>Ask in Hindi or English</span></div>
            <div class="step s3"><div class="num">3</div><span>Get the exact answer</span></div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

# ---------- Chat ----------
typed = st.chat_input("Ask a question about your documents...")
question = typed or st.session_state.pending
st.session_state.pending = None

if uploaded:
    listed = ", ".join(f"**{file.name}**" for file in uploaded)
    show_message(
        "assistant",
        f"Attached: {listed}. Type your question and press Enter, in Hindi or English.",
    )
elif len(doc_names) == 1:
    show_message(
        "assistant",
        f"I'm using **{doc_names[0]}**. Ask me anything about it, in Hindi or English.",
    )
else:
    listed = ", ".join(f"**{name}**" for name in doc_names)
    show_message(
        "assistant",
        f"I'm using {len(doc_names)} files: {listed}. Ask me anything about them, "
        "in Hindi or English.",
    )

if not st.session_state.messages and not question:
    st.markdown('<div class="hint">Try one of these</div>', unsafe_allow_html=True)
    columns = st.columns(len(SUGGESTIONS))
    for column, suggestion in zip(columns, SUGGESTIONS):
        if column.button(suggestion, use_container_width=True):
            st.session_state.pending = suggestion
            st.rerun()

for message in st.session_state.messages:
    show_message(message["role"], message["content"], message.get("files"))

if question and PUBLIC_DEMO:
    asked = sum(1 for m in st.session_state.messages if m["role"] == "user")
    if asked >= MAX_DEMO_QUESTIONS:
        st.info(
            f"This is a public demo, limited to {MAX_DEMO_QUESTIONS} questions per visit. "
            "Please contact us for a full version."
        )
        question = None

if question:
    # Enter dabaya gaya: box ki files ab padho. Nayi files purani ki jagah le leti hain.
    sent_files = False
    sent_names = []
    if uploaded:
        new_docs, problems = load_files(uploaded)
        st.session_state.problems = problems
        if new_docs:
            st.session_state.docs = new_docs
            sent_names = list(new_docs)
        st.session_state.uploader_id += 1  # agle refresh par box khaali
        sent_files = True

    show_message("user", question, sent_names)

    answer = None
    with st.chat_message("assistant"):
        st.markdown('<div class="who">Assistant</div>', unsafe_allow_html=True)
        if not st.session_state.docs:
            st.error(
                "None of the attached files could be read. Please upload a PDF, "
                "Word or Excel file that contains text."
            )
        else:
            with st.spinner("Reading your documents..."):
                try:
                    client = genai.Client()
                    answer = ask_gemini(
                        client,
                        build_context(st.session_state.docs),
                        st.session_state.messages,
                        question,
                    )
                except Exception as err:
                    st.error(
                        "The answer could not be generated right now. Please try "
                        f"again in a moment.\n\nDetails: {err}"
                    )
            if answer:
                st.markdown(answer)

    if answer:
        user_entry = {"role": "user", "content": question}
        if sent_names:
            user_entry["files"] = sent_names
        st.session_state.messages.append(user_entry)
        st.session_state.messages.append({"role": "assistant", "content": answer})
        save_history(st.session_state.messages)
        if sent_files:
            st.rerun()  # upload box khaali karke screen taaza karo
