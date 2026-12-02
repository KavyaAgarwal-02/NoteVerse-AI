import streamlit as st
import os, json, uuid, datetime, fitz, docx, openpyxl, pytesseract
from pptx import Presentation
from PIL import Image
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_chroma import Chroma
from langchain_community.embeddings import HuggingFaceEmbeddings
from langchain_google_genai import ChatGoogleGenerativeAI
import sqlite3
import time as time_module
import pandas as pd
import hashlib
import re

st.set_page_config(page_title="NoteVerse AI", page_icon="✨", layout="wide", initial_sidebar_state="collapsed")

def inject_custom_css():
    st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    /* Hide default sidebar & toggle */
    [data-testid="stSidebar"], [data-testid="collapsedControl"] {
        display: none !important;
    }

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif;
    }

    /* Subtle AI-inspired neural network + glowing gradient background */
    .stApp {
        background-color: #080c1f;
        background-image:
            radial-gradient(circle at 15% 20%, rgba(139, 92, 246, 0.22) 0%, transparent 42%),
            radial-gradient(circle at 85% 15%, rgba(34, 211, 238, 0.16) 0%, transparent 38%),
            radial-gradient(circle at 50% 85%, rgba(184, 169, 255, 0.14) 0%, transparent 45%),
            url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='600' height='600' viewBox='0 0 600 600'%3E%3Cg stroke='rgba(184,169,255,0.07)' stroke-width='1' fill='none'%3E%3Cpath d='M50 80 L180 140 L310 60 L460 150 L560 90'/%3E%3Cpath d='M80 260 L210 210 L350 290 L490 220 L570 310'/%3E%3Cpath d='M40 440 L170 390 L300 480 L440 410 L550 490'/%3E%3Cpath d='M180 140 L210 210 L170 390'/%3E%3Cpath d='M310 60 L350 290 L300 480'/%3E%3Cpath d='M460 150 L490 220 L440 410'/%3E%3C/g%3E%3Cg fill='rgba(34,211,238,0.16)'%3E%3Ccircle cx='50' cy='80' r='2.5'/%3E%3Ccircle cx='180' cy='140' r='3'/%3E%3Ccircle cx='310' cy='60' r='2.5'/%3E%3Ccircle cx='460' cy='150' r='3'/%3E%3Ccircle cx='210' cy='210' r='2.5'/%3E%3Ccircle cx='350' cy='290' r='3'/%3E%3Ccircle cx='490' cy='220' r='2.5'/%3E%3Ccircle cx='170' cy='390' r='2.5'/%3E%3Ccircle cx='300' cy='480' r='3'/%3E%3Ccircle cx='440' cy='410' r='2.5'/%3E%3C/g%3E%3C/svg%3E");
        background-attachment: fixed;
        color: #f1f5f9;
    }

    /* Floating subtle particles */
    .stApp::before {
        content: "";
        position: fixed;
        inset: 0;
        pointer-events: none;
        background-image:
            radial-gradient(2px 2px at 12% 28%, rgba(184, 169, 255, 0.45), transparent),
            radial-gradient(2px 2px at 38% 72%, rgba(34, 211, 238, 0.4), transparent),
            radial-gradient(2.5px 2.5px at 67% 34%, rgba(139, 92, 246, 0.45), transparent),
            radial-gradient(2px 2px at 88% 64%, rgba(34, 211, 238, 0.35), transparent),
            radial-gradient(1.5px 1.5px at 24% 85%, rgba(184, 169, 255, 0.4), transparent);
        animation: floatParticles 18s ease-in-out infinite alternate;
        z-index: 0;
    }

    @keyframes floatParticles {
        0% { transform: translateY(0px) translateX(0px); opacity: 0.65; }
        100% { transform: translateY(-18px) translateX(10px); opacity: 0.95; }
    }

    @keyframes fadeSlideUp {
        from { opacity: 0; transform: translateY(10px); }
        to { opacity: 1; transform: translateY(0); }
    }

    .block-container {
        padding-top: 1.25rem !important;
        padding-bottom: 3rem !important;
        max-width: 1240px !important;
        position: relative;
        z-index: 1;
    }

    /* Top Navigation Bar */
    .nv-navbar {
        background: rgba(17, 23, 54, 0.68);
        backdrop-filter: blur(18px);
        -webkit-backdrop-filter: blur(18px);
        border: 1px solid rgba(184, 169, 255, 0.22);
        border-radius: 18px;
        padding: 0.85rem 1.25rem;
        margin-bottom: 1.25rem;
        box-shadow: 0 10px 32px rgba(4, 8, 24, 0.45), inset 0 1px 0 rgba(255, 255, 255, 0.06);
        display: flex;
        align-items: center;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 0.75rem;
        animation: fadeSlideUp 0.4s ease-out;
    }
    .nv-brand {
        display: flex;
        align-items: center;
        gap: 0.65rem;
        font-weight: 800;
        font-size: 1.25rem;
        letter-spacing: -0.02em;
        background: linear-gradient(135deg, #e0d7ff 0%, #a78bfa 50%, #22d3ee 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
    }
    .nv-badge {
        background: rgba(139, 92, 246, 0.18);
        border: 1px solid rgba(184, 169, 255, 0.3);
        color: #e2e8f0;
        padding: 0.28rem 0.75rem;
        border-radius: 999px;
        font-size: 0.8rem;
        font-weight: 600;
    }

    /* Glassmorphism Cards */
    .nv-card {
        background: rgba(17, 23, 54, 0.58);
        backdrop-filter: blur(16px);
        -webkit-backdrop-filter: blur(16px);
        border: 1px solid rgba(184, 169, 255, 0.18);
        border-radius: 16px;
        padding: 1.2rem 1.35rem;
        margin-bottom: 1rem;
        box-shadow: 0 8px 28px rgba(4, 8, 24, 0.35);
        transition: transform 0.25s ease, border-color 0.25s ease, box-shadow 0.25s ease;
        animation: fadeSlideUp 0.45s ease-out;
    }
    .nv-card:hover {
        transform: translateY(-3px);
        border-color: rgba(34, 211, 238, 0.45);
        box-shadow: 0 14px 36px rgba(34, 211, 238, 0.12), 0 8px 24px rgba(139, 92, 246, 0.16);
    }
    .nv-kpi-label {
        font-size: 0.78rem;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        color: #b8a9ff;
        font-weight: 600;
        margin-bottom: 0.35rem;
    }
    .nv-kpi-value {
        font-size: 1.85rem;
        font-weight: 800;
        color: #f8fafc;
        line-height: 1.15;
    }
    .nv-kpi-sub {
        font-size: 0.8rem;
        color: #94a3b8;
        margin-top: 0.3rem;
    }

    /* Buttons */
    .stButton > button, .stFormSubmitButton > button {
        background: linear-gradient(135deg, rgba(139, 92, 246, 0.85), rgba(79, 70, 229, 0.85)) !important;
        color: #ffffff !important;
        border: 1px solid rgba(184, 169, 255, 0.35) !important;
        border-radius: 12px !important;
        font-weight: 600 !important;
        padding: 0.5rem 1.05rem !important;
        transition: all 0.22s ease !important;
        box-shadow: 0 4px 14px rgba(139, 92, 246, 0.25) !important;
    }
    .stButton > button:hover, .stFormSubmitButton > button:hover {
        transform: translateY(-2px) !important;
        border-color: rgba(34, 211, 238, 0.7) !important;
        box-shadow: 0 6px 20px rgba(34, 211, 238, 0.28) !important;
    }
    .stButton > button[kind="secondary"] {
        background: rgba(20, 27, 61, 0.65) !important;
        border: 1px solid rgba(184, 169, 255, 0.22) !important;
        box-shadow: none !important;
    }

    /* Expanders, Chat, File Uploader, Inputs */
    [data-testid="stExpander"], [data-testid="stFileUploader"], [data-testid="stChatMessage"] {
        background: rgba(17, 23, 54, 0.52) !important;
        backdrop-filter: blur(14px) !important;
        border: 1px solid rgba(184, 169, 255, 0.16) !important;
        border-radius: 14px !important;
    }
    [data-testid="stChatMessage"] {
        padding: 0.85rem 1.1rem !important;
        margin-bottom: 0.65rem !important;
    }
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea,
    .stSelectbox > div > div,
    .stMultiSelect > div > div,
    .stDateInput > div > div > input,
    .stNumberInput > div > div > input {
        background: rgba(12, 17, 42, 0.75) !important;
        border: 1px solid rgba(184, 169, 255, 0.22) !important;
        border-radius: 10px !important;
        color: #f1f5f9 !important;
    }

    /* Progress bar accent */
    .stProgress > div > div > div > div {
        background: linear-gradient(90deg, #8b5cf6 0%, #22d3ee 100%) !important;
        border-radius: 999px !important;
    }

    /* Responsive mobile adjustments */
    @media (max-width: 768px) {
        .block-container {
            padding-left: 0.75rem !important;
            padding-right: 0.75rem !important;
        }
        .nv-navbar {
            padding: 0.75rem 0.9rem;
        }
        .nv-kpi-value {
            font-size: 1.45rem;
        }
    }
    </style>
    """, unsafe_allow_html=True)

NAV_PAGES = [
    "📚 Study & Chat",
    "📝 Quiz",
    "📊 Progress",
    "🧠 Smart Planner",
    "⏰ Reminders",
]

def render_top_navbar(username, paths):
    if "active_page" not in st.session_state:
        st.session_state.active_page = NAV_PAGES[0]

    reminders_df = load_reminders(paths["db_path"])
    due_today_cnt, overdue_cnt = 0, 0
    if not reminders_df.empty:
        today_str = str(datetime.date.today())
        due_today_cnt = int(((reminders_df["due_date"] == today_str) & (reminders_df["completed"] == 0)).sum())
        overdue_cnt = int(((reminders_df["due_date"] < today_str) & (reminders_df["completed"] == 0)).sum())

    st.markdown(f"""
    <div class="nv-navbar">
        <div class="nv-brand">✨ NoteVerse AI</div>
        <div style="display:flex; align-items:center; gap:0.5rem; flex-wrap:wrap;">
            <span class="nv-badge">👤 {username}</span>
        </div>
    </div>
    """, unsafe_allow_html=True)

    nav_cols = st.columns([1.2, 0.9, 1.0, 1.25, 1.05, 0.85, 0.95])
    for idx, p_name in enumerate(NAV_PAGES):
        with nav_cols[idx]:
            is_active = st.session_state.active_page == p_name
            if st.button(
                p_name,
                key=f"nav_{idx}",
                use_container_width=True,
                type="primary" if is_active else "secondary",
            ):
                st.session_state.active_page = p_name
                st.rerun()

    with nav_cols[5]:
        alert_total = due_today_cnt + overdue_cnt
        alert_label = f"🔔 {alert_total}" if alert_total > 0 else "🔔 0"
        with st.popover(alert_label, use_container_width=True):
            st.markdown("**Reminder Alerts**")
            if overdue_cnt > 0:
                st.error(f"⏰ {overdue_cnt} overdue reminder(s)")
            if due_today_cnt > 0:
                st.warning(f"📌 {due_today_cnt} due today")
            if alert_total == 0:
                st.success("All caught up!")
            if st.button("Open Reminders", key="nav_open_rem", use_container_width=True):
                st.session_state.active_page = "⏰ Reminders"
                st.rerun()

    with nav_cols[6]:
        if st.button("🔁 Switch", key="nav_switch_user", use_container_width=True, help="End session / switch user"):
            st.session_state.clear()
            st.rerun()

    return st.session_state.active_page

GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
if not GEMINI_API_KEY:
    st.error("Configure GEMINI_API_KEY in Streamlit Secrets or your environment.")
    st.stop()

BASE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "app_data")
USERS_DIR = os.path.join(BASE_DIR, "users")
os.makedirs(USERS_DIR, exist_ok=True)

# ================= HELPERS =================
def get_user_paths(session_id):
    user_dir = os.path.join(USERS_DIR, uuid.UUID(session_id).hex)
    paths = {
        "user_dir": user_dir,
        "upload_dir": os.path.join(user_dir, "uploads"),
        "images_dir": os.path.join(user_dir, "images"),
        "vectordb_dir": os.path.join(user_dir, "vectordb"),
        "chats_dir": os.path.join(user_dir, "chats"),
        "db_path": os.path.join(user_dir, "student_data.db"),
    }
    for key, p in paths.items():
        if key not in ("db_path", "user_dir"):
            os.makedirs(p, exist_ok=True)
    os.makedirs(user_dir, exist_ok=True)
    return paths

def list_chats(chats_dir):
    chats = []
    for fname in os.listdir(chats_dir):
        if fname.endswith(".json"):
            with open(os.path.join(chats_dir, fname), "r") as f:
                data = json.load(f)
                chats.append({"id": fname[:-5], "title": data.get("title", "New Chat"),
                               "created_at": data.get("created_at", "")})
    chats.sort(key=lambda c: c["created_at"], reverse=True)
    return chats

def load_chat(chats_dir, chat_id):
    path = os.path.join(chats_dir, f"{chat_id}.json")
    if os.path.exists(path):
        with open(path, "r") as f:
            return json.load(f)
    return {"title": "New Chat", "created_at": str(datetime.datetime.now()), "messages": []}

def save_chat(chats_dir, chat_id, chat_data):
    path = os.path.join(chats_dir, f"{chat_id}.json")
    with open(path, "w") as f:
        json.dump(chat_data, f)

def new_chat_id():
    return str(uuid.uuid4())[:8]

def get_available_files(upload_dir):
    if not os.path.exists(upload_dir):
        return []
    return sorted([f for f in os.listdir(upload_dir) if not f.startswith(".")])

@st.cache_resource
def load_embeddings():
    return HuggingFaceEmbeddings(model_name="sentence-transformers/all-MiniLM-L6-v2")

@st.cache_resource
def load_llm():
    return ChatGoogleGenerativeAI(
        model="gemini-flash-lite-latest",
        google_api_key=GEMINI_API_KEY,
        temperature=0.2
    )

@st.cache_resource
def load_quiz_llm():
    return ChatGoogleGenerativeAI(
        model="gemini-flash-lite-latest",
        google_api_key=GEMINI_API_KEY,
        temperature=0.9
    )

@st.cache_resource
def load_vision_llm():
    return ChatGoogleGenerativeAI(
        model="gemini-flash-lite-latest",
        google_api_key=GEMINI_API_KEY,
        temperature=0.2
    )

vision_llm = load_vision_llm()

def extract_answer_text(response):
    if isinstance(response.content, str):
        answer = response.content.strip()
    elif isinstance(response.content, list):
        answer = "".join(
            b.get("text", "") for b in response.content
            if isinstance(b, dict) and b.get("type") == "text"
        ).strip()
    else:
        answer = str(response.content)
    if answer.startswith("```"):
        answer = answer.strip("`")
        if answer.lower().startswith("json"):
            answer = answer[4:].strip()
    return answer

def explain_image(image_path, question="Explain this image/diagram in detail."):
    import base64
    with open(image_path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode()
    ext = os.path.splitext(image_path)[1].lower().replace(".", "")
    mime = f"image/{'jpeg' if ext == 'jpg' else ext}"
    msg = vision_llm.invoke([
        {"role": "user", "content": [
            {"type": "text", "text": question},
            {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{b64}"}}
        ]}
    ])
    return extract_answer_text(msg)

def caption_image(image_path):
    """Generates a short searchable description of an image, so it can be found via normal text search later."""
    try:
        return explain_image(image_path, "Describe this image/diagram in 2-3 sentences, including any titles, labels, or key concepts shown. Be specific about what it depicts.")
    except Exception:
        return ""

def load_vectordb_for_user(session_id, _embeddings, vectordb_dir):
    return Chroma(persist_directory=vectordb_dir, embedding_function=_embeddings)

embeddings = load_embeddings()
llm = load_llm()
quiz_llm = load_quiz_llm()
splitter = RecursiveCharacterTextSplitter(chunk_size=800, chunk_overlap=150)

@st.cache_resource
def load_recommend_llm():
    return ChatGoogleGenerativeAI(
        model="gemini-flash-lite-latest",
        google_api_key=GEMINI_API_KEY,
        temperature=0.3
    )

recommend_llm = load_recommend_llm()

@st.cache_resource
def load_planner_llm():
    return ChatGoogleGenerativeAI(
        model="gemini-flash-lite-latest",
        google_api_key=GEMINI_API_KEY,
        temperature=0.4
    )

planner_llm = load_planner_llm()

def ocr_pdf_page(page):
    pix = page.get_pixmap(dpi=150)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
    return pytesseract.image_to_string(img)

def extract_text(file_path):
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".pdf":
        doc = fitz.open(file_path)
        all_text = []
        for page in doc:
            page_text = page.get_text().strip()
            if not page_text:
                page_text = ocr_pdf_page(page).strip()
            all_text.append(page_text)
        return "\n".join(all_text)
    elif ext == ".docx":
        d = docx.Document(file_path)
        text_parts = [p.text for p in d.paragraphs if p.text.strip()]
        for table in d.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        text_parts.append(cell.text)
        return "\n".join(text_parts)
    elif ext == ".xlsx":
      wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
      text = []
      for sheet in wb.sheetnames:
        ws = wb[sheet]
        for row in ws.iter_rows(values_only=True):
            # Skip fully empty rows (handles the "phantom used range" issue)
            if row is None or all(c is None for c in row):
                continue
            row_text = " ".join(str(c) for c in row if c is not None)
            if row_text.strip():
                text.append(row_text)
      wb.close()
      return "\n".join(text)
    elif ext == ".pptx":
        prs = Presentation(file_path)
        text = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    text.append(shape.text_frame.text)
        return "\n".join(text)
    elif ext in [".png", ".jpg", ".jpeg"]:
        img = Image.open(file_path)
        return pytesseract.image_to_string(img)
    else:
        return ""

def extract_images_from_pdf(file_path, output_dir, min_size_kb=15):
    doc = fitz.open(file_path)
    saved_images = []
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    for page_num, page in enumerate(doc):
        for img_index, img in enumerate(page.get_images(full=True)):
            xref = img[0]
            base_image = doc.extract_image(xref)
            image_bytes = base_image["image"]
            if len(image_bytes) < min_size_kb * 1024:
                continue
            image_ext = base_image["ext"]
            img_filename = f"{base_name}_p{page_num+1}_{img_index}.{image_ext}"
            img_path = os.path.join(output_dir, img_filename)
            with open(img_path, "wb") as f:
                f.write(image_bytes)
            saved_images.append(img_path)
    return saved_images

def extract_images_from_docx(file_path, output_dir, min_size_kb=15):
    import zipfile
    saved_images = []
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    try:
        with zipfile.ZipFile(file_path) as z:
            for item in z.namelist():
                if item.startswith("word/media/"):
                    image_bytes = z.read(item)
                    if len(image_bytes) < min_size_kb * 1024:
                        continue
                    img_filename = f"{base_name}_{os.path.basename(item)}"
                    img_path = os.path.join(output_dir, img_filename)
                    with open(img_path, "wb") as f:
                        f.write(image_bytes)
                    saved_images.append(img_path)
    except Exception:
        pass
    return saved_images

def extract_images_from_pptx(file_path, output_dir, min_size_kb=15):
    saved_images = []
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    prs = Presentation(file_path)
    for slide_num, slide in enumerate(prs.slides):
        for shape_num, shape in enumerate(slide.shapes):
            if shape.shape_type == 13:  # Picture type
                image = shape.image
                image_bytes = image.blob
                if len(image_bytes) < min_size_kb * 1024:
                    continue
                ext = image.ext
                img_filename = f"{base_name}_slide{slide_num+1}_{shape_num}.{ext}"
                img_path = os.path.join(output_dir, img_filename)
                with open(img_path, "wb") as f:
                    f.write(image_bytes)
                saved_images.append(img_path)
    return saved_images

def chunk_text(text, source_name):
    chunks = []
    for i, chunk in enumerate(splitter.split_text(text)):
        chunks.append({"content": chunk, "metadata": {"source": source_name, "chunk_id": i}})
    return chunks

def build_conversation_context(messages, max_turns=4):
    recent = messages[-(max_turns * 2):]
    formatted = []
    for m in recent:
        role = "Student" if m["role"] == "user" else "Assistant"
        formatted.append(f"{role}: {m['content']}")
    return "\n".join(formatted)

def persist_current_chat(paths):
    chat_id = st.session_state.current_chat_id
    title = st.session_state.messages[0]["content"] if st.session_state.messages else "New Chat"
    existing = load_chat(paths["chats_dir"], chat_id)
    save_chat(paths["chats_dir"], chat_id, {
        "title": title,
        "created_at": existing.get("created_at") or str(datetime.datetime.now()),
        "messages": st.session_state.messages
    })

def init_db(db_path):
    conn = sqlite3.connect(db_path)
    conn.execute("""CREATE TABLE IF NOT EXISTS quiz_results (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        topic TEXT,
        score REAL,
        total INTEGER,
        wrong_questions TEXT,
        time_taken REAL,
        date TEXT
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS reminders (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT,
        due_date TEXT,
        note TEXT,
        completed INTEGER DEFAULT 0,
        created_at TEXT
    )""")
    conn.commit()
    return conn

def save_quiz_result(db_path, topic, score, total, wrong_questions, time_taken):
    conn = sqlite3.connect(db_path)
    conn.execute(
        "INSERT INTO quiz_results (topic, score, total, wrong_questions, time_taken, date) VALUES (?, ?, ?, ?, ?, ?)",
        (topic, score, total, json.dumps(wrong_questions), time_taken, str(datetime.datetime.now()))
    )
    conn.commit()
    conn.close()

def load_quiz_results(db_path):
    if not os.path.exists(db_path):
        return pd.DataFrame(columns=["topic", "score", "total", "wrong_questions", "time_taken", "date"])
    conn = sqlite3.connect(db_path)
    df = pd.read_sql("SELECT * FROM quiz_results", conn)
    conn.close()
    return df

def add_reminder(db_path, title, due_date, note=""):
    conn = sqlite3.connect(db_path)
    conn.execute(
        "INSERT INTO reminders (title, due_date, note, completed, created_at) VALUES (?, ?, ?, 0, ?)",
        (title, str(due_date), note, str(datetime.datetime.now()))
    )
    conn.commit()
    conn.close()

def load_reminders(db_path):
    if not os.path.exists(db_path):
        return pd.DataFrame(columns=["id", "title", "due_date", "note", "completed", "created_at"])
    conn = sqlite3.connect(db_path)
    df = pd.read_sql("SELECT * FROM reminders ORDER BY due_date ASC", conn)
    conn.close()
    return df

def mark_reminder_done(db_path, reminder_id):
    conn = sqlite3.connect(db_path)
    conn.execute("UPDATE reminders SET completed = 1 WHERE id = ?", (reminder_id,))
    conn.commit()
    conn.close()

def delete_reminder(db_path, reminder_id):
    conn = sqlite3.connect(db_path)
    conn.execute("DELETE FROM reminders WHERE id = ?", (reminder_id,))
    conn.commit()
    conn.close()

def auto_generate_reminders_from_plan(db_path, plan_data):
    """Automatically creates reminders from a generated study plan, avoiding duplicates."""
    existing = load_reminders(db_path)
    existing_titles_dates = set(zip(existing["title"], existing["due_date"])) if not existing.empty else set()

    plan_df = pd.DataFrame(plan_data)
    if "date" not in plan_df.columns:
        return
    daily = plan_df.groupby("date")["topic"].apply(lambda x: ", ".join(x.unique())).reset_index()

    for _, row in daily.iterrows():
        title = f"Study: {row['topic']}"
        if (title, row["date"]) not in existing_titles_dates:
            add_reminder(db_path, title, row["date"], note="Auto-generated from your study plan")

def cleanup_expired_completed_reminders(db_path):
    """Deletes completed reminders whose due date has already passed."""
    conn = sqlite3.connect(db_path)
    today_str = str(datetime.date.today())
    conn.execute("DELETE FROM reminders WHERE completed = 1 AND due_date < ?", (today_str,))
    conn.commit()
    conn.close()

def save_current_plan(user_dir, plan_data, generated_at):
    plan_file = os.path.join(user_dir, "current_plan.json")
    with open(plan_file, "w") as f:
        json.dump({"plan": plan_data, "generated_at": generated_at}, f)

def load_current_plan(user_dir):
    plan_file = os.path.join(user_dir, "current_plan.json")
    if os.path.exists(plan_file):
        with open(plan_file, "r") as f:
            data = json.load(f)
            return data.get("plan"), data.get("generated_at")
    return None, None

def get_weak_topics(df, threshold=60):
    """Returns a list of topics where average score is below threshold."""
    if df.empty:
        return []
    topic_perf = df.groupby("topic")["score"].mean().reset_index()
    weak = topic_perf[topic_perf["score"] < threshold]["topic"].tolist()
    return weak

def get_weak_question_details(df, weak_topics, max_per_topic=8):
    """Pulls actual wrong questions for each weak topic, for more specific planning."""
    details = {}
    for topic in weak_topics:
        topic_rows = df[df["topic"] == topic]
        all_wrong = []
        for _, row in topic_rows.iterrows():
            try:
                wrong_list = json.loads(row["wrong_questions"])
                all_wrong.extend(wrong_list)
            except Exception:
                continue
        seen = []
        for q in reversed(all_wrong):
            if q not in seen:
                seen.append(q)
            if len(seen) >= max_per_topic:
                break
        details[topic] = seen
    return details

# ================= PAGE: STUDY & CHAT =================
def render_study_chat_page(paths, vectordb):
    chat_bar_c1, chat_bar_c2, chat_bar_c3 = st.columns([2.2, 1.0, 1.0])
    with chat_bar_c1:
        st.header("📚 Study Material & Chat")
    with chat_bar_c2:
        if st.button("➕ New Chat", use_container_width=True):
            st.session_state.current_chat_id = new_chat_id()
            st.session_state.messages = []
            st.toast("Started a new chat!", icon="💬")
            st.rerun()
    with chat_bar_c3:
        with st.popover("💬 Chat History", use_container_width=True):
            chats_list = list_chats(paths["chats_dir"])
            if not chats_list:
                st.caption("No saved chats yet.")
            for chat in chats_list:
                label = chat["title"][:35] + ("..." if len(chat["title"]) > 35 else "")
                if st.button(label, key=f"chat_{chat['id']}", use_container_width=True):
                    st.session_state.current_chat_id = chat["id"]
                    data = load_chat(paths["chats_dir"], chat["id"])
                    st.session_state.messages = data["messages"]
                    st.rerun()

    if "current_chat_id" not in st.session_state:
        existing = list_chats(paths["chats_dir"])
        if existing:
            st.session_state.current_chat_id = existing[0]["id"]
            st.session_state.messages = load_chat(paths["chats_dir"], existing[0]["id"])["messages"]
        else:
            st.session_state.current_chat_id = new_chat_id()
            st.session_state.messages = []
    if "messages" not in st.session_state:
        st.session_state.messages = []

    uploaded_files = st.file_uploader(
        "Upload your study material",
        type=["pdf", "docx", "xlsx", "pptx", "png", "jpg", "jpeg"],
        accept_multiple_files=True
    )

    if uploaded_files:
        st.session_state["recent_images"] = []
        st.session_state["recent_files"] = [f.name for f in uploaded_files]

        for f in uploaded_files:
            if not re.fullmatch(r"[^/\\\x00-\x1f]+", f.name) or f.name in (".", ".."):
                st.warning("Invalid upload filename.")
                continue
            payload = f.getvalue()
            if len(payload) > 20 * 1024 * 1024:
                st.warning(f"{f.name}: maximum file size is 20 MB.")
                continue
            digest = hashlib.sha256(payload).hexdigest()
            processed = st.session_state.setdefault("processed_uploads", {})
            save_path = os.path.join(paths["upload_dir"], f.name)
            try:
                if processed.get(f.name, {}).get("digest") == digest:
                    text = processed[f.name]["text"]
                else:
                    with open(save_path, "wb") as out:
                        out.write(payload)
                    text = extract_text(save_path)
            except Exception:
                st.warning(f"Could not read {f.name}. Check that it is a valid supported document.")
                continue
            # Safety cap for extremely large extracted text (avoids excessive chunking/embedding time)
            MAX_CHARS = 200000
            if len(text) > MAX_CHARS:
                st.warning(f"⚠️ {f.name} is very large — only the first {MAX_CHARS:,} characters were processed to keep upload time reasonable.")
                text = text[:MAX_CHARS]

            ext = os.path.splitext(f.name)[1].lower()

            saved_imgs = []
            already_processed = processed.get(f.name, {}).get("digest") == digest
            if already_processed:
                saved_imgs = processed[f.name]["images"]
            elif ext == ".pdf":
                saved_imgs = extract_images_from_pdf(save_path, paths["images_dir"])
            elif ext == ".docx":
                saved_imgs = extract_images_from_docx(save_path, paths["images_dir"])
            elif ext == ".pptx":
                saved_imgs = extract_images_from_pptx(save_path, paths["images_dir"])
            elif ext in [".png", ".jpg", ".jpeg"]:
                import shutil
                dest = os.path.join(paths["images_dir"], f.name)
                shutil.copy(save_path, dest)
                saved_imgs = [dest]

            if saved_imgs:
                for img_path in saved_imgs:
                    st.session_state["recent_images"].append({"path": img_path, "source": f.name})
                st.caption(f"→ {len(saved_imgs)} image(s) saved from {f.name} — ask about them directly in chat")

            with st.expander(f"📄 {f.name} — extracted text preview"):
                if text.strip():
                    st.write(text[:1000] + ("..." if len(text) > 1000 else ""))
                else:
                    st.warning("No text could be extracted from this file.")

            if not already_processed:
                existing = vectordb.get(where={"source": f.name})
                if existing["ids"]:
                    vectordb.delete(ids=existing["ids"])
                if text.strip():
                    chunks = chunk_text(text, f.name)
                    vectordb.add_texts(
                        texts=[c["content"] for c in chunks],
                        metadatas=[c["metadata"] for c in chunks],
                        ids=[hashlib.sha256(f"{f.name}:{digest}:{i}".encode()).hexdigest() for i in range(len(chunks))]
                    )
                    st.caption(f"→ Stored {len(chunks)} chunks in your personal vector DB ✅")
                processed[f.name] = {"digest": digest, "text": text, "images": saved_imgs}
                st.session_state.pop(f"summary_data_{f.name}", None)
                st.session_state.pop(f"flashcards_data_{f.name}", None)

            if text.strip():
                with st.expander(f"📝 {f.name} — Summary"):
                    if st.button(f"Generate Summary", key=f"summarize_btn_{f.name}"):
                        with st.spinner("Summarizing..."):
                            summary_prompt = f"""Summarize the following study material in clear, simple language.
Structure the summary as:
1. A short overview (2-3 sentences)
2. Key points (bullet list of the main topics/concepts)
Do not use code blocks or backticks. Keep it concise.

Material:
{text[:12000]}

Summary:"""
                            try:
                                response = llm.invoke(summary_prompt)
                                st.session_state[f"summary_data_{f.name}"] = extract_answer_text(response)
                            except Exception as e:
                                st.error(f"Couldn't generate summary right now: Please check the server configuration and try again.")
                    if f"summary_data_{f.name}" in st.session_state:
                        st.write(st.session_state[f"summary_data_{f.name}"])

            if text.strip():
                with st.expander(f"🗂️ {f.name} — Flashcards"):
                    if st.button(f"Generate Flashcards", key=f"flashcards_btn_{f.name}"):
                        with st.spinner("Creating flashcards..."):
                            flashcard_prompt = f"""Create exactly 10 flashcards from the study material below.
Return ONLY a valid JSON array, no explanation, no markdown.
Each item must have exactly two keys: "question" and "answer".

Material:
{text[:12000]}

JSON array:"""
                            try:
                                response = llm.invoke(flashcard_prompt)
                                raw = extract_answer_text(response)
                                st.session_state[f"flashcards_data_{f.name}"] = json.loads(raw)
                            except Exception as e:
                                st.error(f"Couldn't generate flashcards right now: Please check the server configuration and try again.")
                    if f"flashcards_data_{f.name}" in st.session_state:
                        cards = st.session_state[f"flashcards_data_{f.name}"]
                        for i, card in enumerate(cards):
                            st.markdown(f"**Q{i+1}: {card.get('question','')}**")
                            if st.checkbox("Show answer", key=f"show_{f.name}_{i}"):
                                st.write(card.get('answer', ''))
                            st.divider()

        st.success(f"{len(uploaded_files)} file(s) uploaded and processed.")
        st.toast(f"Processed {len(uploaded_files)} file(s)!", icon="✅")

    st.divider()
    st.subheader("💬 Ask your Study Assistant")

    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]):
            st.write(msg["content"])
            if msg.get("sources"):
                st.caption("📚 Sources: " + ", ".join(msg["sources"]))

    user_question = st.chat_input("Ask something about your uploaded material...")

    if user_question:
        st.session_state.messages.append({"role": "user", "content": user_question})
        persist_current_chat(paths)
        with st.chat_message("user"):
            st.write(user_question)

        image_keywords = ["image", "diagram", "picture", "photo", "screenshot", "figure", "chart", "graph", "visual", "illustration"]
        is_image_question = any(kw in user_question.lower() for kw in image_keywords)
        recent_images = st.session_state.get("recent_images", [])

        image_explanations = []
        if is_image_question and recent_images:
            for img in recent_images[:2]:
                try:
                    vision_answer = explain_image(img["path"], user_question)
                    image_explanations.append(f"[Visual analysis of recently uploaded image from {img['source']}]\n{vision_answer}")
                except Exception:
                    pass

        available_files = get_available_files(paths["upload_dir"])
        recent_files = st.session_state.get("recent_files", [])

        # Check if the question explicitly names a different, older file
        mentioned_file = None
        for fname in available_files:
            base_name = os.path.splitext(fname)[0].lower()
            if base_name in user_question.lower() and fname not in recent_files:
                mentioned_file = fname
                break

        if mentioned_file:
            # User explicitly referenced a specific (likely older) file — search only that one
            results = vectordb.similarity_search(user_question, k=3, filter={"source": mentioned_file})
        elif recent_files:
            # Default: prioritize the most recently uploaded file(s)
            results = vectordb.similarity_search(user_question, k=3, filter={"source": {"$in": recent_files}})
            if not results:
                # Fallback: nothing relevant in the recent file(s), search everything instead
                results = vectordb.similarity_search(user_question, k=3)
        else:
            # No recent upload this session — search the full database as before
            results = vectordb.similarity_search(user_question, k=3)

        context = "\n\n".join([f"[Source: {r.metadata.get('source','unknown')}]\n{r.page_content}" for r in results])

        if image_explanations:
            context = "\n\n".join(image_explanations) + "\n\n" + context

        sources = sorted(set(r.metadata.get("source", "unknown") for r in results))
        if image_explanations:
            sources = sorted(set(sources + [img["source"] for img in recent_images[:2]]))

        conversation_history = build_conversation_context(st.session_state.messages)

        prompt = f"""You are a friendly, helpful study assistant talking directly to a student.
Answer in plain, natural conversational language. No code blocks or markdown headers.
Use the document context if relevant. If not found, say so honestly.
Use conversation history to understand references like "that" or "the previous answer".

If a "[Visual analysis of recently uploaded image...]" section is present in the context, treat it as the authoritative, ground-truth description of that image — base your answer on it directly rather than guessing.
If the question is unrelated to any recently uploaded image, ignore the visual analysis section and answer using the general document context instead.

Document context:
{context}

Conversation so far:
{conversation_history}

Student's new question: {user_question}

Your answer:"""

        with st.chat_message("assistant"):
            with st.spinner("Thinking..."):
                answer = None
                for attempt in range(3):
                    try:
                        response = llm.invoke(prompt)
                        answer = extract_answer_text(response)
                        break
                    except Exception:
                        if attempt < 2:
                            time_module.sleep(5)
                        else:
                            answer = "Sorry, the AI model is busy right now. Please try again in a moment."

                st.write(answer)
                if sources and "busy right now" not in answer:
                    st.caption("📚 Sources: " + ", ".join(sources))

        st.session_state.messages.append({
            "role": "assistant", "content": answer,
            "sources": sources if sources and "busy right now" not in answer else []
        })
        persist_current_chat(paths)

# ================= PAGE: QUIZ =================
def render_quiz_page(paths):
    st.header("📝 Quiz")

    available_files = get_available_files(paths["upload_dir"])

    if not available_files:
        st.info("Upload some study material on the Study & Chat page first.")
        return

    selected_topics = st.multiselect("Choose one or more topics (files) to quiz yourself on", options=available_files)
    difficulty = st.selectbox("Difficulty level", ["Easy", "Medium", "Hard"])
    num_mcq = st.slider("Number of MCQs", 3, 10, 5)
    num_short = st.slider("Number of short-answer questions", 0, 5, 2)

    if st.button("🎲 Generate Quiz", disabled=not selected_topics):
        st.session_state["quiz_start_time"] = time_module.time()
        with st.spinner("Building your quiz..."):
            combined_text = ""
            for fname in selected_topics:
                fpath = os.path.join(paths["upload_dir"], fname)
                combined_text += f"\n\n--- From {fname} ---\n" + extract_text(fpath)[:6000]

            quiz_key = "quiz_seen_" + "_".join(sorted(selected_topics)) + f"_{difficulty}"
            previous_questions = st.session_state.get(quiz_key, [])
            avoid_text = ""
            if previous_questions:
                avoid_text = "Avoid repeating these previously asked questions:\n" + "\n".join(f"- {q}" for q in previous_questions[-15:])

            quiz_prompt = f"""Create a quiz from the study material below.
Difficulty level: {difficulty}
Generate exactly {num_mcq} multiple-choice questions and exactly {num_short} short-answer questions.

{avoid_text}

Return ONLY a valid JSON object, no explanation, no markdown, no code blocks, in exactly this format:
{{
  "mcq": [
    {{"question": "What is the capital of France?", "options": {{"A": "Paris", "B": "London", "C": "Berlin", "D": "Madrid"}}, "correct_answer": "A"}}
  ],
  "short_answer": [
    {{"question": "...", "answer": "..."}}
  ]
}}

Study material:
{combined_text}

JSON:"""

            try:
                response = quiz_llm.invoke(quiz_prompt)
                raw = extract_answer_text(response)
                quiz_data = json.loads(raw)
                st.session_state["current_quiz"] = quiz_data
                st.session_state["current_quiz_topics"] = selected_topics
                st.session_state["current_quiz_difficulty"] = difficulty
                new_qs = [q["question"] for q in quiz_data.get("mcq", [])] + [q["question"] for q in quiz_data.get("short_answer", [])]
                st.session_state[quiz_key] = previous_questions + new_qs
            except Exception as e:
                st.error(f"Couldn't generate the quiz right now: Please check the server configuration and try again.")

    if "current_quiz" in st.session_state:
        quiz = st.session_state["current_quiz"]
        st.markdown(f"**Topics:** {', '.join(st.session_state.get('current_quiz_topics', []))}  ·  **Difficulty:** {st.session_state.get('current_quiz_difficulty', '')}")

        with st.form("quiz_form"):
            user_answers_mcq = []
            for i, q in enumerate(quiz.get("mcq", [])):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                options_dict = q["options"]
                labels = [f"{letter}. {text}" for letter, text in options_dict.items()]
                selected_label = st.radio("Select one:", labels, key=f"mcq_{i}", index=None)
                selected_letter = selected_label.split(".")[0] if selected_label else None
                user_answers_mcq.append(selected_letter)

            user_answers_short = []
            for j, q in enumerate(quiz.get("short_answer", [])):
                st.markdown(f"**S{j+1}. {q['question']}**")
                ans = st.text_area("Your answer:", key=f"short_{j}")
                user_answers_short.append(ans)

            submitted = st.form_submit_button("Submit Quiz")

        if submitted:
            score = 0
            total = len(quiz.get("mcq", []))
            wrong_questions = []
            st.subheader("Results")
            for i, q in enumerate(quiz.get("mcq", [])):
                correct_letter = q["correct_answer"].strip().upper()
                given_letter = (user_answers_mcq[i] or "").strip().upper()
                is_correct = given_letter == correct_letter
                score += int(is_correct)
                icon = "✅" if is_correct else "❌"
                correct_text = q["options"].get(correct_letter, "")
                st.write(f"{icon} Q{i+1}: Your answer — {given_letter or 'No answer'} ({q['options'].get(given_letter, '')}) | Correct — {correct_letter} ({correct_text})")
                if not is_correct:
                    wrong_questions.append(q["question"])

            if total > 0:
                percentage = round((score / total) * 100, 1)
                st.success(f"Score: {score}/{total} ({percentage}%) on MCQs")
                st.progress(min(max(percentage / 100.0, 0.0), 1.0))
                st.toast(f"Quiz submitted! Score: {percentage}%", icon="🎯")

                time_taken = round(time_module.time() - st.session_state.get("quiz_start_time", time_module.time()), 1)
                db_path = st.session_state["db_path"]

                for topic in st.session_state.get("current_quiz_topics", []):
                    save_quiz_result(db_path, topic, percentage, total, wrong_questions, time_taken)

                st.caption(f"⏱️ Time taken: {time_taken}s · Result saved to your progress dashboard")

            if quiz.get("short_answer"):
                st.info("Short-answer questions aren't auto-graded — compare your answers with the material.")
                for j, q in enumerate(quiz["short_answer"]):
                    st.write(f"**S{j+1} model answer:** {q['answer']}")

# ================= PAGE: PROGRESS =================
def render_progress_page(paths):
    st.header("📊 Progress Dashboard")

    df = load_quiz_results(paths["db_path"])

    if df.empty:
        st.info("No quiz results yet. Take a quiz to see your progress here.")
        return

    avg_score = round(float(df["score"].mean()), 1)
    weak_topics_all = get_weak_topics(df, threshold=60)
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.markdown(f"""<div class="nv-card"><div class="nv-kpi-label">Quizzes Taken</div><div class="nv-kpi-value">{len(df)}</div><div class="nv-kpi-sub">Total completed</div></div>""", unsafe_allow_html=True)
    with col2:
        st.markdown(f"""<div class="nv-card"><div class="nv-kpi-label">Average Score</div><div class="nv-kpi-value">{avg_score}%</div><div class="nv-kpi-sub">Overall mastery</div></div>""", unsafe_allow_html=True)
        st.progress(min(max(avg_score / 100.0, 0.0), 1.0))
    with col3:
        st.markdown(f"""<div class="nv-card"><div class="nv-kpi-label">Topics Covered</div><div class="nv-kpi-value">{df['topic'].nunique()}</div><div class="nv-kpi-sub">Unique subjects</div></div>""", unsafe_allow_html=True)
    with col4:
        st.markdown(f"""<div class="nv-card"><div class="nv-kpi-label">Weak Topics</div><div class="nv-kpi-value">{len(weak_topics_all)}</div><div class="nv-kpi-sub">Below 60% avg</div></div>""", unsafe_allow_html=True)

    st.divider()

    st.subheader("📈 Topic-wise Performance")
    topic_perf = df.groupby("topic")["score"].mean().reset_index()
    topic_perf.columns = ["Topic", "Average Score (%)"]
    topic_perf["Average Score (%)"] = topic_perf["Average Score (%)"].round(1)

    st.bar_chart(topic_perf.set_index("Topic"))
    st.dataframe(topic_perf, use_container_width=True)

    st.subheader("📉 Score Trend Over Time")
    df_sorted = df.sort_values("date")
    df_sorted["date"] = pd.to_datetime(df_sorted["date"])
    trend = df_sorted.groupby(df_sorted["date"].dt.date)["score"].mean().reset_index()
    trend.columns = ["Date", "Average Score (%)"]
    st.line_chart(trend.set_index("Date"))

    st.subheader("⚠️ Weak Topics (below 60%)")
    weak_topics = get_weak_topics(df, threshold=60)
    if not weak_topics:
        st.success("No weak topics — great job! Keep it up.")
    else:
        for topic in weak_topics:
            avg = topic_perf[topic_perf["Topic"] == topic]["Average Score (%)"].values[0]
            st.warning(f"{topic} — {avg}% average — needs more focus")
        st.session_state["weak_topics"] = weak_topics

        st.subheader("🎯 Recommended Resources for Weak Topics")
        if st.button("🔍 Get Recommendations"):
            with st.spinner("Finding resources..."):
                rec_prompt = f"""A student needs study resources for these topics: {', '.join(weak_topics)}.
For each topic, suggest:
- 2-3 well-known, genuinely useful YouTube channels or creators for this subject (only suggest channels you're confident actually exist and cover this topic)
- Any relevant NPTEL/Coursera/edX course category if applicable
- One study tip specific to this topic

For each suggestion, include ONLY the channel's or platform's main homepage/channel URL (e.g. https://www.youtube.com/@channelname or https://www.coursera.org, https://nptel.ac.in) —
NEVER invent a link to a specific video, specific course page, or specific lesson, since you cannot verify those exist.
If you are not confident of the exact correct homepage URL for a suggestion, omit the link for that one item rather than guessing.

Format clearly per topic, plain text, no markdown headers or code blocks. Format each resource as: Name — URL (if known)

Recommendations:"""
                try:
                    response = recommend_llm.invoke(rec_prompt)
                    st.session_state["recommendations"] = extract_answer_text(response)
                except Exception as e:
                    st.error(f"Couldn't fetch recommendations right now: Please check the server configuration and try again.")

        if "recommendations" in st.session_state:
            st.write(st.session_state["recommendations"])
            st.caption("⚠️ Suggestions are AI-generated. Links point to channel/platform homepages only — verify before relying on them, and search within the channel/platform for content on this specific topic.")
    st.subheader("📋 Recent Quiz History")
    recent = df.sort_values("date", ascending=False).head(10)[["topic", "score", "total", "time_taken", "date"]]
    recent.columns = ["Topic", "Score (%)", "Questions", "Time (s)", "Date"]
    st.dataframe(recent, use_container_width=True)

# ================= PAGE: SMART PLANNER =================
def render_planner_page(paths):
    st.header("🧠 Smart Planner")

    if "current_plan" not in st.session_state:
        saved_plan, saved_time = load_current_plan(paths["user_dir"])
        if saved_plan:
            st.session_state["current_plan"] = saved_plan
            st.session_state["plan_generated_at"] = saved_time

    df = load_quiz_results(paths["db_path"])
    weak_topics = get_weak_topics(df, threshold=60) if not df.empty else []
    weak_details = get_weak_question_details(df, weak_topics) if weak_topics else {}
    available_files = get_available_files(paths["upload_dir"])

    if weak_topics:
        st.info(f"Based on your quiz history, you're weaker in: **{', '.join(weak_topics)}** — the plan below gives these extra time.")
        with st.expander("See specific areas you struggled with"):
            for topic, questions in weak_details.items():
                st.markdown(f"**{topic}**")
                for q in questions:
                    st.write(f"- {q}")
    else:
        st.info("No weak topics detected yet (or no quizzes taken). Take some quizzes for a more personalized plan.")

    col1, col2 = st.columns(2)
    with col1:
        start_date = st.date_input("Start date", value=datetime.date.today())
    with col2:
        exam_date = st.date_input("Exam / target date", value=datetime.date.today() + datetime.timedelta(days=7))

    if start_date > exam_date:
        st.error("Start date must be before the target date.")
        return

    subjects = st.multiselect(
        "Subjects/topics to include in the plan",
        options=available_files,
        default=[]
    )

    default_hours = st.slider("Default study hours per day", 1.0, 10.0, 3.0, step=0.5)

    date_range = [start_date + datetime.timedelta(days=i) for i in range((exam_date - start_date).days + 1)]

    st.caption("Need to change hours for a specific day (e.g. today's already half over, or a free weekend)? Expand below.")
    with st.expander("✏️ Override hours for specific days (optional)"):
        override_dates = st.multiselect(
            "Select date(s) to customize",
            options=[str(d) for d in date_range]
        )
        overrides = {}
        for d in override_dates:
            overrides[d] = st.number_input(f"Hours for {d}", min_value=0.0, max_value=12.0, value=default_hours, step=0.5, key=f"override_{d}")

    hours_df = pd.DataFrame({
        "Date": [str(d) for d in date_range],
        "Hours Available": [overrides.get(str(d), default_hours) for d in date_range]
    })

    if st.button("🗓️ Generate Study Plan", disabled=not subjects):
        with st.spinner("Building your personalized timetable..."):
            weak_in_selection = [t for t in weak_topics if t in subjects]

            weak_breakdown = ""
            for topic in weak_in_selection:
                questions = weak_details.get(topic, [])
                if questions:
                    weak_breakdown += f"\n\nIn '{topic}', the student got these specific questions wrong (revise these areas specifically):\n"
                    weak_breakdown += "\n".join(f"- {q}" for q in questions)

            hours_table = "\n".join(
                f"- {row['Date']}: {row['Hours Available']} hours available"
                for _, row in hours_df.iterrows()
            )

            plan_prompt = f"""Create a day-wise study timetable for a student.

Study period: {start_date} to {exam_date}
Subjects/topics to cover: {', '.join(subjects)}
Weaker topics needing extra focus: {', '.join(weak_in_selection) if weak_in_selection else 'None identified yet'}
{weak_breakdown}

Available study hours per specific day (respect these exactly — do not exceed the hours available on any given day):
{hours_table}

Instructions:
- For weak topics, use the "got wrong" questions above to figure out which specific sub-concepts need revision, and mention those specific sub-concepts/areas in the "focus" field (not just the general topic name).
- Give roughly 2x the time to weak topics compared to others, across the whole period.
- Distribute all subjects across the available days sensibly based on each day's specific available hours — a day with fewer hours should have less scheduled, a day with more hours can cover more.
- Do not schedule more total hours on any single day than that day's "Hours Available".
- Include at least one revision/light day near the end.
- If a day has 0 hours available, skip scheduling anything for that day.

Return ONLY a valid JSON array, no explanation, no markdown, no code blocks, in exactly this format:
[
  {{"day": "Day 1", "date": "YYYY-MM-DD", "topic": "Subject name", "duration_hours": 1.5, "focus": "Specific sub-concept to revise, e.g. 'Normalization forms (1NF-3NF)' rather than just 'DBMS'"}}
]

JSON:"""

            try:
                response = planner_llm.invoke(plan_prompt)
                raw = extract_answer_text(response)
                plan_data = json.loads(raw)
                generated_at = str(datetime.datetime.now())
                st.session_state["current_plan"] = plan_data
                st.session_state["plan_generated_at"] = generated_at
                save_current_plan(paths["user_dir"], plan_data, generated_at)
                auto_generate_reminders_from_plan(paths["db_path"], plan_data)
                st.toast("Study plan generated & reminders added!", icon="🗓️")
                st.caption("📌 Reminders have been added for each study day — check the Reminders page.")
            except Exception as e:
                st.error(f"Couldn't generate a study plan right now: Please check the server configuration and try again.")

    if "current_plan" in st.session_state:
        st.divider()
        st.subheader("Your Study Plan")
        st.caption(f"Generated: {st.session_state.get('plan_generated_at', '')}")

        plan_df = pd.DataFrame(st.session_state["current_plan"])
        plan_df.columns = [c.replace("_", " ").title() for c in plan_df.columns]
        st.dataframe(plan_df, use_container_width=True, hide_index=True)

        if "Day" in plan_df.columns and "Duration Hours" in plan_df.columns:
            st.subheader("Daily Time Summary")
            daily_totals = plan_df.groupby("Day")["Duration Hours"].sum().reset_index()
            daily_totals.columns = ["Day", "Total Hours"]
            st.dataframe(daily_totals, use_container_width=True, hide_index=True)

        if st.button("🔄 Regenerate (e.g. after a new quiz result)"):
            st.session_state.pop("current_plan", None)
            plan_file = os.path.join(paths["user_dir"], "current_plan.json")
            if os.path.exists(plan_file):
                os.remove(plan_file)
            st.rerun()

# ================= PAGE: REMINDERS =================
def render_reminders_page(paths):
    st.header("⏰ Reminders")
    cleanup_expired_completed_reminders(paths["db_path"])

    st.subheader("➕ Add a Reminder")
    col1, col2 = st.columns(2)
    with col1:
        title = st.text_input("Reminder title", placeholder="e.g. Revise DBMS Normalization")
    with col2:
        due_date = st.date_input("Due date", value=datetime.date.today())
    note = st.text_input("Note (optional)")

    if st.button("Add Reminder") and title.strip():
        add_reminder(paths["db_path"], title.strip(), due_date, note)
        st.toast("Reminder added!", icon="⏰")
        st.rerun()

    st.divider()

    df = load_reminders(paths["db_path"])
    if df.empty:
        st.info("No reminders yet. Add one above, or generate a study plan to auto-create reminders.")
        return

    today_str = str(datetime.date.today())

    st.subheader("📌 Upcoming & Overdue")
    pending = df[df["completed"] == 0].sort_values("due_date")
    for _, row in pending.iterrows():
        status = "⏰ Overdue" if row["due_date"] < today_str else ("📌 Due Today" if row["due_date"] == today_str else "🗓️ Upcoming")
        col1, col2, col3 = st.columns([3, 1, 1])
        with col1:
            st.write(f"**{row['title']}** — {row['due_date']}  \n{status}" + (f"  \n_{row['note']}_" if row['note'] else ""))
        with col2:
            if st.button("✅ Done", key=f"done_{row['id']}"):
                mark_reminder_done(paths["db_path"], row["id"])
                st.rerun()
        with col3:
            if st.button("🗑️", key=f"del_{row['id']}"):
                delete_reminder(paths["db_path"], row["id"])
                st.rerun()

    completed = df[df["completed"] == 1]
    if not completed.empty:
        with st.expander(f"✅ Completed ({len(completed)})"):
            for _, row in completed.iterrows():
                st.write(f"~~{row['title']}~~ — {row['due_date']}")




# ================= APP START =================

inject_custom_css()

if "username" not in st.session_state:
    st.session_state.username = None

if not st.session_state.username:
    st.markdown("""
    <div class="nv-card" style="max-width:680px; margin: 2rem auto 1.25rem auto; text-align:center;">
        <div class="nv-brand" style="justify-content:center; font-size:2rem; margin-bottom:0.4rem;">✨ NoteVerse AI</div>
        <p style="color:#cbd5e1; margin:0;">Your AI-powered study companion for smart notes, quizzes, progress analytics &amp; study planning.</p>
    </div>
    """, unsafe_allow_html=True)
    st.subheader("👋 Welcome — what's your name?")
    st.info("Demo mode: your data is isolated to this browser session. It is not an authenticated account and may be lost on refresh or restart. Uploaded content may be sent to Google Gemini. Use non-sensitive material only.")
    name_input = st.text_input("Enter a display name to continue", max_chars=60)
    if st.button("Continue") and name_input.strip():
        st.session_state.username = name_input.strip()
        st.session_state.session_id = str(uuid.uuid4())
        st.rerun()
    st.stop()

username = st.session_state.username
session_id = st.session_state.session_id
paths = get_user_paths(session_id)
if "vectordb" not in st.session_state:
    st.session_state.vectordb = load_vectordb_for_user(session_id, embeddings, paths["vectordb_dir"])
vectordb = st.session_state.vectordb
init_db(paths["db_path"])
st.session_state["db_path"] = paths["db_path"]

page = render_top_navbar(username, paths)

if page == "📚 Study & Chat":
    render_study_chat_page(paths, vectordb)
elif page == "📝 Quiz":
    render_quiz_page(paths)
elif page == "📊 Progress":
    render_progress_page(paths)
elif page == "🧠 Smart Planner":
    render_planner_page(paths)
elif page == "⏰ Reminders":
    render_reminders_page(paths)
