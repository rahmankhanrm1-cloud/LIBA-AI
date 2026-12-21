import os
import io
import csv
import re
import time
import random
import base64
import uuid
import urllib.parse
import urllib.request
import requests
from bs4 import BeautifulSoup
import streamlit as st
from google import genai
from google.genai import types
from pypdf import PdfReader
import openpyxl
import docx

# Page Configuration
st.set_page_config(
    page_title="LIBA AI | Next-Gen AI",
    page_icon="⚛️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Safe API Clients Setup
def get_secret(name):
    try:
        return st.secrets.get(name, "")
    except Exception:
        return os.environ.get(name, "")


gemini_key = get_secret("GEMINI_API_KEY") or get_secret("GOOGLE_API_KEY")
gemini_model = get_secret("GEMINI_MODEL") or "gemini-3.5-flash-lite"
gemini_client = genai.Client(api_key=gemini_key) if gemini_key else None

def gemini_text(contents, system_instruction=None, use_search=False):
    """Single Gemini call. Later providers (Groq/OpenRouter) can be added
    here as fallbacks when Gemini hits its free-tier limit."""
    config_kwargs = {}
    if system_instruction:
        config_kwargs["system_instruction"] = system_instruction
    if use_search:
        config_kwargs["tools"] = [types.Tool(google_search=types.GoogleSearch())]
    config = types.GenerateContentConfig(**config_kwargs) if config_kwargs else None
    resp = gemini_client.models.generate_content(
        model=gemini_model, contents=contents, config=config
    )
    return (resp.text or "").strip()

# Gemini / ChatGPT-style UI (mobile-first)
st.markdown("""
<style>
    :root { --liba-bg:#1f1e1d; --liba-surface:#262523; --liba-surface2:#30302e;
            --liba-text:#f0eee6; --liba-muted:#a8a29a; --liba-accent:#d97757; }
    .stApp { background:var(--liba-bg); color:var(--liba-text);
             font-family:system-ui,"Segoe UI",sans-serif; }
    header[data-testid="stHeader"] { background:transparent; }
    #MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"] { display:none !important; }
    .block-container { max-width:820px; padding:0.6rem 1rem 7rem 1rem; }
    section[data-testid="stSidebar"] { background:var(--liba-surface) !important;
        border-right:1px solid rgba(255,255,255,0.06); }
    section[data-testid="stSidebar"] .stButton > button {
        background:transparent; border:none; color:var(--liba-text);
        text-align:left; justify-content:flex-start; border-radius:999px;
        padding:0.45rem 0.9rem; font-size:0.9rem; }
    section[data-testid="stSidebar"] .stButton > button:hover { background:var(--liba-surface2); }
    section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
        background:var(--liba-surface2); color:var(--liba-text); font-weight:600; }
    .liba-topbar { display:flex; align-items:center; justify-content:center; gap:0.3rem; padding:0.45rem 0 0.2rem 0; }
    .liba-topbar .name { font-family:Georgia,'Times New Roman',serif; font-size:1.45rem; letter-spacing:2px; color:var(--liba-text); }
    .liba-star { color:var(--liba-accent); font-size:1.1rem; vertical-align:super; }
    .liba-hero-star { text-align:center; color:var(--liba-accent); font-size:3rem; line-height:1; }
    .liba-side-head { font-family:Georgia,'Times New Roman',serif; font-size:1.5rem; letter-spacing:2px; color:var(--liba-text); padding:0.3rem 0 0.7rem 0; }
    .liba-side-label { color:var(--liba-muted); font-size:0.72rem; letter-spacing:1.6px; margin:1.1rem 0 0.35rem 0.9rem; }
    .liba-profile { display:flex; align-items:center; gap:0.7rem; margin-top:2rem; padding:0.8rem 0.4rem; border-top:1px solid rgba(255,255,255,0.07); }
    .liba-avatar { width:40px; height:40px; border-radius:999px; background:var(--liba-accent); color:#fff; display:flex; align-items:center; justify-content:center; font-weight:700; }
    .liba-topbar .tag { font-size:0.68rem; color:var(--liba-muted); letter-spacing:1.2px; }
    [data-testid="stSelectbox"] > div > div {
        background:var(--liba-surface); border:1px solid rgba(255,255,255,0.08);
        border-radius:999px; color:var(--liba-text); font-size:0.85rem; }
    .liba-hero { padding:4.2rem 0.2rem 1.6rem 0.2rem; text-align:center; }
    .liba-hello { font-family:Georgia,'Times New Roman',serif; font-size:2.5rem; line-height:1.15; font-weight:500; color:var(--liba-text); margin-top:0.8rem; }
    .liba-subtitle { color:var(--liba-muted); font-size:1.05rem; margin-top:0.45rem; }
    .stButton > button[kind="secondary"] {
        background:var(--liba-surface); border:1px solid rgba(255,255,255,0.07);
        color:var(--liba-text); border-radius:14px; padding:0.7rem 0.85rem;
        text-align:left; justify-content:flex-start; white-space:normal;
        min-height:58px; font-size:0.85rem; line-height:1.35; }
    .stButton > button[kind="secondary"]:hover { background:var(--liba-surface2);
        border-color:rgba(255,255,255,0.14); color:#fff; }
    .stButton > button p { white-space:normal !important; overflow:visible !important;
        text-overflow:clip !important; }
    [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"] {
        display:flex !important; visibility:visible !important; opacity:1 !important;
        color:var(--liba-text) !important; background:var(--liba-surface) !important;
        border:1px solid rgba(255,255,255,0.1) !important; border-radius:999px !important;
        width:40px !important; height:40px !important; top:0.7rem !important; left:0.7rem !important;
        align-items:center !important; justify-content:center !important; z-index:1000001 !important; }
    [data-testid="stChatMessage"] { background:transparent; border:none;
        padding:0.55rem 0.2rem; margin-bottom:0.35rem; }
    [data-testid="stChatMessage"] p { font-size:1rem; line-height:1.65; }
    [data-testid="stBottom"], [data-testid="stBottom"] > div,
    [data-testid="stBottomBlockContainer"] { background:var(--liba-bg) !important; }
    [data-testid="stBottom"] .block-container { padding-top:0.4rem; padding-bottom:0.7rem; }
    [data-testid="stChatInput"] { background:var(--liba-surface2) !important;
        border:1px solid rgba(255,255,255,0.09) !important; border-radius:22px !important;
        box-shadow:0 4px 24px rgba(0,0,0,0.35); }
    [data-testid="stChatInput"] > div, [data-testid="stChatInput"] textarea {
        background:transparent !important; }
    [data-testid="stChatInput"] textarea { color:var(--liba-text) !important;
        font-size:1rem !important; padding:0.85rem 0.4rem !important; }
    [data-testid="stChatInput"] button { background:var(--liba-accent) !important;
        border-radius:999px !important; color:#131314 !important; }
    [data-testid="stPopover"] > button, [data-testid="stBottom"] [data-testid="stPopover"] > button {
        background:var(--liba-surface2) !important; color:var(--liba-text) !important;
        border:1px solid rgba(255,255,255,0.09) !important; }
    [data-testid="stBottom"] [data-testid="stPopover"] > button {
        width:44px !important; min-width:44px !important; height:44px !important;
        border-radius:999px !important; padding:0 !important;
        background:var(--liba-surface2) !important;
        border:1px solid rgba(255,255,255,0.09) !important;
        color:var(--liba-text) !important; font-size:1.15rem !important; }
    .attach-badge { display:inline-block; padding:3px 11px; border-radius:999px;
        background:rgba(217,119,87,0.16); border:1px solid rgba(217,119,87,0.4);
        color:#eda88c; font-size:0.75rem; margin:0 6px 5px 0; }
    .liba-disclaimer { text-align:center; color:var(--liba-muted);
        font-size:0.72rem; padding-top:0.45rem; }
    @media (max-width:640px) {
        .liba-hello { font-size:2rem; }
        .liba-hero { padding-top:2.1rem; }
        .block-container { padding-left:0.75rem; padding-right:0.75rem; }
    }
</style>
""", unsafe_allow_html=True)

ATOM_SVG = """
<svg width="30" height="30" viewBox="0 0 120 120" xmlns="http://www.w3.org/2000/svg">
  <defs>
    <linearGradient id="orb1" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#38BDF8"/>
      <stop offset="50%" stop-color="#A855F7"/>
      <stop offset="100%" stop-color="#EC4899"/>
    </linearGradient>
    <linearGradient id="orb2" x1="100%" y1="0%" x2="0%" y2="100%">
      <stop offset="0%" stop-color="#22D3EE"/>
      <stop offset="50%" stop-color="#818CF8"/>
      <stop offset="100%" stop-color="#F472B6"/>
    </linearGradient>
    <radialGradient id="coreGlow" cx="50%" cy="50%" r="50%">
      <stop offset="0%" stop-color="#FFFFFF"/>
      <stop offset="45%" stop-color="#38BDF8"/>
      <stop offset="100%" stop-color="#0B0E17" stop-opacity="0"/>
    </radialGradient>
  </defs>
  <circle cx="60" cy="60" r="42" fill="url(#coreGlow)" opacity="0.35"/>
  <ellipse cx="60" cy="60" rx="46" ry="18" fill="none" stroke="url(#orb1)" stroke-width="2.6" transform="rotate(-30 60 60)"/>
  <ellipse cx="60" cy="60" rx="46" ry="18" fill="none" stroke="url(#orb2)" stroke-width="2.6" transform="rotate(30 60 60)"/>
  <ellipse cx="60" cy="60" rx="46" ry="18" fill="none" stroke="url(#orb1)" stroke-width="2.4" transform="rotate(90 60 60)"/>
  <circle cx="60" cy="60" r="7" fill="#E0F2FE"/>
  <circle cx="96" cy="40" r="3.5" fill="#38BDF8"/>
  <circle cx="24" cy="80" r="3.5" fill="#EC4899"/>
  <circle cx="60" cy="14" r="3.5" fill="#A855F7"/>
</svg>
"""

# Session State Initialization
if "chats" not in st.session_state:
    first_id = str(uuid.uuid4())[:8]
    st.session_state.chats = {first_id: {"title": "New Conversation", "messages": []}}
    st.session_state.current_chat_id = first_id
if "last_audio_id" not in st.session_state:
    st.session_state.last_audio_id = None
if "pending_prompt" not in st.session_state:
    st.session_state.pending_prompt = None
if "webhook_url" not in st.session_state:
    st.session_state.webhook_url = ""

# Helper: Extract Document Text
def extract_file_text(file):
    try:
        file_name = file.name.lower()
        text = ""
        if file_name.endswith(".pdf"):
            reader = PdfReader(file)
            for i, page in enumerate(reader.pages):
                text += f"\n--- Page {i+1} ---\n{page.extract_text() or ''}"
        elif file_name.endswith(".xlsx"):
            wb = openpyxl.load_workbook(file, data_only=True)
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                text += f"\n--- Sheet: {sheet} ---\n"
                for row in ws.iter_rows(values_only=True):
                    vals = [str(c) if c is not None else "" for c in row]
                    if any(vals):
                        text += " | ".join(vals) + "\n"
        elif file_name.endswith(".docx"):
            doc = docx.Document(file)
            text = "\n".join([p.text for p in doc.paragraphs if p.text.strip()])
        elif file_name.endswith((".txt", ".csv")):
            text = file.read().decode("utf-8", errors="ignore")
        return text[:25000]
    except Exception as e:
        return f"[File read error: {e}]"

# Helper: Extract Live Website Content
def extract_urls_content(urls):
    extracted_parts = []
    for url in urls[:2]:
        content = ""
        if not content:
            try:
                resp = requests.get(url, timeout=8, headers={"User-Agent": "Mozilla/5.0"})
                soup = BeautifulSoup(resp.text, "html.parser")
                for tag in soup(["script", "style", "noscript"]):
                    tag.decompose()
                content = " ".join(soup.get_text(separator=" ").split())[:12000]
            except Exception as e:
                content = f"Could not fetch URL ({e})"
        extracted_parts.append(f"URL: {url}\nContent:\n{content}")
    return "\n\n".join(extracted_parts)

# Helper: Zero-Key Free Public APIs
def fetch_free_api_context(preset):
    try:
        if preset == "Live Weather (Kuwait - Open-Meteo)":
            r = requests.get("https://api.open-meteo.com/v1/forecast?latitude=29.3759&longitude=47.9774&current_weather=true", timeout=6).json()
            cw = r.get("current_weather", {})
            return f"\nLive Weather Data (Kuwait City): Temp {cw.get('temperature')}°C, Wind {cw.get('windspeed')} km/h."
        elif preset == "Currency Rates (Frankfurter API)":
            r = requests.get("https://api.frankfurter.app/latest?from=USD&to=INR,EUR,GBP,AED,SAR", timeout=6).json()
            return f"\nLive USD Exchange Rates ({r.get('date')}): {r.get('rates')}."
        elif preset == "Tech News (HackerNews API)":
            ids = requests.get("https://hacker-news.firebaseio.com/v0/topstories.json", timeout=6).json()[:5]
            stories = []
            for sid in ids:
                item = requests.get(f"https://hacker-news.firebaseio.com/v0/item/{sid}.json", timeout=5).json()
                if item and "title" in item:
                    stories.append(f"- {item['title']} ({item.get('url', '')})")
            return "\nLatest Top Tech Stories:\n" + "\n".join(stories)
    except Exception:
        return ""
    return ""

# ================= SIDEBAR (Claude-style) =================
with st.sidebar:
    st.markdown("<div class='liba-side-head'>LIBA AI<span class='liba-star'>✳</span></div>", unsafe_allow_html=True)
    search_q = st.text_input("Search chats", placeholder="🔍  Search chats...", label_visibility="collapsed", key="chat_search")
    if st.button("💬   Chats", use_container_width=True, key="nav_chats"):
        pass
    if st.button("🗂️   Projects", use_container_width=True, key="nav_projects"):
        st.toast("Projects coming soon")
    if st.button("✨   Artifacts", use_container_width=True, key="nav_artifacts"):
        st.toast("Artifacts coming soon")
    if st.button("➕   New Chat", use_container_width=True, type="primary"):
        new_id = str(uuid.uuid4())[:8]
        st.session_state.chats[new_id] = {"title": "New Conversation", "messages": []}
        st.session_state.current_chat_id = new_id
        st.session_state.last_audio_id = None
        st.rerun()
    st.markdown("<div class='liba-side-label'>STARRED</div>", unsafe_allow_html=True)
    if st.button("⭐   Tamil & Tanglish Translator", use_container_width=True, key="starred_translator"):
        new_id = str(uuid.uuid4())[:8]
        st.session_state.chats[new_id] = {"title": "Tamil & Tanglish Translator", "messages": []}
        st.session_state.current_chat_id = new_id
        st.session_state.pending_prompt = "Translate between Tamil, Tanglish and English. Ask me what to translate."
        st.rerun()
    st.markdown("<div class='liba-side-label'>RECENTS</div>", unsafe_allow_html=True)
    for cid in list(reversed(list(st.session_state.chats.keys()))):
        chat_title = st.session_state.chats[cid]["title"]
        if search_q and search_q.lower() not in chat_title.lower():
            continue
        if st.button(f"☰   {chat_title[:30]}", key=f"chat_{cid}", use_container_width=True):
            st.session_state.current_chat_id = cid
            st.rerun()
    st.markdown(
        "<div class='liba-profile'><div class='liba-avatar'>R</div>"
        "<div><div style='font-weight:600;'>Rahman</div>"
        "<div style='color:var(--liba-muted);font-size:0.8rem;'>Free plan</div></div></div>",
        unsafe_allow_html=True,
    )

# ================= TOP MODEL / THINKING SELECTOR =================
ROUTING_MODES = {
    "Auto": (gemini_model, ""),
    "Fast": (gemini_model, "Be concise, fast, and direct."),
    "Thinking": (gemini_model, "Think step-by-step carefully and provide deep, structured reasoning."),
    "Vision": (gemini_model, "Excel in visual details and natural Tamil, Tanglish, and English responses."),
}

st.markdown(
    "<div class='liba-topbar'><span class='name'>LIBA AI</span>"
    "<span class='liba-star'>✳</span></div>",
    unsafe_allow_html=True,
)
selected_mode = st.session_state.get("mode_select", "Auto")
model_choice, mode_instruction = ROUTING_MODES[selected_mode]
# Active Chat Reference
current_chat = st.session_state.chats[st.session_state.current_chat_id]
messages = current_chat["messages"]

# Gemini-style greeting + suggestion cards (only when chat is empty)
suggestion_prompt = None
if len(messages) == 0:
    st.markdown(
        "<div class='liba-hero'>"
        "<div class='liba-hero-star'>✳</div>"
        "<div class='liba-hello'>Hello, Rahman</div>"
        "<div class='liba-subtitle'>How can I help you today?</div>"
        "</div>",
        unsafe_allow_html=True,
    )
    suggestions = [
        "💡 Explain simply\nTamil / English",
        "🌐 Kuwait news today\nLive web search",
        "🎨 Create an image\nSea view or art",
        "📄 Write a letter\nJob or email",
    ]
    chip_cols = st.columns(4)
    for i, s in enumerate(suggestions):
        with chip_cols[i]:
            if st.button(s, key=f"chip_{i}", use_container_width=True):
                suggestion_prompt = {"Explain simply": "Explain something simply in Tamil / Tanglish / English", "Kuwait news today": "Latest Kuwait news today", "Create an image": "Make image sea view looking", "Write a letter": "Help me write a job application letter"}[s.split("\n")[0].split(" ", 1)[1]]

# Render Existing Messages + Connectors & Live HTML Preview
for idx, msg in enumerate(messages):
    avatar = "🧑‍💻" if msg["role"] == "user" else "⚛️"
    with st.chat_message(msg["role"], avatar=avatar):
        st.markdown(msg["content"])
        if msg.get("file_bytes"):
            st.download_button(
                f"⬇️ Download {msg.get('file_name', 'file')}",
                data=msg["file_bytes"],
                file_name=msg.get("file_name", "liba_ai_file"),
                mime=msg.get("file_mime", "application/octet-stream"),
                key=f"dl_file_{idx}",
            )
        if msg.get("image_bytes"):
            st.image(msg["image_bytes"], use_container_width=True)
            st.download_button(
                "⬇️ Download Image",
                data=msg["image_bytes"],
                file_name=f"liba_ai_{idx}.png",
                mime="image/png",
                key=f"dl_img_{idx}"
            )

        if msg["role"] == "assistant":
            # Detect HTML code block for Live Web Preview
            html_match = re.search(r"```html\s*(.*?)\s*```", msg["content"], re.DOTALL | re.IGNORECASE)
            if html_match:
                html_code = html_match.group(1)
                with st.expander("🌐 Live Web Code Preview", expanded=True):
                    st.components.v1.html(html_code, height=380, scrolling=True)
                    st.download_button(
                        "⬇️ Download index.html",
                        data=html_code,
                        file_name="index.html",
                        mime="text/html",
                        key=f"dl_html_{idx}"
                    )

            # Compact Connector Action Row
            gmail_body = urllib.parse.quote(msg["content"][:1500])
            c1, c2, c3 = st.columns(3)
            with c1:
                st.link_button("📧 Gmail", f"https://mail.google.com/mail/?view=cm&fs=1&body={gmail_body}", use_container_width=True)
            with c2:
                st.link_button("🎨 Canva", "https://www.canva.com/create/", use_container_width=True)
            with c3:
                if st.session_state.webhook_url.strip():
                    if st.button("🚀 Webhook", key=f"wh_{idx}", use_container_width=True):
                        try:
                            prev_q = messages[idx - 1]["content"] if idx > 0 else ""
                            requests.post(
                                st.session_state.webhook_url.strip(),
                                json={"prompt": prev_q, "response": msg["content"], "source": "LIBA-AI"},
                                timeout=8
                            )
                            st.toast("✅ Sent to Webhook!")
                        except Exception as e:
                            st.error(f"Webhook error: {e}")

# ================= BOTTOM + MENU & FULL-WIDTH CHAT INPUT =================
bottom_container = st.bottom if hasattr(st, "bottom") else st.container()
with bottom_container:
    ctrl_l, ctrl_mid, ctrl_r = st.columns([1, 4, 2], vertical_alignment="center")
    with ctrl_l:
        with st.popover("➕"):
            st.markdown("**📎 Multimodal & Tools**")
            uploaded_img = st.file_uploader("🖼️ Photo / Reference Image", type=["png", "jpg", "jpeg", "webp"], key="plus_img")
            uploaded_doc = st.file_uploader("📄 Document (PDF, Excel, Word, TXT)", type=["pdf", "xlsx", "docx", "txt", "csv"], key="plus_doc")
            audio_value = st.audio_input("🎙️ Voice Mic", key="plus_mic") if hasattr(st, "audio_input") else None

            col_t1, col_t2 = st.columns(2)
            with col_t1:
                create_img_mode = st.toggle("🎨 Create Image", value=False)
            with col_t2:
                use_web_search = st.toggle("🌐 Web Search", value=True)

            st.markdown("---")
            st.markdown("**🔌 App Connectors & Free APIs**")
            canva_mode = st.toggle("🎨 Canva Design Layout Mode", value=False)
            free_api_preset = st.selectbox(
                "🌐 Free Live API",
                ["None", "Live Weather (Kuwait - Open-Meteo)", "Currency Rates (Frankfurter API)", "Tech News (HackerNews API)"],
                key="free_api_select"
            )
            st.text_input(
                "⚡ Webhook URL (Make / n8n / Zapier / GAS)",
                placeholder="https://hook.make.com/...",
                key="webhook_url"
            )
            g1, g2, g3 = st.columns(3)
            with g1:
                st.link_button("📝 Docs", "https://docs.new", use_container_width=True)
            with g2:
                st.link_button("📊 Sheets", "https://sheets.new", use_container_width=True)
            with g3:
                st.link_button("🎨 Canva", "https://www.canva.com/create/", use_container_width=True)

    with ctrl_r:
        st.selectbox("Mode", list(ROUTING_MODES.keys()), label_visibility="collapsed", key="mode_select")
    # Active attachment badges (only shown when active)
    badges = []
    if uploaded_img is not None:
        badges.append(f"<span class='attach-badge'>🖼️ {uploaded_img.name}</span>")
    if uploaded_doc is not None:
        badges.append(f"<span class='attach-badge'>📄 {uploaded_doc.name}</span>")
    if create_img_mode:
        badges.append("<span class='attach-badge'>🎨 Image Mode ON</span>")
    if canva_mode:
        badges.append("<span class='attach-badge'>🎨 Canva Layout ON</span>")
    if badges:
        st.markdown("".join(badges), unsafe_allow_html=True)

    text_prompt = st.chat_input("Ask LIBA AI...")
    st.markdown("<div class='liba-disclaimer'>LIBA AI can make mistakes. Check important information.</div>", unsafe_allow_html=True)

# Handle Voice Transcription
voice_prompt = None
if audio_value is not None and gemini_client:
    audio_bytes = audio_value.getvalue()
    audio_id = hash(audio_bytes)
    if audio_id != st.session_state.last_audio_id:
        st.session_state.last_audio_id = audio_id
        with st.spinner("🎙️ Transcribing voice..."):
            try:
                voice_prompt = gemini_text([
                    types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav"),
                    "Transcribe this voice message exactly as spoken. Output only the transcription.",
                ])
            except Exception as e:
                st.error(f"Voice error: {e}")

prompt = voice_prompt or text_prompt or suggestion_prompt or st.session_state.pending_prompt
st.session_state.pending_prompt = None

if prompt:
    if not gemini_client:
        st.error("⚠️ GEMINI_API_KEY is missing in Streamlit Secrets.")
        st.stop()

    if len(messages) == 0:
        current_chat["title"] = prompt[:28]

    messages.append({"role": "user", "content": prompt})
    with st.chat_message("user", avatar="🧑‍💻"):
        st.markdown(prompt)

    # Check if Image Generation is requested
    img_triggers = ("make image", "create image", "generate image", "draw ", "make a photo", "create a photo", "generate photo")
    is_image_request = create_img_mode or any(prompt.lower().strip().startswith(t) or t in prompt.lower() for t in img_triggers)

    doc_triggers = ("word document", "docx", "word file", "pdf file", "pdf document", "make pdf", "create pdf", "generate pdf")
    is_doc_request = any(w in prompt.lower() for w in doc_triggers)
    excel_triggers = ("excel", "xlsx", "spreadsheet", "sheet")
    is_excel_request = any(w in prompt.lower() for w in excel_triggers) and any(
        w in prompt.lower() for w in ("make", "create", "generate", "blank", "prepare", "give")
    )

    with st.chat_message("assistant", avatar="⚛️"):
        if is_doc_request:
            want_pdf = "pdf" in prompt.lower()
            with st.spinner("📄 Creating your PDF file..." if want_pdf else "📄 Creating your Word document..."):
                try:
                    content = gemini_text(
                        "Write the full document content for this request: " + prompt +
                        "\nFirst line must be the document title. Then blank line, then body paragraphs. "
                        "Plain text only, no markdown symbols, no code fences."
                    )
                    lines = [ln.rstrip() for ln in content.splitlines()]
                    title = lines[0].strip() if lines else "LIBA AI Document"
                    body_lines = lines[1:]
                    if want_pdf:
                        from fpdf import FPDF
                        pdf = FPDF()
                        pdf.set_auto_page_break(auto=True, margin=15)
                        pdf.add_page()
                        pdf.set_font("helvetica", "B", 16)
                        pdf.multi_cell(0, 9, title.encode("latin-1", "replace").decode("latin-1"))
                        pdf.ln(4)
                        pdf.set_font("helvetica", size=12)
                        for ln in body_lines:
                            safe = ln.encode("latin-1", "replace").decode("latin-1")
                            if safe.strip():
                                pdf.multi_cell(0, 8, safe)
                            else:
                                pdf.ln(4)
                        file_bytes = bytes(pdf.output())
                        file_name, file_mime = "liba_ai_document.pdf", "application/pdf"
                        reply_text = "Your PDF file is ready. Tap Download to save it."
                    else:
                        document = docx.Document()
                        document.add_heading(title, level=1)
                        for ln in body_lines:
                            if ln.strip():
                                document.add_paragraph(ln.strip())
                        buf = io.BytesIO()
                        document.save(buf)
                        file_bytes = buf.getvalue()
                        file_name = "liba_ai_document.docx"
                        file_mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        reply_text = "Your Word document is ready. Tap Download to save it, then open it in Microsoft Word or Google Docs."
                    st.markdown(reply_text)
                    st.download_button(
                        f"⬇️ Download {file_name}",
                        data=file_bytes, file_name=file_name, mime=file_mime,
                        key="dl_doc_new",
                    )
                    messages.append({
                        "role": "assistant", "content": reply_text,
                        "file_bytes": file_bytes, "file_name": file_name, "file_mime": file_mime,
                    })
                except Exception as e:
                    err_msg = f"⚠️ Document creation failed: {e}"
                    st.error(err_msg)
                    messages.append({"role": "assistant", "content": err_msg})
        elif is_excel_request:
            with st.spinner("📊 Creating your Excel file..."):
                try:
                    if "blank" in prompt.lower():
                        rows = []
                    else:
                        csv_text = gemini_text(
                            "Create spreadsheet data for this request: " + prompt +
                            "\nOutput ONLY CSV data (header row first, then data rows). "
                            "No explanation, no code fences."
                        )
                        csv_text = csv_text.strip().strip("`")
                        if csv_text.lower().startswith("csv"):
                            csv_text = csv_text[3:].strip()
                        rows = [r for r in csv.reader(io.StringIO(csv_text)) if any(c.strip() for c in r)]
                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = "Sheet1"
                    for r in rows:
                        ws.append(r)
                    for col in ws.columns:
                        ws.column_dimensions[col[0].column_letter].width = 22
                    buf = io.BytesIO()
                    wb.save(buf)
                    file_bytes = buf.getvalue()
                    reply_text = "Your Excel file is ready. Tap Download to save it, then open it in Microsoft Excel or Google Sheets."
                    st.markdown(reply_text)
                    st.download_button(
                        "⬇️ Download liba_ai_sheet.xlsx",
                        data=file_bytes,
                        file_name="liba_ai_sheet.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_excel_new",
                    )
                    messages.append({
                        "role": "assistant", "content": reply_text,
                        "file_bytes": file_bytes, "file_name": "liba_ai_sheet.xlsx",
                        "file_mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    })
                except Exception as e:
                    err_msg = f"⚠️ Excel creation failed: {e}"
                    st.error(err_msg)
                    messages.append({"role": "assistant", "content": err_msg})
        elif is_image_request:
            with st.spinner("🎨 Creating your image..."):
                try:
                    pollinations_key = get_secret("POLLINATIONS_API_KEY")
                    if uploaded_img is not None and pollinations_key:
                        # True photo edit: FLUX.1 Kontext keeps the same person/face
                        mime_type = uploaded_img.type or "image/jpeg"
                        edit_prompt = (
                            f"{prompt}. Keep the exact same person, face, identity, "
                            "hairstyle and facial features from the photo. Photorealistic."
                        )
                        resp = requests.post(
                            "https://gen.pollinations.ai/v1/images/edits",
                            headers={"Authorization": f"Bearer {pollinations_key}"},
                            data={"model": "kontext", "prompt": edit_prompt},
                            files={"image": (uploaded_img.name, uploaded_img.getvalue(), mime_type)},
                            timeout=120,
                        )
                        resp.raise_for_status()
                        data = resp.json()["data"][0]
                        if data.get("b64_json"):
                            gen_bytes = base64.b64decode(data["b64_json"])
                        else:
                            gen_bytes = requests.get(data["url"], timeout=60).content
                        reply_text = f"✨ Edited your photo: *{prompt}*"
                        st.markdown(reply_text)
                        st.image(gen_bytes, use_container_width=True)
                        messages.append({"role": "assistant", "content": reply_text, "image_bytes": gen_bytes})
                        st.rerun()
                    elif uploaded_img is not None:
                        mime_type = uploaded_img.type or "image/jpeg"
                        final_img_prompt = gemini_text([
                            types.Part.from_bytes(data=uploaded_img.getvalue(), mime_type=mime_type),
                            f"Inspect the attached photo and write a single detailed, photorealistic image-generation prompt describing the exact person from the photo (gender, approximate age, ethnicity, hairstyle, facial hair, facial features, and outfit) placed into this requested scene: '{prompt}'. Output ONLY the final image prompt text, nothing else.",
                        ])
                    else:
                        final_img_prompt = gemini_text(
                            f"Turn this into a vivid, detailed photorealistic image generation prompt (output ONLY the prompt text): {prompt}"
                        )

                    encoded_p = urllib.parse.quote(final_img_prompt[:500])
                    gen_bytes = None
                    last_err = None
                    for attempt in range(3):
                        seed = random.randint(1, 999999)
                        img_url = f"https://image.pollinations.ai/prompt/{encoded_p}?width=1024&height=1024&nologo=true&seed={seed}"
                        req = urllib.request.Request(img_url, headers={"User-Agent": "Mozilla/5.0"})
                        try:
                            with urllib.request.urlopen(req, timeout=60) as resp:
                                gen_bytes = resp.read()
                            break
                        except Exception as e:
                            last_err = e
                            time.sleep(3)
                    if not gen_bytes:
                        raise last_err or RuntimeError("Image service unavailable")

                    reply_text = f"✨ Generated image for: *{final_img_prompt}*"
                    st.markdown(reply_text)
                    st.image(gen_bytes, use_container_width=True)
                    messages.append({"role": "assistant", "content": reply_text, "image_bytes": gen_bytes})
                    st.rerun()
                except Exception as e:
                    err_msg = f"⚠️ Image generation failed: {e}"
                    st.error(err_msg)
                    messages.append({"role": "assistant", "content": err_msg})
        else:
            # Build Contexts: Document, Live URLs, Free APIs, Web Search
            file_context = ""
            if uploaded_doc is not None:
                doc_text = extract_file_text(uploaded_doc)
                file_context = f"\n\nUploaded Document ({uploaded_doc.name}):\n{doc_text}"

            urls_found = re.findall(r"https?://[^\s]+", prompt)
            url_context = ""
            if urls_found:
                with st.spinner("🔗 Reading website link..."):
                    url_context = f"\n\nExtracted Website Content:\n{extract_urls_content(urls_found)}"

            api_context = fetch_free_api_context(free_api_preset)

            web_context = ""
            if use_web_search and gemini_client and uploaded_doc is None and uploaded_img is None and not urls_found:
                with st.spinner("🌐 Searching live web..."):
                    try:
                        search_text = gemini_text(
                            f"Search the web and summarise the latest relevant facts with source links for: {prompt}",
                            use_search=True,
                        )
                        web_context = f"\n\nLatest Web Search Results:\n{search_text}\nCite source links naturally when helpful."
                    except Exception:
                        web_context = ""

            canva_instruction = "\nFormat the response as structured Canva presentation/poster slide blocks (Slide Title, Headline, Visual Suggestion, Body Copy) ready to copy into Canva." if canva_mode else ""

            system_prompt = (
                "You are LIBA AI (Next-Gen AI), a smart, versatile multimodal AI assistant. "
                "Respond naturally in the user's language (Tamil, Tanglish, or English). "
                "When asked to build a web page or web app, provide a complete single-file ```html ... ``` block with inline CSS/JS so it can be previewed live. "
                + mode_instruction
                + canva_instruction
                + file_context
                + url_context
                + api_context
                + web_context
            )

            with st.spinner("⚡ LIBA AI is thinking..."):
                try:
                    pollinations_key = get_secret("POLLINATIONS_API_KEY")
                    if uploaded_img is not None and pollinations_key:
                        # True photo edit: FLUX.1 Kontext keeps the same person/face
                        mime_type = uploaded_img.type or "image/jpeg"
                        edit_prompt = (
                            f"{prompt}. Keep the exact same person, face, identity, "
                            "hairstyle and facial features from the photo. Photorealistic."
                        )
                        resp = requests.post(
                            "https://gen.pollinations.ai/v1/images/edits",
                            headers={"Authorization": f"Bearer {pollinations_key}"},
                            data={"model": "kontext", "prompt": edit_prompt},
                            files={"image": (uploaded_img.name, uploaded_img.getvalue(), mime_type)},
                            timeout=120,
                        )
                        resp.raise_for_status()
                        data = resp.json()["data"][0]
                        if data.get("b64_json"):
                            gen_bytes = base64.b64decode(data["b64_json"])
                        else:
                            gen_bytes = requests.get(data["url"], timeout=60).content
                        reply_text = f"✨ Edited your photo: *{prompt}*"
                        st.markdown(reply_text)
                        st.image(gen_bytes, use_container_width=True)
                        messages.append({"role": "assistant", "content": reply_text, "image_bytes": gen_bytes})
                        st.rerun()
                    elif uploaded_img is not None:
                        mime_type = uploaded_img.type or "image/jpeg"
                        reply = gemini_text(
                            [
                                types.Part.from_bytes(data=uploaded_img.getvalue(), mime_type=mime_type),
                                prompt,
                            ],
                            system_instruction=system_prompt,
                        )
                    else:
                        history = [
                            types.Content(
                                role="model" if m["role"] == "assistant" else "user",
                                parts=[types.Part.from_text(text=m["content"])],
                            )
                            for m in messages
                        ]
                        reply = gemini_text(history, system_instruction=system_prompt)
                except Exception as e:
                    reply = f"⚠️ API Error: {e}"

                messages.append({"role": "assistant", "content": reply})
                st.rerun()
