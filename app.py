import os
import base64
import uuid
import re
import random
from urllib.parse import quote
from urllib.request import Request, urlopen
import streamlit as st
from groq import Groq
from tavily import TavilyClient
from pypdf import PdfReader
import openpyxl
import docx

# Page Configuration
st.set_page_config(
    page_title="LIBA AI | Next-Gen AI",
    page_icon="⚛️",
    layout="wide",
    initial_sidebar_state="expanded"
)

# API Clients Setup
# Keep the interface usable even before deployment secrets are configured.
def get_secret(name):
    try:
        return st.secrets.get(name)
    except Exception:
        return os.environ.get(name)

GROQ_API_KEY = get_secret("GROQ_API_KEY")
TAVILY_API_KEY = get_secret("TAVILY_API_KEY")
groq_client = Groq(api_key=GROQ_API_KEY) if GROQ_API_KEY else None
tavily_client = TavilyClient(api_key=TAVILY_API_KEY) if TAVILY_API_KEY else None

# Custom Gemini + ChatGPT Inspired Dark UI Styling
st.markdown("""
<style>
    .stApp {
        background: radial-gradient(circle at 50% 15%, #161d33 0%, #0b0e17 65%);
        color: #F1F5F9;
    }
    section[data-testid="stSidebar"] {
        background-color: #0F1320 !important;
        border-right: 1px solid rgba(148, 163, 184, 0.12);
    }
    .liba-hero {
        text-align: center;
        padding: 1.5rem 1rem 1rem 1rem;
        max-width: 780px;
        margin: 0 auto;
    }
    .liba-title {
        font-size: 2.3rem;
        font-weight: 800;
        background: linear-gradient(90deg, #38BDF8 0%, #A855F7 50%, #EC4899 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-top: 0.4rem;
        margin-bottom: 0.2rem;
    }
    .liba-subtitle {
        color: #94A3B8;
        font-size: 0.95rem;
        margin-bottom: 1.5rem;
    }
    .status-pill {
        display: inline-block;
        padding: 4px 12px;
        border-radius: 999px;
        background: rgba(56, 189, 248, 0.12);
        border: 1px solid rgba(56, 189, 248, 0.3);
        color: #7DD3FC;
        font-size: 0.78rem;
        margin: 0 4px 12px 4px;
    }
    .feature-card {
        background: rgba(20, 26, 43, 0.85);
        border: 1px solid rgba(148, 163, 184, 0.16);
        border-radius: 14px;
        padding: 14px 16px;
        height: 100%;
        transition: all 0.2s ease;
    }
    .feature-card:hover {
        border-color: #38BDF8;
        box-shadow: 0 0 18px rgba(56, 189, 248, 0.18);
    }
    .feature-card h4 {
        margin: 0 0 6px 0;
        font-size: 0.98rem;
        color: #F8FAFC;
    }
    .feature-card p {
        margin: 0;
        font-size: 0.82rem;
        color: #94A3B8;
        line-height: 1.4;
    }
    .stChatMessage {
        background-color: rgba(19, 24, 38, 0.75);
        border: 1px solid rgba(148, 163, 184, 0.1);
        border-radius: 14px;
        padding: 0.8rem 1rem;
        margin-bottom: 0.6rem;
    }
    [data-testid="stBottom"] [data-testid="stHorizontalBlock"] {
        display: flex !important;
        flex-direction: row !important;
        flex-wrap: nowrap !important;
        align-items: center !important;
        background: #161D33 !important;
        border: 1px solid rgba(148, 163, 184, 0.25) !important;
        border-radius: 28px !important;
        padding: 4px 8px !important;
        gap: 6px !important;
    }
    [data-testid="stBottom"] [data-testid="stPopover"] > button,
    div[data-testid="stPopover"] > button {
        border-radius: 50% !important;
        background: rgba(56, 189, 248, 0.14) !important;
        border: none !important;
        box-shadow: none !important;
        color: #F8FAFC;
        min-height: 38px !important;
        height: 38px !important;
        width: 38px !important;
        padding: 0 !important;
        font-size: 1.1rem;
    }
    [data-testid="stBottom"] [data-testid="stChatInput"],
    [data-testid="stBottom"] [data-testid="stChatInput"] > div,
    [data-testid="stBottom"] [data-testid="stChatInput"] textarea {
        background: transparent !important;
        border: none !important;
        box-shadow: none !important;
    }
    [data-testid="stPopoverBody"] {
        max-width: 290px !important;
        background: #13182B !important;
        border: 1px solid rgba(148, 163, 184, 0.2) !important;
        border-radius: 18px !important;
        padding: 10px !important;
    }
    [data-testid="stPopoverBody"] [data-testid="stFileUploaderDropzone"] {
        padding: 6px 10px !important;
        border: 1px solid rgba(148, 163, 184, 0.16) !important;
        border-radius: 12px !important;
        min-height: 0 !important;
    }
    [data-testid="stPopoverBody"] [data-testid="stFileUploaderDropzoneInstructions"],
    [data-testid="stPopoverBody"] [data-testid="stFileUploaderDropzone"] small {
        display: none !important;
    }
    [data-testid="stPopoverBody"] [data-testid="stFileUploaderDropzone"] button {
        padding: 6px 10px !important;
        min-height: 30px !important;
        border-radius: 10px !important;
    }
    [data-testid="stPopoverBody"] [data-testid="stAudioInput"] {
        margin: 4px 0 !important;
    }
    div[data-testid="stSelectbox"] {
        max-width: 430px;
        margin: 0 auto 0.7rem auto;
    }
    div[data-testid="stSelectbox"] > div {
        background: #161D33;
        border: 1px solid rgba(148, 163, 184, 0.24);
        border-radius: 999px;
        box-shadow: 0 0 18px rgba(56, 189, 248, 0.12);
    }
</style>
""", unsafe_allow_html=True)

# Glowing Orbital Atom SVG Logo (Matches LIBA AI Next-Gen AI Identity)
ATOM_SVG = """
<svg width="96" height="96" viewBox="0 0 120 120" xmlns="http://www.w3.org/2000/svg">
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

# Session State for Multi-Chat History (ChatGPT / Gemini Style)
if "chats" not in st.session_state:
    first_id = str(uuid.uuid4())[:8]
    st.session_state.chats = {first_id: {"title": "New Conversation", "messages": []}}
    st.session_state.current_chat_id = first_id

if "last_audio_id" not in st.session_state:
    st.session_state.last_audio_id = None

if "quick_prompt" not in st.session_state:
    st.session_state.quick_prompt = None

# Helper: Extract Document Text
def extract_file_text(file):
    try:
        file_name = file.name.lower()
        text = ""
        if file_name.endswith(".pdf"):
            reader = PdfReader(file)
            for i, page in enumerate(reader.pages):
                page_text = page.extract_text() or ""
                text += f"\n--- Page {i+1} ---\n{page_text}"
        elif file_name.endswith(".xlsx"):
            wb = openpyxl.load_workbook(file, data_only=True)
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                text += f"\n--- Sheet: {sheet} ---\n"
                for row in ws.iter_rows(values_only=True):
                    row_vals = [str(cell) if cell is not None else "" for cell in row]
                    if any(row_vals):
                        text += " | ".join(row_vals) + "\n"
        elif file_name.endswith(".docx"):
            doc = docx.Document(file)
            text = "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
        elif file_name.endswith((".txt", ".csv")):
            text = file.read().decode("utf-8", errors="ignore")
        return text[:25000]
    except Exception as e:
        st.sidebar.error(f"File read error: {e}")
        return ""


def is_image_generation_request(text):
    """Return True for direct image-generation requests without hijacking normal questions."""
    normalized = text.lower().strip()
    patterns = (
        r"\b(generate|create|draw|make|design|render|paint|illustrate)\b.*\b(image|picture|photo|poster|wallpaper|logo|art|illustration)\b",
        r"\b(image|picture|photo|poster|wallpaper|logo|art|illustration)\b.*\b(generate|create|draw|make|design|render|paint|illustrate)\b",
        r"^(generate|create|draw|make|design|render|paint|illustrate)\b",
    )
    return any(re.search(pattern, normalized) for pattern in patterns)


def refine_image_prompt(user_prompt, model_name="openai/gpt-oss-20b"):
    """Use Groq when available to turn a request into a concise visual prompt."""
    fallback = re.sub(
        r"^\s*(please\s+)?(generate|create|draw|make|design|render|paint|illustrate)\s*(an?\s+)?(image|picture|photo|poster|wallpaper|logo|art|illustration)?\s*[:,-]?\s*",
        "",
        user_prompt,
        flags=re.IGNORECASE,
    ).strip()
    fallback = fallback or user_prompt.strip()
    if groq_client is None:
        return fallback
    try:
        completion = groq_client.chat.completions.create(
            model=model_name,
            messages=[
                {"role": "system", "content": "Rewrite the user's image request as one detailed English visual prompt. Return only the prompt, no quotes, no explanation, and do not add text unless requested."},
                {"role": "user", "content": user_prompt},
            ],
        )
        refined = (completion.choices[0].message.content or "").strip()
        return refined or fallback
    except Exception:
        return fallback


def refine_reference_image_prompt(user_prompt, uploaded_img):
    """Describe the uploaded person and requested scene for reference-aware generation."""
    fallback = refine_image_prompt(user_prompt)
    if groq_client is None or uploaded_img is None:
        return fallback
    try:
        img_b64 = base64.b64encode(uploaded_img.getvalue()).decode("utf-8")
        mime_type = uploaded_img.type or "image/jpeg"
        instruction = (
            "Inspect the attached photo and write a single detailed, photorealistic "
            "image-generation prompt describing the exact person from the photo "
            "(gender, approximate age, ethnicity, hairstyle, facial hair, facial "
            "features, and outfit) placed into the user's requested scene. Output "
            "ONLY the final image prompt text, nothing else."
        )
        completion = groq_client.chat.completions.create(
            model="qwen/qwen3.8-27b",
            messages=[
                {"role": "system", "content": instruction},
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": user_prompt},
                        {"type": "image_url", "image_url": {"url": f"data:{mime_type};base64,{img_b64}"}},
                    ],
                },
            ],
        )
        refined = (completion.choices[0].message.content or "").strip()
        return refined or fallback
    except Exception:
        return fallback


def pollinations_image_url(prompt, seed=None):
    seed = seed if seed is not None else random.randint(0, 2_147_483_647)
    return f"https://image.pollinations.ai/prompt/{quote(prompt, safe='')}?width=1024&height=1024&nologo=true&seed={seed}"


def download_image_bytes(image_url):
    try:
        request = Request(image_url, headers={"User-Agent": "LIBA-AI/1.0"})
        with urlopen(request, timeout=45) as response:
            return response.read()
    except Exception:
        return None

# ================= SIDEBAR =================
with st.sidebar:
    if st.button("➕ New Chat", use_container_width=True, type="primary"):
        new_id = str(uuid.uuid4())[:8]
        st.session_state.chats[new_id] = {"title": "New Conversation", "messages": []}
        st.session_state.current_chat_id = new_id
        st.session_state.last_audio_id = None
        st.rerun()

    st.markdown("### 💬 Recent Chats")
    for cid in list(reversed(list(st.session_state.chats.keys()))):
        chat_title = st.session_state.chats[cid]["title"]
        if st.button(f"💭 {chat_title[:24]}", key=f"chat_{cid}", use_container_width=True):
            st.session_state.current_chat_id = cid
            st.rerun()

# Active Chat Reference
current_chat = st.session_state.chats[st.session_state.current_chat_id]
messages = current_chat["messages"]

# ================= MAIN WORKSPACE =================
MODEL_OPTIONS = {
    "⚡ Auto — Smart Routing": ("openai/gpt-oss-120b", ""),
    "🚀 Fast — Everyday Help": ("openai/gpt-oss-20b", ""),
    "🧠 Thinking — Deep Reasoning": (
        "openai/gpt-oss-120b",
        "Think step-by-step thoroughly before answering. Keep the reasoning internal and provide a clear, accurate final answer.",
    ),
    "👁️ Vision & Multilingual": ("qwen/qwen3.8-27b", ""),
}
model_pill_left, model_pill, model_pill_right = st.columns([1, 2, 1])
with model_pill:
    thinking_level = st.selectbox(
        "Model / Thinking Level",
        list(MODEL_OPTIONS.keys()),
        index=0,
        key="top_model_thinking_selector",
        label_visibility="collapsed",
    )
model_choice, thinking_instruction = MODEL_OPTIONS[thinking_level]

# Ultra-clean Gemini-style empty state.
if len(messages) == 0:
    st.markdown(
        f"<div class='liba-hero'>"
        f"{ATOM_SVG}"
        f"<div class='liba-title'>Welcome to LIBA AI</div>"
        f"<div class='liba-subtitle'>How can I help you today?</div>"
        f"</div>",
        unsafe_allow_html=True,
    )

# Display Chat History
for msg in messages:
    avatar = "🧑‍💻" if msg["role"] == "user" else "⚛️"
    with st.chat_message(msg["role"], avatar=avatar):
        st.markdown(msg["content"])
        if msg.get("image_url"):
            try:
                st.image(msg.get("image_bytes") or msg["image_url"], use_container_width=True)
            except Exception:
                st.markdown(f"[Open generated image]({msg['image_url']})")
            if msg.get("image_bytes"):
                st.download_button(
                    "⬇️ Download Image",
                    data=msg["image_bytes"],
                    file_name="liba-ai-generated-image.png",
                    mime="image/png",
                    key=f"download_{msg.get('image_id', uuid.uuid4().hex)}",
                )

# Gemini-style bottom-pinned plus menu and chat input.
voice_prompt = None
active_image_name = st.session_state.get("active_image_name")
active_doc_name = st.session_state.get("active_doc_name")
active_mode = st.session_state.get("active_image_mode", False)
if active_image_name or active_doc_name or active_mode:
    indicator_col, dismiss_col = st.columns([11, 1])
    indicators = []
    if active_image_name:
        indicators.append(f"📎 {active_image_name} attached")
    if active_doc_name:
        indicators.append(f"📎 {active_doc_name} attached")
    if active_mode:
        indicators.append("🎨 Create Image active")
    with indicator_col:
        st.caption(" · ".join(indicators))
    with dismiss_col:
        if st.button("×", key="dismiss_attachment_indicator", help="Dismiss attachment status"):
            st.session_state.active_image_name = None
            st.session_state.active_doc_name = None
            st.session_state.active_image_mode = False
            st.rerun()

bottom_context = getattr(st, "_bottom", None)
if bottom_context is None:
    bottom_context = st.container()
with bottom_context:
    try:
        col_plus, col_input = st.columns([1, 9], vertical_alignment="center")
    except TypeError:
        col_plus, col_input = st.columns([1, 9])

    with col_plus:
        with st.popover("➕", use_container_width=True):
            st.markdown("##### Add to LIBA AI")
            uploaded_img = st.file_uploader(
                "🖼️ Photos & Camera",
                type=["png", "jpg", "jpeg", "webp"],
                label_visibility="collapsed",
                key="chat_image_uploader",
            )
            uploaded_doc = st.file_uploader(
                "📄 Files (PDF, Excel, Word)",
                type=["pdf", "xlsx", "docx", "txt", "csv"],
                label_visibility="collapsed",
                key="chat_document_uploader",
            )
            if hasattr(st, "audio_input"):
                audio_value = st.audio_input("Voice Input", label_visibility="collapsed", key="chat_voice_input")
            else:
                audio_value = None
            st.markdown("<hr style='margin:6px 0;border-color:rgba(148,163,184,0.16);'>", unsafe_allow_html=True)
            generate_image_mode = st.toggle("🎨 Create Image", value=False, key="generate_image_mode")
            use_web_search = st.toggle("🌐 Live Web Search", value=True, key="live_web_search")

            if uploaded_img is not None:
                st.session_state.active_image_name = uploaded_img.name
            if uploaded_doc is not None:
                st.session_state.active_doc_name = uploaded_doc.name
            st.session_state.active_image_mode = generate_image_mode

    file_context = ""
    if uploaded_doc is not None:
        extracted = extract_file_text(uploaded_doc)
        if extracted:
            file_context = f"\n\nUploaded Document ({uploaded_doc.name}) Content:\n{extracted}\nAnswer user questions using this document content accurately."

    if audio_value is not None:
        audio_bytes = audio_value.getvalue()
        audio_id = hash(audio_bytes)
        if audio_id != st.session_state.last_audio_id:
            st.session_state.last_audio_id = audio_id
            with st.spinner("🎙️ Transcribing voice..."):
                try:
                    if groq_client is None:
                        st.error("GROQ_API_KEY is not configured, so voice transcription is unavailable.")
                        transcription = None
                    else:
                        transcription = groq_client.audio.transcriptions.create(
                            file=("voice.wav", audio_bytes),
                            model="whisper-large-v3-turbo",
                        )
                    if transcription is not None:
                        voice_prompt = transcription.text
                except Exception as e:
                    st.error(f"Voice transcription error: {e}")

    with col_input:
        text_prompt = st.chat_input("Ask LIBA AI anything (Tamil / Tanglish / English)...")

prompt = voice_prompt or text_prompt or st.session_state.quick_prompt
st.session_state.quick_prompt = None

if prompt:
    if len(messages) == 0:
        current_chat["title"] = prompt[:28]

    messages.append({"role": "user", "content": prompt})
    with st.chat_message("user", avatar="🧑‍💻"):
        st.markdown(prompt)

    image_url = None
    image_bytes = None
    image_id = None
    is_image_request = generate_image_mode or is_image_generation_request(prompt)

    with st.chat_message("assistant", avatar="⚛️"):
        if is_image_request:
            with st.spinner("🎨 Creating your image..."):
                if uploaded_img is not None:
                    refined_prompt = refine_reference_image_prompt(prompt, uploaded_img)
                else:
                    refined_prompt = refine_image_prompt(prompt, model_choice)
                image_url = pollinations_image_url(refined_prompt)
                image_bytes = download_image_bytes(image_url)
            st.markdown(f"Here is your generated image for: **{refined_prompt}**")
            try:
                st.image(image_bytes or image_url, use_container_width=True)
            except Exception:
                st.markdown(f"[Open generated image]({image_url})")
            image_id = uuid.uuid4().hex
            if image_bytes:
                st.download_button(
                    "⬇️ Download Image",
                    data=image_bytes,
                    file_name="liba-ai-generated-image.png",
                    mime="image/png",
                    key=f"download_{image_id}",
                )
            else:
                st.caption("The image is displayed from Pollinations.ai. Use the image URL if download is temporarily unavailable.")
            reply = f"Generated image: {refined_prompt}"
        else:
            web_context = ""
            if use_web_search and uploaded_doc is None and uploaded_img is None and tavily_client is not None:
                with st.spinner("🌐 Searching live web..."):
                    try:
                        search_result = tavily_client.search(query=prompt, max_results=3)
                        results_text = "\n".join([f"- {r['title']}: {r['content']} ({r['url']})" for r in search_result.get("results", [])])
                        web_context = f"\n\nLatest Web Search Results:\n{results_text}\nUse these results to answer accurately with source links."
                    except Exception:
                        web_context = ""

            system_prompt = (
                "You are LIBA AI (Next-Gen AI), a smart, ultra-fast multimodal AI assistant. "
                "Respond naturally in the user's language (including Tamil, Tanglish, and English)."
                + (f"\n\n{thinking_instruction}" if thinking_instruction else "")
                + file_context
                + web_context
            )
            with st.spinner("⚡ LIBA AI is thinking..."):
                try:
                    if groq_client is None:
                        reply = "⚠️ LIBA AI is ready, but GROQ_API_KEY is not configured yet. Add it to Streamlit secrets to enable AI responses."
                    elif uploaded_img is not None:
                        img_b64 = base64.b64encode(uploaded_img.getvalue()).decode("utf-8")
                        mime_type = uploaded_img.type or "image/jpeg"
                        vision_messages = [
                            {"role": "system", "content": system_prompt},
                            {
                                "role": "user",
                                "content": [
                                    {"type": "text", "text": prompt},
                                    {"type": "image_url", "image_url": {"url": f"data:{mime_type};base64,{img_b64}"}},
                                ],
                            },
                        ]
                        chat_completion = groq_client.chat.completions.create(
                            messages=vision_messages,
                            model="qwen/qwen3.8-27b",
                        )
                        reply = chat_completion.choices[0].message.content
                    else:
                        chat_history = [{"role": item["role"], "content": item["content"]} for item in messages]
                        chat_completion = groq_client.chat.completions.create(
                            messages=[{"role": "system", "content": system_prompt}] + chat_history,
                            model=model_choice,
                        )
                        reply = chat_completion.choices[0].message.content
                except Exception as e:
                    reply = f"⚠️ API Error: {e}"
            st.markdown(reply)

    assistant_message = {"role": "assistant", "content": reply}
    if image_url:
        assistant_message.update({"image_url": image_url, "image_bytes": image_bytes, "image_id": image_id})
    messages.append(assistant_message)
