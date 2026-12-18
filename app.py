import os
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
from openai import OpenAI
from tavily import TavilyClient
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


openai_key = get_secret("OPENAI_API_KEY")
openai_model = get_secret("OPENAI_MODEL") or "gpt-4o-mini"
tavily_key = get_secret("TAVILY_API_KEY")
openai_client = OpenAI(api_key=openai_key) if openai_key else None
tavily_client = TavilyClient(api_key=tavily_key) if tavily_key else None

# Custom Gemini + ChatGPT Inspired Dark UI Styling (Mobile-Safe)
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
        padding: 2.2rem 1rem 1.2rem 1rem;
        max-width: 720px;
        margin: 0 auto;
    }
    .liba-title {
        font-size: 2.2rem;
        font-weight: 800;
        background: linear-gradient(90deg, #38BDF8 0%, #A855F7 50%, #EC4899 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-top: 0.4rem;
        margin-bottom: 0.25rem;
    }
    .liba-subtitle {
        color: #94A3B8;
        font-size: 0.95rem;
    }
    .stChatMessage {
        background-color: rgba(19, 24, 38, 0.78);
        border: 1px solid rgba(148, 163, 184, 0.12);
        border-radius: 16px;
        padding: 0.85rem 1rem;
        margin-bottom: 0.65rem;
    }
    /* Compact floating + pill above full-width mobile chat input */
    [data-testid="stBottom"] [data-testid="stPopover"] > button {
        width: fit-content !important;
        min-width: 44px !important;
        height: 36px !important;
        border-radius: 999px !important;
        padding: 2px 14px !important;
        background: #161D33 !important;
        border: 1px solid rgba(56, 189, 248, 0.35) !important;
        color: #F8FAFC !important;
        font-size: 1rem !important;
    }
    .attach-badge {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 999px;
        background: rgba(56, 189, 248, 0.14);
        border: 1px solid rgba(56, 189, 248, 0.3);
        color: #7DD3FC;
        font-size: 0.75rem;
        margin-right: 6px;
        margin-bottom: 4px;
    }
</style>
""", unsafe_allow_html=True)

ATOM_SVG = """
<svg width="88" height="88" viewBox="0 0 120 120" xmlns="http://www.w3.org/2000/svg">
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
        if tavily_client:
            try:
                res = tavily_client.extract(urls=[url])
                items = res.get("results", [])
                if items:
                    content = items[0].get("raw_content", "")[:12000]
            except Exception:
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

# ================= MINIMAL SIDEBAR =================
with st.sidebar:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=120)
    else:
        st.markdown(f"<div style='display:flex;align-items:center;gap:10px;'>{ATOM_SVG}<div><strong style='font-size:1.15rem;color:#F8FAFC;'>LIBA AI</strong><br><span style='font-size:0.7rem;color:#38BDF8;letter-spacing:1.4px;'>NEXT-GEN AI</span></div></div>", unsafe_allow_html=True)

    st.markdown("")
    if st.button("➕ New Chat", use_container_width=True, type="primary"):
        new_id = str(uuid.uuid4())[:8]
        st.session_state.chats[new_id] = {"title": "New Conversation", "messages": []}
        st.session_state.current_chat_id = new_id
        st.session_state.last_audio_id = None
        st.rerun()

    st.markdown("---")
    st.markdown("### 💬 Recent Chats")
    for cid in list(reversed(list(st.session_state.chats.keys()))):
        chat_title = st.session_state.chats[cid]["title"]
        if st.button(f"💭 {chat_title[:24]}", key=f"chat_{cid}", use_container_width=True):
            st.session_state.current_chat_id = cid
            st.rerun()

# ================= TOP MODEL / THINKING SELECTOR =================
ROUTING_MODES = {
    "⚡ Auto — Smart Routing": (openai_model, ""),
    "🚀 Fast — Everyday Help": (openai_model, "Be concise, fast, and direct."),
    "🧠 Thinking — Deep Reasoning": (openai_model, "Think step-by-step carefully and provide deep, structured reasoning."),
    "👁️ Vision & Multilingual": (openai_model, "Excel in visual details and natural Tamil, Tanglish, and English responses."),
}

selected_mode = st.selectbox(
    "Thinking Mode",
    list(ROUTING_MODES.keys()),
    label_visibility="collapsed"
)
model_choice, mode_instruction = ROUTING_MODES[selected_mode]

# Active Chat Reference
current_chat = st.session_state.chats[st.session_state.current_chat_id]
messages = current_chat["messages"]

# Clean Center Hero Screen (Only when chat is empty)
if len(messages) == 0:
    st.markdown(
        f"<div class='liba-hero'>"
        f"{ATOM_SVG}"
        f"<div class='liba-title'>Welcome to LIBA AI</div>"
        f"<div class='liba-subtitle'>How can I help you today?</div>"
        f"</div>",
        unsafe_allow_html=True
    )

# Render Existing Messages + Connectors & Live HTML Preview
for idx, msg in enumerate(messages):
    avatar = "🧑‍💻" if msg["role"] == "user" else "⚛️"
    with st.chat_message(msg["role"], avatar=avatar):
        st.markdown(msg["content"])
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

    text_prompt = st.chat_input("Ask LIBA AI anything (Tamil / Tanglish / English)...")

# Handle Voice Transcription
voice_prompt = None
if audio_value is not None and openai_client:
    audio_bytes = audio_value.getvalue()
    audio_id = hash(audio_bytes)
    if audio_id != st.session_state.last_audio_id:
        st.session_state.last_audio_id = audio_id
        with st.spinner("🎙️ Transcribing voice..."):
            try:
                transcription = openai_client.audio.transcriptions.create(
                    file=("voice.wav", audio_bytes),
                    model="whisper-1",
                )
                voice_prompt = transcription.text
            except Exception as e:
                st.error(f"Voice error: {e}")

prompt = voice_prompt or text_prompt

if prompt:
    if not openai_client:
        st.error("⚠️ OPENAI_API_KEY is missing in Streamlit Secrets.")
        st.stop()

    if len(messages) == 0:
        current_chat["title"] = prompt[:28]

    messages.append({"role": "user", "content": prompt})
    with st.chat_message("user", avatar="🧑‍💻"):
        st.markdown(prompt)

    # Check if Image Generation is requested
    img_triggers = ("make image", "create image", "generate image", "draw ", "make a photo", "create a photo", "generate photo")
    is_image_request = create_img_mode or any(prompt.lower().strip().startswith(t) or t in prompt.lower() for t in img_triggers)

    with st.chat_message("assistant", avatar="⚛️"):
        if is_image_request:
            with st.spinner("🎨 Creating your image..."):
                try:
                    if uploaded_img is not None:
                        img_b64 = base64.b64encode(uploaded_img.getvalue()).decode("utf-8")
                        mime_type = uploaded_img.type or "image/jpeg"
                        ref_res = openai_client.chat.completions.create(
                            model=openai_model,
                            messages=[{
                                "role": "user",
                                "content": [
                                    {"type": "text", "text": f"Inspect the attached photo and write a single detailed, photorealistic image-generation prompt describing the exact person from the photo (gender, approximate age, ethnicity, hairstyle, facial hair, facial features, and outfit) placed into this requested scene: '{prompt}'. Output ONLY the final image prompt text, nothing else."},
                                    {"type": "image_url", "image_url": {"url": f"data:{mime_type};base64,{img_b64}"}},
                                ],
                            }],
                        )
                        final_img_prompt = ref_res.choices[0].message.content.strip()
                    else:
                        refine_res = openai_client.chat.completions.create(
                            model=openai_model,
                            messages=[{"role": "user", "content": f"Turn this into a vivid, detailed photorealistic image generation prompt (output ONLY the prompt text): {prompt}"}],
                        )
                        final_img_prompt = refine_res.choices[0].message.content.strip()

                    encoded_p = urllib.parse.quote(final_img_prompt[:900])
                    seed = random.randint(1, 999999)
                    img_url = f"https://image.pollinations.ai/prompt/{encoded_p}?width=1024&height=1024&nologo=true&seed={seed}"
                    req = urllib.request.Request(img_url, headers={"User-Agent": "Mozilla/5.0"})
                    with urllib.request.urlopen(req, timeout=35) as resp:
                        gen_bytes = resp.read()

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
            if use_web_search and tavily_client and uploaded_doc is None and uploaded_img is None and not urls_found:
                with st.spinner("🌐 Searching live web..."):
                    try:
                        search_result = tavily_client.search(query=prompt, max_results=3)
                        results_text = "\n".join([f"- {r['title']}: {r['content']} ({r['url']})" for r in search_result.get("results", [])])
                        web_context = f"\n\nLatest Web Search Results:\n{results_text}\nCite source links naturally when helpful."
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
                    if uploaded_img is not None:
                        img_b64 = base64.b64encode(uploaded_img.getvalue()).decode("utf-8")
                        mime_type = uploaded_img.type or "image/jpeg"
                        chat_completion = openai_client.chat.completions.create(
                            model=openai_model,
                            messages=[
                                {"role": "system", "content": system_prompt},
                                {
                                    "role": "user",
                                    "content": [
                                        {"type": "text", "text": prompt},
                                        {"type": "image_url", "image_url": {"url": f"data:{mime_type};base64,{img_b64}"}},
                                    ],
                                },
                            ],
                        )
                    else:
                        clean_history = [{"role": m["role"], "content": m["content"]} for m in messages]
                        chat_completion = openai_client.chat.completions.create(
                            model=model_choice,
                            messages=[{"role": "system", "content": system_prompt}] + clean_history,
                        )
                    reply = chat_completion.choices[0].message.content
                except Exception as e:
                    reply = f"⚠️ API Error: {e}"

                messages.append({"role": "assistant", "content": reply})
                st.rerun()
