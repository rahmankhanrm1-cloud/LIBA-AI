import os
import io
import csv
import re
import time
import random
import base64
import uuid
import datetime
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

def _gemini_config(system_instruction=None, use_search=False,
                   temperature=None, max_output_tokens=None):
    config_kwargs = {}
    if system_instruction:
        config_kwargs["system_instruction"] = system_instruction
    # NOTE: do NOT attach the google_search grounding tool here. On the
    # Gemini free tier with 3.x models, grounding quota is 0, so every
    # search question fails with 429 RESOURCE_EXHAUSTED. Web results are
    # fetched free via ddgs instead (see web_search_context).
    if temperature is not None:
        config_kwargs["temperature"] = temperature
    if max_output_tokens is not None:
        config_kwargs["max_output_tokens"] = max_output_tokens
    return types.GenerateContentConfig(**config_kwargs) if config_kwargs else None


def _is_retryable(error):
    text = str(error).lower()
    return any(code in text for code in ("429", "500", "502", "503", "504",
                                         "resource_exhausted", "unavailable",
                                         "overloaded", "timeout"))


def friendly_error(error):
    """Short, human error instead of a raw API traceback."""
    text = str(error).lower()
    if "429" in text or "resource_exhausted" in text or "quota" in text:
        return ("⚠️ Free limit ippo mudinjudhu. Konja neram kalichu marupadiyum "
                "try pannunga. (Free limit reached — please try again in a little while.)")
    if "api key" in text or "api_key" in text or "401" in text or "403" in text:
        return ("⚠️ API key problem. Streamlit Secrets-il GEMINI_API_KEY correct-a "
                "irukka nu check pannunga.")
    return ("⚠️ Ippo reply panna mudiyala. Marupadiyum try pannunga. "
            "(Something went wrong — please try again.)")


def gemini_text(contents, system_instruction=None, use_search=False,
                temperature=None, max_output_tokens=None):
    """Single Gemini call with one automatic retry on temporary errors."""
    config = _gemini_config(system_instruction, use_search,
                            temperature, max_output_tokens)
    last_error = None
    for attempt in range(2):
        try:
            resp = gemini_client.models.generate_content(
                model=gemini_model, contents=contents, config=config
            )
            return (resp.text or "").strip()
        except Exception as e:
            last_error = e
            if attempt == 0 and _is_retryable(e):
                time.sleep(2)
                continue
            raise
    raise last_error


def gemini_stream(contents, system_instruction=None, use_search=False,
                  temperature=None, max_output_tokens=None):
    """Yield reply text chunk by chunk, ChatGPT-style."""
    config = _gemini_config(system_instruction, use_search,
                            temperature, max_output_tokens)
    stream = gemini_client.models.generate_content_stream(
        model=gemini_model, contents=contents, config=config
    )
    for chunk in stream:
        text = getattr(chunk, "text", None)
        if text:
            yield text


def fallback_chat(history_messages, system_instruction=""):
    """Text-only fallback via NVIDIA (Kimi, GLM, Nemotron), then Groq,
    then OpenRouter, when their free keys are present in Streamlit Secrets
    (NVIDIA_API_KEY / GROQ_API_KEY / OPENROUTER_API_KEY).
    Returns the reply text, or None when no fallback key is set / all fail.
    Keys live only in Streamlit Secrets — never in GitHub or the APK."""
    nvidia_key = get_secret("NVIDIA_API_KEY")
    providers = [
        ("https://integrate.api.nvidia.com/v1/chat/completions",
         nvidia_key,
         get_secret("NVIDIA_MODEL_1") or "moonshotai/kimi-k3.1-pro"),
        ("https://integrate.api.nvidia.com/v1/chat/completions",
         nvidia_key,
         get_secret("NVIDIA_MODEL_2") or "z-ai/glm-5.3-flash"),
        ("https://integrate.api.nvidia.com/v1/chat/completions",
         nvidia_key,
         get_secret("NVIDIA_MODEL_3") or "nvidia/nemotron-3-ultra-550b-a55b"),
        ("https://api.groq.com/openai/v1/chat/completions",
         get_secret("GROQ_API_KEY"),
         get_secret("GROQ_MODEL") or "llama-3.3-70b-versatile"),
        ("https://openrouter.ai/api/v1/chat/completions",
         get_secret("OPENROUTER_API_KEY"),
         get_secret("OPENROUTER_MODEL") or "openrouter/free"),
    ]
    chat_messages = []
    if system_instruction:
        chat_messages.append({"role": "system", "content": system_instruction})
    for m in history_messages:
        chat_messages.append({"role": m["role"], "content": m["content"]})
    for url, key, model in providers:
        if not key:
            continue
        try:
            resp = requests.post(
                url,
                headers={"Authorization": f"Bearer {key}",
                         "Content-Type": "application/json"},
                json={"model": model, "messages": chat_messages},
                timeout=60,
            )
            resp.raise_for_status()
            text = resp.json()["choices"][0]["message"]["content"].strip()
            if text:
                return text
        except Exception:
            continue
    # Last resort, no key needed: Pollinations Classic text API
    # (anonymous, rate-limited per IP). Only used when Gemini and any
    # keyed fallback have already failed.
    try:
        resp = requests.post(
            "https://text.pollinations.ai/openai",
            headers={"Content-Type": "application/json"},
            json={"model": "openai-fast", "messages": chat_messages[-6:]},
            timeout=60,
        )
        resp.raise_for_status()
        text = resp.json()["choices"][0]["message"]["content"].strip()
        if text:
            return text
    except Exception:
        pass
    return None



def _extract_html(text):
    """Pull a complete single-file HTML document out of a model reply."""
    if not text:
        return None
    fence = re.search(r"```(?:html)?\s*(.*?)\s*```", text, re.DOTALL | re.IGNORECASE)
    if fence:
        text = fence.group(1)
    start = text.lower().find("<!doctype html")
    if start < 0:
        start = text.lower().find("<html")
    if start < 0:
        return None
    html = text[start:].strip()
    end = html.lower().rfind("</html>")
    if end >= 0:
        html = html[:end + len("</html>")]
    if "<body" not in html.lower() or len(html) < 300:
        return None
    return html


def generate_webapp_html(prompt, existing_html=None):
    """Create a working single-file web app: Gemini first, NVIDIA/Groq/
    OpenRouter fallback (fallback_chat) if Gemini fails or returns junk."""
    instruction = (
        "You are an expert front-end developer. Build exactly what the user asks "
        "as ONE complete, self-contained HTML file. Rules: inline <style> and "
        "<script> only; NO external CDN, fonts, images, libraries or network calls; "
        "mobile-responsive, modern, polished design; every button/feature must "
        "actually work with real JavaScript (no placeholders, no TODO, no dead "
        "buttons); handle empty/invalid input gracefully; keep it focused and "
        "complete rather than huge. Output ONLY the HTML document starting with "
        "<!DOCTYPE html>. No explanation, no markdown fences."
    )
    if existing_html:
        request = ("Update this existing web app. Apply ONLY the user's correction, "
                   "keep everything else working, return the FULL updated HTML file.\n"
                   "Correction: " + prompt + "\n\nExisting HTML:\n" + existing_html)
    else:
        request = "Build this web app: " + prompt
    html = None
    if gemini_client:
        try:
            html = _extract_html(gemini_text(
                request, system_instruction=instruction,
                temperature=0.4, max_output_tokens=8192))
        except Exception:
            html = None
    if not html:
        html = _extract_html(fallback_chat(
            [{"role": "user", "content": request}], instruction))
    return html


def is_webapp_prompt(prompt):
    """True for 'create a website / calculator / todo app ...' requests."""
    text = " " + prompt.lower().strip() + " "
    nouns = ("website", "web app", "webapp", "web page", "webpage",
             "landing page", "calculator", "todo app", "to-do app",
             "todo list app", "timer app", "stopwatch app", "quiz app",
             "html app", "html page", "portfolio site", "game app")
    verbs = ("create", "make", "build", "generate", "develop", "code",
             "design", "pannu", "seiyu", "sey")
    if any(n in text for n in nouns) and any(v in text for v in verbs):
        return True
    # Menu prefixes / short forms: "Build website", "Create games ..."
    return bool(re.search(
        r"\b(build|create|make)\s+(a\s+)?(simple\s+)?(website|web\s*app|game)\b",
        text))

def last_webapp_html(messages):
    for m in reversed(messages):
        if m.get("html_code"):
            return m["html_code"]
    return None

def is_webapp_correction(prompt, messages):
    """Correction to a web app already in this chat, any mode.
    e.g. 'button color change pannu', 'add dark mode', 'sari pannu'."""
    if not last_webapp_html(messages):
        return False
    text = " " + prompt.lower().strip() + " "
    cues = ("change", "fix", "add", "remove", "update", "edit", "modify",
            "make it", "color", "colour", "button", "dark mode", "bigger",
            "smaller", "background", "font", "design", "layout", "correct",
            "maathu", "mathu", "sari pannu", "sari pan", "pannu", "podhu",
            "venum", "vendam", "illa", "work aagala", "not working", "error")
    return any(c in text for c in cues)

def detect_create_intent(prompt, has_photo=False):
    """Auto-create routing (2026-12-31): user just asks in chat, no menu.
    'poster create pannu' -> image, 'website venum' -> web,
    'resume ready pannu' -> word, 'excel la kodu' -> excel, etc.
    Returns web/pdf/word/excel/csv/ppt/text/image or None (normal chat).
    Questions ('what is a pdf', 'how to make a website') stay chat."""
    text = prompt.lower().strip()
    if not text:
        return None
    verbs = (r"create|make|generate|build|design|draw|write|prepare|give|send|"
             r"ready|pannu|pannunga|seiyu|sei|venum|thaa|thaanga|tharunga|"
             r"kodu|kodunga|edit|change|maathu|mathu|download")
    has_verb = bool(re.search(r"\b(" + verbs + r")\b", text))
    question = bool(re.match(
        r"(what|how|why|when|where|who|which|explain|meaning|define|"
        r"enna|epdi|eppadi|yen)\b", text))
    if question and not re.search(r"\b(pannu|venum|thaa|tharunga|kodu|make me|create for me)\b", text):
        return None
    short = len(text.split()) <= 4
    if not has_verb and not short:
        # Photo edit cues without a create verb: "background maathu" handled
        # by verbs above; plain chat about a photo stays chat.
        return None

    def has(*nouns):
        return bool(re.search(r"\b(" + "|".join(re.escape(n) for n in nouns) + r")\b", text))

    # Explicit file types first: "website oda pdf thaa" is a PDF.
    if has("pdf"):
        return "pdf"
    if has("excel", "xlsx", "spreadsheet"):
        return "excel"
    if has("csv"):
        return "csv"
    if has("powerpoint", "pptx", "ppt", "presentation", "slides", "slide"):
        return "ppt"
    if has("word", "docx", "document", "letter", "resume", "cv",
           "application letter", "cover letter"):
        return "word"
    if has("text file", "txt", "notepad"):
        return "text"
    if has("sheet") and has_verb:
        return "excel"
    # Web / app / game
    if has("website", "web app", "webapp", "web page", "webpage", "site",
           "landing page", "portfolio", "html", "calculator", "todo",
           "to-do", "timer", "stopwatch", "quiz", "game", "app"):
        return "web"
    # Image / design
    if has("image", "photo", "picture", "poster", "logo", "thumbnail",
           "wallpaper", "drawing", "painting", "banner", "sticker",
           "avatar", "icon", "pic"):
        return "image"
    # Uploaded photo + edit cue, no noun needed: "cap remove pannu"
    if has_photo and re.search(
            r"\b(edit|remove|change|add|background|cap|hair|dress|color|"
            r"colour|maathu|mathu|azhi|podhu)\b", text):
        return "image"
    return None


def onemin_edit_photo(uploaded_img, prompt):
    """1min.AI FLUX Kontext Pro true photo edit (keeps same face).
    Uploads the photo via Asset API, then IMAGE_EDITOR feature.
    Returns image bytes or None. Key: ONEMIN_API_KEY in Streamlit Secrets."""
    key = get_secret("ONEMIN_API_KEY")
    if not key or uploaded_img is None:
        return None
    mime_type = uploaded_img.type or "image/jpeg"
    up = requests.post(
        "https://api.1min.ai/api/assets",
        headers={"API-KEY": key},
        files={"asset": (uploaded_img.name, uploaded_img.getvalue(), mime_type)},
        timeout=120,
    )
    up.raise_for_status()
    up_data = up.json()
    image_path = ((up_data.get("asset") or {}).get("key")
                  or (up_data.get("fileContent") or {}).get("path"))
    if not image_path:
        return None
    edit_prompt = (
        f"{prompt}. Keep the exact same person, face, identity, beard, "
        "sunglasses and facial features from the photo. Photorealistic, "
        "no graphics, no cartoon."
    )
    resp = requests.post(
        "https://api.1min.ai/api/features",
        headers={"API-KEY": key, "Content-Type": "application/json"},
        json={
            "type": "IMAGE_EDITOR",
            "model": "black-forest-labs/flux-kontext-pro",
            "promptObject": {
                "imageUrl": image_path,
                "prompt": edit_prompt,
                "aspect_ratio": "match_input_image",
                "format": "jpeg",
            },
        },
        timeout=300,
    )
    resp.raise_for_status()
    record = resp.json().get("aiRecord") or {}
    url = record.get("temporaryUrl")
    if not url:
        results = ((record.get("aiRecordDetail") or {}).get("resultObject") or [])
        if results and str(results[0]).startswith("http"):
            url = results[0]
    if not url:
        return None
    img = requests.get(url, timeout=120)
    img.raise_for_status()
    return img.content if img.content else None


_SEARCH_HINTS = (
    "today", "latest", "news", "current", "now", "price", "rate", "weather",
    "score", "live", "recent", "2025", "2026", "2027", "search", "google",
    "innaiku", "innaikki", "ippo", "vilai", "seidhi", "seythi", "mazhai",
    "இன்று", "இப்போது", "செய்தி", "விலை", "வானிலை",
)


def needs_web_search(prompt):
    """Search only when the question needs fresh facts, so ordinary chats
    stay fast and do not burn the free quota on a second call."""
    lowered = prompt.lower()
    return any(hint in lowered for hint in _SEARCH_HINTS)


def web_search_context(prompt):
    """Free web search snippets via ddgs (no API key), given to Gemini as
    context with source links to cite. Returns '' if search fails."""
    try:
        from ddgs import DDGS
        results = None
        for backend in ("bing", "duckduckgo", "brave"):
            try:
                results = DDGS().text(prompt, max_results=5, backend=backend)
                if results:
                    break
            except Exception:
                continue
        lines = []
        for r in results or []:
            title = (r.get("title") or "").strip()
            body = (r.get("body") or "").strip()
            href = (r.get("href") or r.get("url") or "").strip()
            if title or body:
                link = f" ({href})" if href.startswith("http") else ""
                lines.append(f"- {title}: {body}{link}")
        if lines:
            return ("\n\nLatest web search results:\n" + "\n".join(lines) +
                    "\nAnswer using these results and cite source links naturally.")
    except Exception:
        pass
    return ""


_TAMIL_FONT_URL = ("https://github.com/google/fonts/raw/main/ofl/notosanstamil/"
                   "NotoSansTamil%5Bwdth%2Cwght%5D.ttf")


def make_pdf_bytes(title, body_lines):
    """PDF with a real Tamil font (Noto Sans Tamil, SIL OFL) so Tamil text
    renders properly instead of '?' marks. Falls back to Helvetica for
    English-only text if the font cannot be downloaded."""
    from fpdf import FPDF
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    font_family = "helvetica"
    try:
        import tempfile
        font_dir = os.path.join(tempfile.gettempdir(), "liba-fonts")
        os.makedirs(font_dir, exist_ok=True)
        font_path = os.path.join(font_dir, "NotoSansTamil.ttf")
        if not os.path.exists(font_path) or os.path.getsize(font_path) < 10000:
            resp = requests.get(_TAMIL_FONT_URL, timeout=30)
            resp.raise_for_status()
            with open(font_path, "wb") as fh:
                fh.write(resp.content)
        pdf.add_font("nototamil", "", font_path)
        try:
            pdf.set_text_shaping(True)
        except Exception:
            pass
        font_family = "nototamil"
    except Exception:
        font_family = "helvetica"

    def safe(text):
        if font_family == "helvetica":
            return text.encode("latin-1", "replace").decode("latin-1")
        return text

    pdf.set_font(font_family, size=16)
    pdf.multi_cell(0, 9, safe(title), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(4)
    pdf.set_font(font_family, size=12)
    for ln in body_lines:
        if ln.strip():
            pdf.multi_cell(0, 8, safe(ln), new_x="LMARGIN", new_y="NEXT")
        else:
            pdf.ln(4)
    return bytes(pdf.output())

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
        text-align:left; justify-content:flex-start; border-radius:14px;
        padding:0.65rem 0.9rem; font-size:1rem; min-height:48px; }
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
    /* Custom hamburger + drawer (2026-12-31): Streamlit's native sidebar
       control stays invisible on mobile even with CSS overrides, so the
       native sidebar is hidden and LIBA renders its own always-visible
       round menu button (top-left, like Muse) opening its own drawer. */
    header[data-testid="stHeader"], section[data-testid="stSidebar"],
    [data-testid="stSidebarCollapsedControl"], [data-testid="collapsedControl"],
    [data-testid="stExpandSidebarButton"] { display:none !important; }
    .st-key-liba_hamburger { position:fixed !important; top:12px !important;
        left:12px !important; width:44px !important; height:44px !important;
        z-index:1000005 !important; }
    .st-key-liba_hamburger .stButton > button {
        width:44px !important; min-width:44px !important; height:44px !important;
        min-height:44px !important; padding:0 !important; border-radius:999px !important;
        background:#30302e !important; color:#f0eee6 !important;
        border:1px solid rgba(255,255,255,0.22) !important;
        display:flex !important; align-items:center !important;
        justify-content:center !important; text-align:center !important;
        box-shadow:0 2px 12px rgba(0,0,0,0.45) !important; }
    .st-key-liba_hamburger span[data-testid="stIconMaterial"] {
        font-size:24px !important; width:24px !important; height:24px !important;
        margin:0 !important; color:#f0eee6 !important; }
    .st-key-liba_drawer { position:fixed !important; top:0 !important;
        left:0 !important; width:min(84vw,330px) !important;
        height:100dvh !important; z-index:1000006 !important;
        background:#262523 !important; padding:18px 14px 24px 14px !important;
        overflow-y:auto !important; box-sizing:border-box !important;
        border-right:1px solid rgba(255,255,255,0.10) !important;
        box-shadow:8px 0 32px rgba(0,0,0,0.55) !important; }
    .st-key-liba_drawer .stButton > button {
        background:transparent !important; border:none !important;
        color:var(--liba-text) !important; text-align:left !important;
        justify-content:flex-start !important; border-radius:14px !important;
        padding:0.65rem 0.9rem !important; font-size:1rem !important;
        min-height:48px !important; width:100% !important; }
    .st-key-liba_drawer .stButton > button:hover { background:#30302e !important; }
    .st-key-liba_drawer .stButton > button[kind="primary"] {
        background:#30302e !important; color:var(--liba-text) !important;
        font-weight:600 !important; }
    .st-key-liba_drawer span[data-testid="stIconMaterial"] {
        font-size:22px !important; width:22px !important; height:22px !important;
        vertical-align:-5px !important; margin-right:10px !important; }
    .st-key-liba_close { position:absolute !important; top:12px !important;
        right:12px !important; width:40px !important; z-index:2 !important; }
    .st-key-liba_close .stButton > button {
        width:40px !important; min-width:40px !important; height:40px !important;
        min-height:40px !important; padding:0 !important; border-radius:999px !important;
        background:#30302e !important; color:#f0eee6 !important;
        border:1px solid rgba(255,255,255,0.16) !important;
        display:flex !important; align-items:center !important;
        justify-content:center !important; text-align:center !important; }
    .st-key-liba_close span[data-testid="stIconMaterial"] {
        font-size:20px !important; width:20px !important; height:20px !important;
        margin:0 !important; }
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
    .liba-plus-row { display:flex; gap:10px; margin:2px 0 10px 0; }
    .liba-plus-card { flex:1; background:#171717; border-radius:28px; padding:16px 6px 12px 6px; text-align:center; color:#f0eee6; font-size:0.95rem; }
    .liba-plus-card .ic { font-size:1.5rem; display:block; margin-bottom:6px; }
    div[data-testid="stPopoverBody"] { background:#101010 !important; border-radius:28px !important; border:1px solid rgba(255,255,255,0.08) !important; min-width:min(92vw,430px) !important; }
    div[data-testid="stPopoverBody"] .stButton > button { background:transparent !important; border:none !important; border-radius:16px !important; min-height:52px !important; font-size:1rem !important; }
    div[data-testid="stPopoverBody"] .stButton > button:hover { background:#1d1d1d !important; }
    div[data-testid="stSegmentedControl"] { display:flex !important; justify-content:center !important; margin:0 auto 2px auto !important; }
    div[data-testid="stSegmentedControl"] > div { width:auto !important; background:#262523 !important; border-radius:999px !important; padding:3px !important; }
    [data-testid="stBottom"] [data-testid="stPopover"] { position:fixed !important; left:max(18px,calc(50vw - 392px)) !important; bottom:96px !important; z-index:1000002 !important; width:38px !important; }
    [data-testid="stBottom"] [data-testid="stPopover"] > button { width:38px !important; min-width:38px !important; height:38px !important; background:transparent !important; border:none !important; font-size:1.3rem !important; }
    [data-testid="stChatInput"] textarea { padding-left:3.2rem !important; }
    [data-testid="stBottom"] [data-testid="stPopover"] > button svg { display:none !important; }
    [data-testid="stBottom"] [data-testid="stPopover"] > button::before { content:"+"; font-size:1.5rem; line-height:1; color:#f0eee6; }
    /* + menu exactly like the screenshot: four clean rows only --
       Camera / Photos / Videos / Files. No upload boxes, no "Upload",
       no "200MB per file", no file-type text. Each uploader's label is
       the visible row; its dropzone is a transparent layer over the
       whole row, so tapping anywhere on the row opens the picker. */
    div[data-testid="stPopoverBody"] {
        background:#2b2b2b !important; padding:8px !important;
        border-radius:28px !important; border:none !important;
        width:min(74vw,300px) !important; min-width:min(74vw,300px) !important;
        max-width:min(84vw,320px) !important; }
    div[data-testid="stPopoverBody"] [data-testid="stVerticalBlock"] {
        gap:0 !important; }
    div[data-testid="stPopoverBody"] [data-testid="stElementContainer"] {
        margin:0 !important; padding:0 !important; }
    /* Camera row */
    div[data-testid="stPopoverBody"] .stButton { margin:0 !important; }
    div[data-testid="stPopoverBody"] .stButton > button {
        width:100% !important; height:56px !important; min-height:56px !important;
        background:transparent !important; border:none !important;
        border-radius:18px !important; box-shadow:none !important;
        text-align:left !important; justify-content:flex-start !important;
        padding:0 14px !important; color:#f0eee6 !important; }
    div[data-testid="stPopoverBody"] .stButton > button:hover,
    div[data-testid="stPopoverBody"] .stButton > button:focus {
        background:rgba(255,255,255,0.07) !important; color:#f0eee6 !important; }
    div[data-testid="stPopoverBody"] .stButton > button p {
        font-size:1.05rem !important; line-height:1 !important; margin:0 !important;
        display:flex !important; align-items:center !important; }
    /* Photos / Videos / Files rows */
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] {
        position:relative !important; height:56px !important;
        min-height:56px !important; margin:0 !important; padding:0 !important;
        border-radius:18px !important; overflow:hidden !important; }
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] > label {
        position:absolute !important; inset:0 !important; z-index:1 !important;
        display:flex !important; align-items:center !important;
        padding:0 14px !important; margin:0 !important;
        pointer-events:none !important; color:#f0eee6 !important; }
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] > label > div {
        display:flex !important; align-items:center !important; }
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] label p {
        font-size:1.05rem !important; line-height:1 !important; margin:0 !important;
        display:flex !important; align-items:center !important; color:#f0eee6 !important; }
    /* Transparent full-row tap layer: the dropzone itself opens the picker */
    div[data-testid="stPopoverBody"] [data-testid="stFileUploaderDropzone"],
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] section {
        position:absolute !important; inset:0 !important; z-index:2 !important;
        width:100% !important; height:56px !important; min-height:56px !important;
        margin:0 !important; padding:0 !important; cursor:pointer !important;
        background:transparent !important; border:none !important;
        border-radius:18px !important; overflow:hidden !important; }
    div[data-testid="stPopoverBody"] [data-testid="stFileUploaderDropzone"]:hover,
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] section:hover {
        background:rgba(255,255,255,0.07) !important; }
    /* Hide every bit of Streamlit's upload UI inside the row: the Upload
       button, "200MB per file • PNG, JPG..." instructions, drag text,
       and the selected-file list (the attach badge shows the file). */
    div[data-testid="stPopoverBody"] [data-testid="stFileUploaderDropzoneInstructions"],
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] section > div,
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] section button,
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] section small,
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] ul {
        display:none !important; }
    /* Icons fit like Muse: one outline icon per row, same size, aligned */
    section[data-testid="stSidebar"] span[data-testid="stIconMaterial"] {
        font-size:22px !important; width:22px !important; height:22px !important;
        vertical-align:-5px !important; margin-right:10px !important; }
    div[data-testid="stPopoverBody"] span[data-testid="stIconMaterial"] {
        font-size:24px !important; width:24px !important; height:24px !important;
        vertical-align:middle !important; margin-right:18px !important;
        color:#f0eee6 !important; }
    /* Left-align every row's icon+label (2026-12-31): Streamlit centres
       button content through an inner wrapper div, so text-align /
       justify-content on the button alone leaves Camera (a real button)
       centred while Photos/Videos/Files (uploader labels) sit left.
       Force the inner wrappers full-width and left-aligned too, in the
       + menu and in the sidebar drawer, so all rows line up. */
    div[data-testid="stPopoverBody"] .stButton > button,
    .st-key-liba_drawer .stButton > button {
        display:flex !important; align-items:center !important;
        justify-content:flex-start !important; text-align:left !important; }
    div[data-testid="stPopoverBody"] .stButton > button > div,
    .st-key-liba_drawer .stButton > button > div {
        display:flex !important; align-items:center !important;
        justify-content:flex-start !important; text-align:left !important;
        width:100% !important; margin:0 !important; }
    div[data-testid="stPopoverBody"] .stButton > button p,
    .st-key-liba_drawer .stButton > button p {
        display:flex !important; align-items:center !important;
        justify-content:flex-start !important; text-align:left !important;
        width:100% !important; margin:0 !important; }
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] > label,
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] > label > div,
    div[data-testid="stPopoverBody"] [data-testid="stFileUploader"] label p {
        justify-content:flex-start !important; text-align:left !important; }
    /* Recent topics in drawer: headline rows, recent first */
    .liba-recent-head { color:#9a958c; font-size:0.72rem; font-weight:700;
        letter-spacing:0.12em; margin:18px 10px 6px 10px; }
    .liba-recent-rule { border-top:1px solid rgba(255,255,255,0.10);
        margin:14px 4px 2px 4px; }
    .st-key-liba_recent .stButton > button {
        min-height:44px !important; padding:0.5rem 0.9rem !important;
        font-size:0.95rem !important; }
    .st-key-liba_recent .stButton > button p {
        display:block !important; white-space:nowrap !important;
        overflow:hidden !important; text-overflow:ellipsis !important; }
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
def chat_headline(chat):
    """Topic headline for sidebar history: stored title, else first
    user message, cleaned to one short line."""
    title = " ".join(str(chat.get("title") or "").split())
    if not title or title in ("New Conversation", "✅ Tasks"):
        for _m in chat.get("messages", []):
            if _m.get("role") == "user" and str(_m.get("content") or "").strip():
                title = " ".join(str(_m["content"]).split())
                break
    if not title:
        title = "New Conversation"
    return title[:42] + ("…" if len(title) > 42 else "")

def recent_chat_ids():
    """Chat ids with messages, most recently active first. Chats from
    before updated_at existed fall back to insertion order (newest last
    inserted = most recent)."""
    items = [(i, cid, c) for i, (cid, c) in enumerate(st.session_state.chats.items())
             if c.get("messages")]
    items.sort(key=lambda x: (x[2].get("updated_at") or 0, x[0]), reverse=True)
    return [cid for _, cid, _ in items]

def touch_current_chat(prompt=None):
    chat = st.session_state.chats[st.session_state.current_chat_id]
    chat["updated_at"] = time.time()
    if prompt and not chat.get("messages"):
        chat["title"] = " ".join(str(prompt).split())[:42]

if "chats" not in st.session_state:
    first_id = str(uuid.uuid4())[:8]
    st.session_state.chats = {first_id: {"title": "New Conversation", "messages": [],
                                         "updated_at": time.time()}}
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

# ================= CUSTOM HAMBURGER + DRAWER (clean, like screenshot) =================
# LIBA AI / Main chat / Library / Goals / Settings / Search / New chat
# Native Streamlit sidebar control is invisible on mobile, so LIBA uses its
# own fixed round menu button + fixed drawer (CSS: .st-key-liba_hamburger /
# .st-key-liba_drawer). Nav behaviour is unchanged: it only sets liba_view.
st.session_state.setdefault("liba_view", "main")
st.session_state.setdefault("liba_goals", [])
st.session_state.setdefault("liba_tasks", [])
st.session_state.setdefault("liba_menu_open", False)
with st.container(key="liba_hamburger"):
    if st.button(":material/menu:", key="liba_hamburger_btn", help="Menu"):
        st.session_state.liba_menu_open = not st.session_state.liba_menu_open
if st.session_state.liba_menu_open:
    with st.container(key="liba_drawer"):
        with st.container(key="liba_close"):
            if st.button(":material/close:", key="liba_close_btn", help="Close"):
                st.session_state.liba_menu_open = False
                st.rerun()
        st.markdown("<div class='liba-side-head'>LIBA AI<span class='liba-star'>✳</span></div>", unsafe_allow_html=True)
        _nav = [
            (":material/chat_bubble:  Main chat", "main"),
            (":material/photo_library:  Library", "library"),
            (":material/task_alt:  Goals", "goals"),
            (":material/settings:  Settings", "settings"),
            (":material/search:  Search", "search"),
        ]
        for _label, _view in _nav:
            if st.button(_label, use_container_width=True, key=f"nav_{_view}",
                         type="primary" if st.session_state.liba_view == _view else "secondary"):
                st.session_state.liba_view = _view
                st.session_state.liba_menu_open = False
                st.rerun()
        if st.button(":material/edit_square:  New chat", use_container_width=True, key="nav_new_chat"):
            new_id = str(uuid.uuid4())[:8]
            st.session_state.chats[new_id] = {"title": "New Conversation", "messages": [],
                                              "updated_at": time.time()}
            st.session_state.current_chat_id = new_id
            st.session_state.last_audio_id = None
            st.session_state.liba_view = "main"
            st.session_state.liba_menu_open = False
            st.rerun()
        # Recent topics: every topic chatted, headline only, recent
        # first. Tap a headline to open that topic again.
        _recent = recent_chat_ids()
        if _recent:
            st.markdown("<div class='liba-recent-rule'></div>"
                        "<div class='liba-recent-head'>RECENT</div>",
                        unsafe_allow_html=True)
            with st.container(key="liba_recent"):
                for _cid in _recent[:20]:
                    _headline = chat_headline(st.session_state.chats[_cid])
                    if st.button(_headline, use_container_width=True,
                                 key=f"recent_chat_{_cid}",
                                 type="primary" if _cid == st.session_state.current_chat_id else "secondary"):
                        st.session_state.current_chat_id = _cid
                        st.session_state.liba_view = "main"
                        st.session_state.liba_menu_open = False
                        st.rerun()

# ================= TOP MODEL / THINKING SELECTOR =================
# mode -> (instruction, temperature, max output tokens)
ROUTING_MODES = {
    "Auto": ("", 0.7, 2048),
    "Fast": ("Be concise, fast, and direct. Short answer first.", 0.3, 800),
    "Thinking": ("Think step-by-step carefully and provide deep, structured reasoning.", 0.6, 4096),
    "Vision": ("Excel in visual details and natural Tamil, Tanglish, and English responses.", 0.4, 2048),
}

st.markdown(
    "<div class='liba-topbar'><span class='name'>LIBA AI</span>"
    "<span class='liba-star'>✳</span></div>",
    unsafe_allow_html=True,
)
selected_mode = st.session_state.get("mode_select", "Auto")
mode_instruction, mode_temperature, mode_max_tokens = ROUTING_MODES[selected_mode]
# Active Chat Reference
current_chat = st.session_state.chats[st.session_state.current_chat_id]
messages = current_chat["messages"]

# ---- Sidebar pages: Library / Goals / Settings / Search ----
_view = st.session_state.get("liba_view", "main")
if _view == "library":
    st.markdown("## Library")
    _found = False
    for _chat in st.session_state.chats.values():
        for _i, _m in enumerate(_chat["messages"]):
            if _m.get("image_bytes"):
                _found = True
                st.image(_m["image_bytes"], use_container_width=True)
                st.download_button("⬇️ Download Image", data=_m["image_bytes"],
                                   file_name="liba-image.png", mime="image/png",
                                   key=f"lib_img_{id(_m)}")
            if _m.get("file_bytes"):
                _found = True
                st.download_button(f"⬇️ {_m.get('file_name', 'file')}", data=_m["file_bytes"],
                                   file_name=_m.get("file_name", "liba_ai_file"),
                                   mime=_m.get("file_mime", "application/octet-stream"),
                                   key=f"lib_file_{id(_m)}")
    if not _found:
        st.caption("No files yet. Create an image, website or document in Main chat.")
    st.stop()
elif _view == "goals":
    st.markdown("## Goals")
    _goal = st.text_input("New goal", placeholder="Type your goal...", label_visibility="collapsed", key="goal_input")
    if st.button("➕ Add goal", use_container_width=True) and _goal.strip():
        st.session_state.liba_goals.append(_goal.strip())
        st.rerun()
    for _i, _g in enumerate(st.session_state.liba_goals):
        _c1, _c2 = st.columns([5, 1])
        _c1.markdown(f"🎯 {_g}")
        if _c2.button("🗑️", key=f"goal_del_{_i}"):
            del st.session_state.liba_goals[_i]
            st.rerun()
    if not st.session_state.liba_goals:
        st.caption("No goals yet.")
    st.stop()
elif _view == "settings":
    st.markdown("## Settings")
    st.selectbox("Mode", list(ROUTING_MODES.keys()), key="mode_select")
    st.caption("Rahman · Free plan")
    if st.button("🗑️ Delete this chat", use_container_width=True, key="delete_chat"):
        del st.session_state.chats[st.session_state.current_chat_id]
        if not st.session_state.chats:
            _nid = str(uuid.uuid4())[:8]
            st.session_state.chats = {_nid: {"title": "New Conversation", "messages": [],
                                             "updated_at": time.time()}}
        _left = recent_chat_ids()
        st.session_state.current_chat_id = _left[0] if _left else list(st.session_state.chats.keys())[-1]
        st.session_state.last_audio_id = None
        st.session_state.liba_view = "main"
        st.rerun()
    st.stop()
elif _view == "search":
    st.markdown("## Search")
    _q = st.text_input("Search chats", placeholder="Search chats...", label_visibility="collapsed", key="chat_search")
    for _cid in recent_chat_ids():
        _title = chat_headline(st.session_state.chats[_cid])
        if _q and _q.lower() not in _title.lower():
            continue
        if st.button(f"💬  {_title}", key=f"search_chat_{_cid}", use_container_width=True):
            st.session_state.current_chat_id = _cid
            st.session_state.liba_view = "main"
            st.rerun()
    st.stop()

# ================= TASK MODE: REMINDERS / TODO =================
# Task = reminders & to-dos (user confirmed 2026-12-31): add a task with
# date/time, tick it done, delete it. Chat prompt also works, e.g.
# "nalaiku 9 mani meeting remind pannu". List lives in this session.
def _task_today():
    return datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=3))).date()

def parse_reminder_prompt(prompt):
    """Return task dict if prompt asks to set a reminder/task, else None."""
    low = " " + prompt.lower().strip() + " "
    cues = ["remind", "reminder", "todo", "to-do", "nyabagam", "ninaivu",
            "நினைவூட்டு", "task add", "add task", "task set", "set task"]
    if not any(c in low for c in cues):
        return None
    due = _task_today()
    if any(w in low for w in ["tomorrow", "nalaiku", "naalaiku", "nalai", "நாளை"]):
        due += datetime.timedelta(days=1)
    due_time = None
    m = re.search(r"(\d{1,2})(?::(\d{2}))?\s*(am|pm|mani|மணி)", low)
    if m:
        hour = int(m.group(1)); minute = int(m.group(2) or 0)
        if m.group(3) == "pm" and hour < 12:
            hour += 12
        if m.group(3) == "am" and hour == 12:
            hour = 0
        if 0 <= hour <= 23 and minute <= 59:
            due_time = f"{hour:02d}:{minute:02d}"
    text = prompt.strip()
    for w in ["remind me to", "remind me", "reminder set pannu", "remind pannu",
              "nyabagam paduthu", "task add pannu", "add task"]:
        text = re.sub(re.escape(w), "", text, flags=re.IGNORECASE)
    text = text.strip(" :-") or prompt.strip()
    return {"id": str(uuid.uuid4())[:8], "text": text,
            "date": due.isoformat(), "time": due_time or "", "done": False}

def render_task_panel():
    st.markdown("## ✅ Tasks / Reminders")
    st.caption("Task add pannunga, mudinjadhum tick pannunga.")
    with st.form("liba_task_form", clear_on_submit=True):
        _text = st.text_input("Task", placeholder="Enna task / reminder?",
                              label_visibility="collapsed")
        _c1, _c2 = st.columns(2)
        _date = _c1.date_input("📅 Date", value=_task_today())
        _time = _c2.time_input("🕘 Time", value=datetime.time(9, 0))
        if st.form_submit_button("➕ Add task", use_container_width=True) and _text.strip():
            st.session_state.liba_tasks.append({
                "id": str(uuid.uuid4())[:8], "text": _text.strip(),
                "date": _date.isoformat(), "time": _time.strftime("%H:%M"),
                "done": False})
            st.rerun()
    tasks = sorted(st.session_state.liba_tasks,
                   key=lambda t: (t["done"], t["date"], t["time"] or "99:99"))
    if not tasks:
        st.caption("No tasks yet. Mela task add pannunga, illa chat-la "
                   "'nalaiku 9 mani meeting remind pannu' nu sollunga.")
    for t in tasks:
        _c1, _c2 = st.columns([6, 1])
        _label = f"{t['text']}  ·  📅 {t['date']}" + (f"  🕘 {t['time']}" if t["time"] else "")
        if t["done"]:
            _label = f"~~{_label}~~"
        elif t["date"] < _task_today().isoformat():
            _label += "  ⚠️ overdue"
        elif t["date"] == _task_today().isoformat():
            _label += "  🔔 today"
        _done = _c1.checkbox(_label, value=t["done"], key=f"task_tick_{t['id']}")
        if _done != t["done"]:
            t["done"] = _done
            st.rerun()
        if _c2.button("🗑️", key=f"task_del_{t['id']}", help="Delete"):
            st.session_state.liba_tasks = [
                x for x in st.session_state.liba_tasks if x["id"] != t["id"]]
            st.rerun()
    if any(t["done"] for t in tasks):
        if st.button("🧹 Clear completed", use_container_width=True, key="task_clear_done"):
            st.session_state.liba_tasks = [
                x for x in st.session_state.liba_tasks if not x["done"]]
            st.rerun()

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
    if st.session_state.get("liba_chat_task", "Chat") == "Task":
        render_task_panel()
    suggestions = [
        "💡 Explain simply\nTamil / English",
        "🌐 Kuwait news today\nLive web search",
        "🎨 Create an image\nSea view or art",
        "📄 Write a letter\nJob or email",
    ]
    chip_cols = st.columns(4) if st.session_state.get("liba_chat_task", "Chat") != "Task" else []
    for i, s in enumerate(suggestions if chip_cols else []):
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

        if msg.get("html_code"):
            with st.expander("🌐 Web App Preview", expanded=True):
                st.components.v1.html(msg["html_code"], height=500, scrolling=True)
            with st.expander("💻 View Code"):
                st.code(msg["html_code"], language="html")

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

            # Regenerate the last reply, ChatGPT-style
            if idx == len(messages) - 1 and idx > 0 and messages[idx - 1]["role"] == "user":
                if st.button("🔄 Regenerate", key=f"regen_{idx}"):
                    last_question = messages[idx - 1]["content"]
                    del messages[idx - 1:]
                    st.session_state.pending_prompt = last_question
                    st.rerun()

# ================= BOTTOM + MENU & FULL-WIDTH CHAT INPUT =================
bottom_container = st.bottom if hasattr(st, "bottom") else st.container()
with bottom_container:
    # Chat / Task selector: starting screen only. Once chatting begins,
    # hide the pills (user feedback 2026-12-31: not user-friendly mid-chat)
    # and keep the mode chosen at the start.
    if len(messages) == 0:
        _sel = st.segmented_control("Mode", ["Chat", "Task"], default="Chat",
                                    label_visibility="collapsed", key="liba_chat_task")
        st.session_state.liba_task_mode = _sel or "Chat"
    else:
        st.session_state.setdefault("liba_task_mode", "Chat")
    create_img_mode = False
    use_web_search = True
    canva_mode = False
    free_api_preset = "None"
    # + menu: exactly four clean rows -- Camera / Photos / Videos / Files,
    # like user's screenshot. No upload text anywhere: CSS above turns
    # each uploader into a plain row (label = row text, transparent
    # dropzone over the whole row), so tapping the row itself opens the
    # phone picker directly. IMPORTANT (2026-12-31 fix): do NOT put a
    # button first and the picker after it inside the popover -- tapping
    # the button reruns the app, Streamlit closes the popover, and the
    # picker never shows ("choose panna ethuvume aagala"). Camera renders
    # outside the popover (below) so it stays visible.
    uploaded_img = None
    uploaded_doc = None
    uploaded_video = None
    with st.popover("＋"):
        if st.button(":material/photo_camera: Camera", key="plus_menu_camera",
                     use_container_width=True):
            st.session_state.plus_camera_open = True
        uploaded_img = st.file_uploader(
            ":material/image: Photos", type=["png", "jpg", "jpeg", "webp"],
            key="plus_img")
        uploaded_video = st.file_uploader(
            ":material/play_circle: Videos", type=["mp4", "mov", "webm", "mkv"],
            key="plus_video")
        uploaded_doc = st.file_uploader(
            ":material/attach_file: Files", type=["pdf", "xlsx", "docx", "txt", "csv"],
            key="plus_doc")
    if st.session_state.get("plus_camera_open"):
        _cam = st.camera_input("📷 Camera", key="plus_camera")
        if _cam is not None:
            uploaded_img = _cam
        if st.button("✕ Close camera", key="plus_camera_close"):
            st.session_state.plus_camera_open = False
            st.rerun()
    badges = []
    if uploaded_img is not None:
        badges.append(f"<span class='attach-badge'>🖼️ {uploaded_img.name}</span>")
    if uploaded_video is not None:
        badges.append(f"<span class='attach-badge'>🎬 {uploaded_video.name}</span>")
    if uploaded_doc is not None:
        badges.append(f"<span class='attach-badge'>📄 {uploaded_doc.name}</span>")
    if badges:
        st.markdown("".join(badges), unsafe_allow_html=True)

    # Mic inside the message box (right side), like the screenshot.
    _chat = st.chat_input("Ask LIBA AI..." if st.session_state.get("liba_task_mode","Chat")=="Chat" else "Give LIBA a task...",
                          accept_audio=True)
    text_prompt = getattr(_chat, "text", _chat) if _chat else None
    audio_value = getattr(_chat, "audio", None) if _chat else None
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

_reminder = parse_reminder_prompt(prompt) if prompt else None
if prompt and _reminder:
    st.session_state.liba_tasks.append(_reminder)
    touch_current_chat(prompt)
    messages.append({"role": "user", "content": prompt})
    _when = _reminder["date"] + (f" {_reminder['time']}" if _reminder["time"] else "")
    messages.append({"role": "assistant", "content":
        f"✅ Task add panniten da: **{_reminder['text']}** · 📅 {_when}\n\n"
        "New chat open panni Task select panna list theriyum, mudinjadhum tick pannunga."})
    st.rerun()
elif prompt:
    if not gemini_client:
        st.error("⚠️ GEMINI_API_KEY is missing in Streamlit Secrets.")
        st.stop()

    touch_current_chat(prompt)

    messages.append({"role": "user", "content": prompt})
    with st.chat_message("user", avatar="🧑‍💻"):
        st.markdown(prompt)

    # Auto-create from chat prompt, no menu needed (2026-12-31):
    # image / web / pdf / word / excel / csv / ppt / text, EN + Tanglish.
    intent = detect_create_intent(prompt, has_photo=uploaded_img is not None)
    is_image_request = create_img_mode or intent == "image"
    is_doc_request = intent in ("pdf", "word")
    is_excel_request = intent == "excel"
    is_file_request = intent in ("csv", "ppt", "text")

    existing_html = last_webapp_html(messages[:-1])
    _correction = is_webapp_correction(prompt, messages[:-1])
    is_webapp_request = uploaded_img is None and (
        intent == "web" or (_correction and intent is None))

    with st.chat_message("assistant", avatar="⚛️"):
        if is_webapp_request:
            with st.spinner("🌐 Creating your web app... konjam wait pannunga"):
                try:
                    html_code = generate_webapp_html(prompt, existing_html if _correction and intent != "web" else None)
                    if not html_code:
                        raise RuntimeError("no html")
                    reply_text = ("🌐 Your web app is ready! Preview keela paarunga, "
                                  "code-um irukku. **Download index.html** tap panni save panni, "
                                  "browser-la open panna app work aagum. "
                                  "Change venumna sollunga, maathi tharen.")
                    messages.append({
                        "role": "assistant", "content": reply_text,
                        "html_code": html_code,
                        "file_bytes": html_code.encode("utf-8"),
                        "file_name": "index.html", "file_mime": "text/html",
                    })
                    st.rerun()
                except Exception as e:
                    err_msg = friendly_error(e)
                    st.error(err_msg)
                    messages.append({"role": "assistant", "content": err_msg})
        elif is_doc_request:
            want_pdf = intent == "pdf"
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
                        file_bytes = make_pdf_bytes(title, body_lines)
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
                    err_msg = friendly_error(e)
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
                    err_msg = friendly_error(e)
                    st.error(err_msg)
                    messages.append({"role": "assistant", "content": err_msg})
        elif is_file_request:
            _labels = {"csv": "📊 Creating your CSV file...",
                       "ppt": "📽️ Creating your presentation...",
                       "text": "📄 Creating your text file..."}
            with st.spinner(_labels[intent]):
                try:
                    if intent == "csv":
                        csv_text = gemini_text(
                            "Create spreadsheet data for this request: " + prompt +
                            "\nOutput ONLY CSV data (header row first, then data rows). "
                            "No explanation, no code fences.")
                        csv_text = csv_text.strip().strip("`")
                        if csv_text.lower().startswith("csv"):
                            csv_text = csv_text[3:].strip()
                        file_bytes = csv_text.encode("utf-8")
                        file_name, file_mime = "liba_ai_data.csv", "text/csv"
                        reply_text = "Your CSV file is ready. Tap Download to save it."
                    elif intent == "text":
                        content = gemini_text(
                            "Write the full text content for this request: " + prompt +
                            "\nPlain text only, no markdown symbols, no code fences.")
                        file_bytes = content.encode("utf-8")
                        file_name, file_mime = "liba_ai_text.txt", "text/plain"
                        reply_text = "Your text file is ready. Tap Download to save it."
                    else:  # ppt
                        from pptx import Presentation
                        from pptx.util import Inches, Pt
                        content = gemini_text(
                            "Create a presentation for this request: " + prompt +
                            "\nFormat exactly: first line = presentation title. Then for "
                            "each slide (5-8 slides): a line '---', slide heading line, "
                            "then 3-5 bullet lines starting with '- '. Plain text only.")
                        lines = [ln.rstrip() for ln in content.splitlines()]
                        pres_title = lines[0].strip() if lines else "LIBA AI Presentation"
                        slides, current = [], None
                        for ln in lines[1:]:
                            if ln.strip() == "---":
                                current = {"head": "", "bullets": []}
                                slides.append(current)
                            elif current is not None and ln.strip():
                                if not current["head"]:
                                    current["head"] = ln.strip().lstrip("# ").strip()
                                else:
                                    current["bullets"].append(ln.strip().lstrip("-• ").strip())
                        prs = Presentation()
                        blank = prs.slide_layouts[6]
                        def _add_slide(head, bullets, big=False):
                            slide = prs.slides.add_slide(blank)
                            box = slide.shapes.add_textbox(
                                Inches(0.6), Inches(0.5), Inches(8.8), Inches(1.2))
                            tf = box.text_frame
                            tf.word_wrap = True
                            p = tf.paragraphs[0]
                            p.text = head
                            p.font.size = Pt(36 if big else 28)
                            p.font.bold = True
                            if bullets:
                                box2 = slide.shapes.add_textbox(
                                    Inches(0.8), Inches(1.9), Inches(8.4), Inches(4.8))
                                tf2 = box2.text_frame
                                tf2.word_wrap = True
                                for i, b in enumerate(bullets):
                                    para = tf2.paragraphs[0] if i == 0 else tf2.add_paragraph()
                                    para.text = "•  " + b
                                    para.font.size = Pt(20)
                                    para.space_after = Pt(10)
                        _add_slide(pres_title, [], big=True)
                        for s in slides:
                            if s["head"]:
                                _add_slide(s["head"], s["bullets"])
                        buf = io.BytesIO()
                        prs.save(buf)
                        file_bytes = buf.getvalue()
                        file_name = "liba_ai_presentation.pptx"
                        file_mime = ("application/vnd.openxmlformats-officedocument."
                                     "presentationml.presentation")
                        reply_text = "Your presentation is ready. Tap Download to save it."
                    st.markdown(reply_text)
                    st.download_button(
                        f"⬇️ Download {file_name}",
                        data=file_bytes, file_name=file_name, mime=file_mime,
                        key="dl_file_new",
                    )
                    messages.append({
                        "role": "assistant", "content": reply_text,
                        "file_bytes": file_bytes, "file_name": file_name,
                        "file_mime": file_mime,
                    })
                except Exception as e:
                    err_msg = friendly_error(e)
                    st.error(err_msg)
                    messages.append({"role": "assistant", "content": err_msg})
        elif is_image_request:
            with st.spinner("🎨 Creating your image..."):
                try:
                    pollinations_key = get_secret("POLLINATIONS_API_KEY")
                    if uploaded_img is not None:
                        try:
                            gen_bytes = onemin_edit_photo(uploaded_img, prompt)
                        except Exception:
                            gen_bytes = None
                        if gen_bytes:
                            reply_text = f"✨ Edited your photo: *{prompt}*"
                            st.markdown(reply_text)
                            st.image(gen_bytes, use_container_width=True)
                            messages.append({"role": "assistant", "content": reply_text, "image_bytes": gen_bytes})
                            st.rerun()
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
                    # NVIDIA FLUX.1-dev first (same NVIDIA_API_KEY), Pollinations backup
                    nvidia_key = get_secret("NVIDIA_API_KEY")
                    if nvidia_key:
                        try:
                            resp = requests.post(
                                "https://ai.api.nvidia.com/v1/genai/black-forest-labs/flux.1-dev",
                                headers={"Authorization": f"Bearer {nvidia_key}",
                                         "Accept": "application/json",
                                         "Content-Type": "application/json"},
                                json={"prompt": final_img_prompt[:1000],
                                      "width": 1024, "height": 1024,
                                      "cfg_scale": 3.5, "steps": 20},
                                timeout=120,
                            )
                            resp.raise_for_status()
                            gen_bytes = base64.b64decode(
                                resp.json()["artifacts"][0]["base64"])
                        except Exception as e:
                            last_err = e
                            gen_bytes = None
                    for attempt in range(3 if not gen_bytes else 0):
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
                    err_msg = friendly_error(e)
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

            # Weather questions get live Open-Meteo data automatically
            lowered_prompt = prompt.lower()
            is_weather = any(w in lowered_prompt for w in
                             ("weather", "mazhai", "vanilai", "வானிலை", "மழை"))
            if is_weather and "Live Weather" not in api_context:
                api_context += fetch_free_api_context("Live Weather (Kuwait - Open-Meteo)")

            # Free web search (ddgs) only when fresh facts are needed.
            # Weather already has live data above, so skip search for it.
            search_context = ""
            if (use_web_search and not is_weather and uploaded_doc is None
                    and uploaded_img is None and not urls_found
                    and needs_web_search(prompt)):
                st.caption("🌐 Searching live web...")
                with st.spinner("🌐 Searching live web..."):
                    search_context = web_search_context(prompt)

            canva_instruction = "\nFormat the response as structured Canva presentation/poster slide blocks (Slide Title, Headline, Visual Suggestion, Body Copy) ready to copy into Canva." if canva_mode else ""

            system_prompt = (
                "You are LIBA AI (Next-Gen AI), a smart, versatile multimodal AI assistant. "
                "Respond naturally in the user's language (Tamil, Tanglish, or English). "
                "Never output raw HTML code in chat. Web apps are handled separately with preview and download. "
                + mode_instruction
                + canva_instruction
                + file_context
                + url_context
                + api_context
                + search_context
            )

            reply = None
            try:
                if True:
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
                        with st.spinner("⚡ LIBA AI is thinking..."):
                            reply = gemini_text(
                                [
                                    types.Part.from_bytes(data=uploaded_img.getvalue(), mime_type=mime_type),
                                    prompt,
                                ],
                                system_instruction=system_prompt,
                                temperature=mode_temperature,
                                max_output_tokens=mode_max_tokens,
                            )
                        st.markdown(reply)
                    elif uploaded_video is not None:
                        mime_type = uploaded_video.type or "video/mp4"
                        with st.spinner("⚡ LIBA AI is watching..."):
                            reply = gemini_text(
                                [
                                    types.Part.from_bytes(data=uploaded_video.getvalue(), mime_type=mime_type),
                                    prompt,
                                ],
                                system_instruction=system_prompt,
                                temperature=mode_temperature,
                                max_output_tokens=mode_max_tokens,
                            )
                        st.markdown(reply)
                    else:
                        history = [
                            types.Content(
                                role="model" if m["role"] == "assistant" else "user",
                                parts=[types.Part.from_text(text=m["content"])],
                            )
                            for m in messages
                        ]
                        # Stream the reply word by word, ChatGPT-style
                        placeholder = st.empty()
                        reply = ""
                        try:
                            for chunk in gemini_stream(
                                history,
                                system_instruction=system_prompt,
                                temperature=mode_temperature,
                                max_output_tokens=mode_max_tokens,
                            ):
                                reply += chunk
                                placeholder.markdown(reply + " ▌")
                        except Exception:
                            if not reply:
                                raise
                            reply += ("\n\n⚠️ Reply naduvula stop aayiduchu. "
                                      "Regenerate press pannunga.")
                        if not reply.strip():
                            raise RuntimeError("Empty reply from model")
                        placeholder.markdown(reply)
            except Exception as e:
                # Gemini failed: try Groq / OpenRouter free fallback (text only)
                reply = fallback_chat(messages, system_prompt) if uploaded_img is None and uploaded_video is None else None
                if not reply:
                    reply = friendly_error(e)
                st.markdown(reply)

            _html = _extract_html(reply) if reply and ("<!doctype html" in reply.lower() or "```html" in reply.lower()) else None
            if _html:
                messages.append({"role": "assistant",
                                 "content": "🌐 Your web app is ready! Preview paarunga, **Download index.html** tap pannunga.",
                                 "html_code": _html, "file_bytes": _html.encode("utf-8"),
                                 "file_name": "index.html", "file_mime": "text/html"})
            else:
                messages.append({"role": "assistant", "content": reply})
            st.rerun()
