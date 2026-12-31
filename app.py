import os
import io
import csv
import re
import time
import random
import base64
import uuid
import hashlib
import hmac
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
from PIL import Image

# LIBA AI logo (icon only, cropped from the owner's artwork; the
# "Artificial Intelligence" text was removed and "LIBA AI" is shown
# below the logo in the UI). Embedded so it ships in this one file.
LIBA_LOGO_B64 = (
    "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"
)
LIBA_LOGO_BYTES = base64.b64decode(LIBA_LOGO_B64)
LIBA_LOGO_URI = "data:image/jpeg;base64," + LIBA_LOGO_B64

# Page Configuration
st.set_page_config(
    page_title="LIBA AI | Next-Gen AI",
    page_icon=Image.open(io.BytesIO(LIBA_LOGO_BYTES)),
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
    .liba-logo-hero { display:block; width:118px; height:118px; margin:0 auto;
        border-radius:30px; object-fit:cover; box-shadow:0 8px 28px rgba(0,0,0,0.45); }
    .liba-logo-name { font-family:Georgia,'Times New Roman',serif; font-size:1.9rem;
        letter-spacing:4px; color:var(--liba-text); margin-top:0.7rem; }
    .liba-logo-top { width:30px; height:30px; border-radius:9px; object-fit:cover; }
    .liba-logo-side { width:38px; height:38px; border-radius:11px; object-fit:cover;
        vertical-align:middle; margin-right:0.55rem; }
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


# ================= CONNECTORS (Google OAuth, read-only) =================
# Real OAuth 2.0 authorization-code flow, no fake "connected" state.
# Works only when the owner has created a Google Cloud OAuth client
# (Web application) and put these in Streamlit Secrets (never GitHub):
#   GOOGLE_OAUTH_CLIENT_ID, GOOGLE_OAUTH_CLIENT_SECRET,
#   GOOGLE_OAUTH_REDIRECT_URI  (exact live app URL, ends with /)
# Tokens live in this browser session only; nothing is saved to disk,
# so reopening/refreshing the app means connecting again. LIBA never
# sees the Google password: login happens on Google's own page.
# Read-only scopes only: LIBA cannot send mail or change/delete data.
GOOGLE_CONNECTORS = {
    "gmail": ("Gmail", "Read your recent emails and summarise them in chat",
              "https://www.googleapis.com/auth/gmail.readonly"),
    "calendar": ("Google Calendar", "See your upcoming events and schedule",
                 "https://www.googleapis.com/auth/calendar.readonly"),
    "drive": ("Google Drive", "See your recent Drive files",
              "https://www.googleapis.com/auth/drive.readonly"),
    "docs": ("Google Docs", "See your recent documents (via Drive read)",
             "https://www.googleapis.com/auth/drive.readonly"),
    "sheets": ("Google Sheets", "See your recent spreadsheets (via Drive read)",
               "https://www.googleapis.com/auth/drive.readonly"),
    "contacts": ("Google Contacts", "Look up your saved contacts",
                 "https://www.googleapis.com/auth/contacts.readonly"),
    "tasks": ("Google Tasks", "See your Google task lists",
              "https://www.googleapis.com/auth/tasks.readonly"),
}
# Shown honestly as unavailable: each needs its own developer app and
# that company's approval, which LIBA does not have yet.
OTHER_CONNECTORS = [
    ("Instagram", "Needs a Meta developer app and Instagram approval"),
    ("Outlook Mail", "Needs a Microsoft developer app registration"),
    ("Meta AI", "No public connector API for personal accounts"),
]

def _oauth_config():
    # Strip any spaces/newlines a phone paste may have inserted, accept
    # the shorter secret names too, and default the redirect URI to the
    # live app URL so only Client ID + Secret must be added in Secrets.
    def clean(*names):
        for name in names:
            value = "".join(str(get_secret(name) or "").split())
            if value:
                return value
        return ""
    return (clean("GOOGLE_OAUTH_CLIENT_ID", "GOOGLE_CLIENT_ID"),
            clean("GOOGLE_OAUTH_CLIENT_SECRET", "GOOGLE_CLIENT_SECRET"),
            clean("GOOGLE_OAUTH_REDIRECT_URI", "GOOGLE_REDIRECT_URI")
            or "https://liba-ai-lpzrwrhtv7w6xppfmqxappt.streamlit.app/")

def oauth_configured():
    return all(_oauth_config())

def _signed_state(connector):
    _cid, secret, _uri = _oauth_config()
    payload = f"{connector}:{int(time.time())}:{uuid.uuid4().hex[:12]}"
    sig = hmac.new(secret.encode(), payload.encode(), hashlib.sha256).hexdigest()[:32]
    return payload + "." + sig

def _verify_state(state):
    try:
        payload, sig = state.rsplit(".", 1)
        connector, ts, _nonce = payload.split(":", 2)
        _cid, secret, _uri = _oauth_config()
        expect = hmac.new(secret.encode(), payload.encode(), hashlib.sha256).hexdigest()[:32]
        if not hmac.compare_digest(sig, expect):
            return None
        if connector not in GOOGLE_CONNECTORS or time.time() - int(ts) > 900:
            return None
        return connector
    except Exception:
        return None

def google_auth_url(connector):
    client_id, _secret, redirect_uri = _oauth_config()
    scope = "openid email " + GOOGLE_CONNECTORS[connector][2]
    params = {
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": scope,
        "access_type": "offline",
        "prompt": "consent",
        "include_granted_scopes": "true",
        "state": _signed_state(connector),
    }
    return "https://accounts.google.com/o/oauth2/v2/auth?" + urllib.parse.urlencode(params)

def _store_google_token(data):
    old = st.session_state.get("google_token") or {}
    scopes = set((data.get("scope") or "").split()) | set(old.get("scopes") or [])
    st.session_state.google_token = {
        "access_token": data.get("access_token", ""),
        "refresh_token": data.get("refresh_token") or old.get("refresh_token", ""),
        "expires_at": time.time() + int(data.get("expires_in") or 3600) - 60,
        "scopes": sorted(scopes),
        "email": old.get("email", ""),
    }

def handle_oauth_callback():
    """Runs once when Google redirects back with ?code=...&state=..."""
    try:
        qp = st.query_params
        code, state, error = qp.get("code"), qp.get("state"), qp.get("error")
    except Exception:
        return
    if error:
        st.session_state.connector_msg = f"Google connect cancel aayiduchu ({error})."
        st.session_state.liba_view = "settings"
        st.query_params.clear()
        return
    if not code or not state:
        return
    if st.session_state.get("_oauth_code_done") == code:
        st.query_params.clear()
        return
    st.session_state._oauth_code_done = code
    connector = _verify_state(state)
    client_id, client_secret, redirect_uri = _oauth_config()
    if not connector or not oauth_configured():
        st.session_state.connector_msg = "Connect link expire aayiduchu. Settings-la irundhu again Connect pannunga."
    else:
        try:
            resp = requests.post("https://oauth2.googleapis.com/token", data={
                "code": code, "client_id": client_id,
                "client_secret": client_secret, "redirect_uri": redirect_uri,
                "grant_type": "authorization_code",
            }, timeout=20)
            resp.raise_for_status()
            _store_google_token(resp.json())
            try:
                info = requests.get(
                    "https://openidconnect.googleapis.com/v1/userinfo",
                    headers={"Authorization": "Bearer " + st.session_state.google_token["access_token"]},
                    timeout=15).json()
                st.session_state.google_token["email"] = info.get("email", "")
            except Exception:
                pass
            st.session_state.connector_msg = (
                f"✅ {GOOGLE_CONNECTORS[connector][0]} connected"
                + (f" ({st.session_state.google_token['email']})"
                   if st.session_state.google_token.get("email") else "")
                + ". Ipo chat-la kekkalam.")
            st.session_state.connector_preview = connector
        except Exception as e:
            st.session_state.connector_msg = f"Connect fail aayiduchu: {e}"
    st.session_state.liba_view = "settings"
    st.query_params.clear()

def connector_connected(connector):
    token = st.session_state.get("google_token") or {}
    return GOOGLE_CONNECTORS[connector][2] in (token.get("scopes") or [])

def _google_access_token():
    token = st.session_state.get("google_token") or {}
    if not token.get("access_token"):
        return ""
    if time.time() < token.get("expires_at", 0):
        return token["access_token"]
    if not token.get("refresh_token"):
        return ""
    client_id, client_secret, _uri = _oauth_config()
    try:
        resp = requests.post("https://oauth2.googleapis.com/token", data={
            "refresh_token": token["refresh_token"], "client_id": client_id,
            "client_secret": client_secret, "grant_type": "refresh_token",
        }, timeout=20)
        resp.raise_for_status()
        _store_google_token(resp.json())
        return st.session_state.google_token["access_token"]
    except Exception:
        return ""

def _google_get(url, params=None):
    access = _google_access_token()
    if not access:
        raise RuntimeError("Google connection expire aayiduchu. Settings-la again Connect pannunga.")
    resp = requests.get(url, params=params or {},
                        headers={"Authorization": "Bearer " + access}, timeout=20)
    resp.raise_for_status()
    return resp.json()

def connector_preview_lines(connector):
    """Real data from Google, read-only. Returns list of plain lines."""
    if connector == "gmail":
        data = _google_get("https://gmail.googleapis.com/gmail/v1/users/me/messages",
                           {"maxResults": 5})
        lines = []
        for item in data.get("messages", []):
            msg = _google_get(
                f"https://gmail.googleapis.com/gmail/v1/users/me/messages/{item['id']}",
                {"format": "metadata"})
            headers = {h["name"]: h["value"]
                       for h in msg.get("payload", {}).get("headers", [])}
            lines.append(f"{headers.get('Date', '')} | {headers.get('From', '')} | "
                         f"{headers.get('Subject', '(no subject)')}")
        return lines or ["Inbox-la email illa."]
    if connector == "calendar":
        now = datetime.datetime.now(datetime.timezone.utc).isoformat()
        data = _google_get(
            "https://www.googleapis.com/calendar/v3/calendars/primary/events",
            {"timeMin": now, "maxResults": 5, "singleEvents": "true",
             "orderBy": "startTime"})
        lines = []
        for ev in data.get("items", []):
            start = ev.get("start", {})
            lines.append(f"{start.get('dateTime') or start.get('date', '')} | "
                         f"{ev.get('summary', '(no title)')}")
        return lines or ["Upcoming events illa."]
    if connector in ("drive", "docs", "sheets"):
        mime = {"docs": "application/vnd.google-apps.document",
                "sheets": "application/vnd.google-apps.spreadsheet"}.get(connector)
        params = {"pageSize": 5, "orderBy": "modifiedTime desc",
                  "fields": "files(name,mimeType,modifiedTime,webViewLink)",
                  "q": "trashed=false" + (f" and mimeType='{mime}'" if mime else "")}
        data = _google_get("https://www.googleapis.com/drive/v3/files", params)
        lines = [f"{f.get('modifiedTime', '')[:10]} | {f.get('name', '')}"
                 for f in data.get("files", [])]
        return lines or ["Files illa."]
    if connector == "contacts":
        data = _google_get(
            "https://people.googleapis.com/v1/people/me/connections",
            {"personFields": "names,emailAddresses", "pageSize": 5})
        lines = []
        for person in data.get("connections", []):
            names = person.get("names") or [{}]
            emails = person.get("emailAddresses") or [{}]
            lines.append(f"{names[0].get('displayName', '')} | {emails[0].get('value', '')}")
        return lines or ["Contacts illa."]
    if connector == "tasks":
        data = _google_get("https://tasks.googleapis.com/tasks/v1/users/@me/lists")
        lines = []
        for tasklist in (data.get("items") or [])[:3]:
            items = _google_get(
                f"https://tasks.googleapis.com/tasks/v1/lists/{tasklist['id']}/tasks",
                {"maxResults": 5})
            for task in items.get("items", []):
                lines.append(f"{tasklist.get('title', '')}: {task.get('title', '')}"
                             + (f" (due {task['due'][:10]})" if task.get("due") else ""))
        return lines or ["Google Tasks illa."]
    return []

_CONNECTOR_CUES = {
    "gmail": ("my email", "my mail", "inbox", "gmail", "en email", "en mail",
              "recent email", "recent mail", "mail check", "email check",
              "mail vandhuruka", "email vandhuruka"),
    "calendar": ("my calendar", "google calendar", "en calendar",
                 "my schedule", "upcoming event", "calendar event"),
    "drive": ("my drive", "google drive", "drive file", "en drive"),
    "docs": ("my docs", "google docs", "en document"),
    "sheets": ("my sheets", "google sheets", "en sheet"),
    "contacts": ("my contacts", "google contacts", "en contact"),
    "tasks": ("google tasks", "my google task"),
}

def connector_context_for_prompt(prompt):
    """If the user asks about a connected service, fetch its real data
    for the model. If not connected, say so honestly instead of faking."""
    low = " " + prompt.lower() + " "
    for connector, cues in _CONNECTOR_CUES.items():
        if any(cue in low for cue in cues):
            name = GOOGLE_CONNECTORS[connector][0]
            if connector_connected(connector):
                try:
                    lines = connector_preview_lines(connector)
                    return (f"\n\nLive {name} data (read-only, just fetched):\n"
                            + "\n".join("- " + line for line in lines)
                            + "\nAnswer using only this data. Do not invent "
                              "emails, events, files or contacts.")
                except Exception as e:
                    return (f"\n\n{name} data fetch fail aayiduchu ({e}). "
                            "Tell the user plainly and ask them to reconnect "
                            "in Settings > Connectors.")
            return (f"\n\n{name} is NOT connected to LIBA AI yet, so you have "
                    "no access to the user's real data. Tell the user plainly "
                    "in their language: Settings > Connectors-la Connect "
                    "panna dhaan paaka mudiyum. Do not invent any data.")
    return ""

def render_connectors():
    st.markdown("### Connectors")
    msg = st.session_state.pop("connector_msg", "")
    if msg:
        st.info(msg)
    configured = oauth_configured()
    if not configured:
        st.warning("Google connect innum setup aagala da. Owner Google Cloud-la "
                   "OAuth client create panni, Streamlit Secrets-la add panna "
                   "dhaan Connect work aagum. Adhu varaikkum fake connect illa.")
        with st.expander("Owner setup (one time)"):
            st.markdown(
                "1. Google Cloud Console-la project create panni **Gmail API, "
                "Google Calendar API, Google Drive API, People API, Google "
                "Tasks API** enable pannunga.\n"
                "2. **Google Auth Platform**: External, app name LIBA AI, "
                "ungal email-a **Test user**-a add pannunga.\n"
                "3. **Clients > Create OAuth client > Web application**. "
                "Authorized redirect URI: indha app-oda exact URL "
                "(`https://...streamlit.app/`).\n"
                "4. Streamlit app **Settings > Secrets**-la indha 3 line "
                "add pannunga (GitHub-la podadhinga):\n"
                "`GOOGLE_OAUTH_CLIENT_ID = \"...\"`\n"
                "`GOOGLE_OAUTH_CLIENT_SECRET = \"...\"`\n"
                "`GOOGLE_OAUTH_REDIRECT_URI = \"https://...streamlit.app/\"`\n"
                "Note: Google verification illaama, unga account mattum "
                "test user-a connect aagum, 'unverified app' warning varum. "
                "Public users-ku Google verification venum.")
    st.caption("Read-only dhaan: LIBA email anuppadhu, edhuvum delete/change "
               "pannadhu. Password Google page-laye poduvinga, LIBA paakadhu. "
               "Connection indha session mattum; app reopen panna again connect pannanum.")
    tab_available, tab_connected = st.tabs(["Available", "Connected"])
    with tab_available:
        for connector, (name, desc, _scope) in GOOGLE_CONNECTORS.items():
            col_text, col_btn = st.columns([4, 1])
            col_text.markdown(f"**{name}**  \n{desc}")
            if connector_connected(connector):
                if col_btn.button("View", key=f"conn_view_{connector}"):
                    st.session_state.connector_preview = connector
                    st.rerun()
            elif configured:
                col_btn.link_button("Connect", google_auth_url(connector))
            else:
                col_btn.button("Connect", key=f"conn_off_{connector}", disabled=True)
        st.markdown("**More**")
        for name, desc in OTHER_CONNECTORS:
            col_text, col_btn = st.columns([4, 1])
            col_text.markdown(f"**{name}**  \n{desc}")
            col_btn.button("Soon", key=f"conn_soon_{name}", disabled=True)
    with tab_connected:
        connected = [c for c in GOOGLE_CONNECTORS if connector_connected(c)]
        if not connected:
            st.caption("Innum edhuvum connect aagala.")
        else:
            email = (st.session_state.get("google_token") or {}).get("email", "")
            if email:
                st.caption(f"Google account: {email}")
            for connector in connected:
                col_text, col_btn = st.columns([4, 1])
                col_text.markdown(f"**{GOOGLE_CONNECTORS[connector][0]}**  \nConnected · read-only")
                if col_btn.button("View", key=f"conn_cview_{connector}"):
                    st.session_state.connector_preview = connector
                    st.rerun()
            if st.button("Disconnect Google (indha session)", use_container_width=True,
                         key="conn_disconnect"):
                st.session_state.pop("google_token", None)
                st.session_state.pop("connector_preview", None)
                st.rerun()
            st.caption("Full-a remove panna: myaccount.google.com/permissions")
    preview = st.session_state.get("connector_preview")
    if preview and connector_connected(preview):
        st.markdown(f"**{GOOGLE_CONNECTORS[preview][0]} — recent**")
        try:
            with st.spinner("Google-la irundhu edukuren..."):
                for line in connector_preview_lines(preview):
                    st.markdown(f"- {line}")
        except Exception as e:
            st.error(f"Data edukka mudiyala: {e}")

handle_oauth_callback()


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
        st.markdown(f"<div class='liba-side-head'><img class='liba-logo-side' src='{LIBA_LOGO_URI}' alt='LIBA AI logo'>LIBA AI</div>", unsafe_allow_html=True)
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
    f"<div class='liba-topbar'><img class='liba-logo-top' src='{LIBA_LOGO_URI}' alt='LIBA AI logo'>"
    "<span class='name'>LIBA AI</span></div>",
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
    render_connectors()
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
        f"<img class='liba-logo-hero' src='{LIBA_LOGO_URI}' alt='LIBA AI logo'>"
        "<div class='liba-logo-name'>LIBA AI</div>"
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
    avatar = "🧑‍💻" if msg["role"] == "user" else LIBA_LOGO_BYTES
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

    with st.chat_message("assistant", avatar=LIBA_LOGO_BYTES):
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

            connector_context = connector_context_for_prompt(prompt)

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
                + connector_context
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
