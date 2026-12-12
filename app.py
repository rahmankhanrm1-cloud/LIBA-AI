import streamlit as st
from groq import Groq
from tavily import TavilyClient

# API Keys Setup
groq_client = Groq(api_key=st.secrets["GROQ_API_KEY"])
tavily_client = TavilyClient(api_key=st.secrets["TAVILY_API_KEY"])

st.set_page_config(page_title="My All-in-One AI", page_icon="⚡")
st.title("⚡ My Next-Gen AI Assistant")

# Sidebar settings
use_web_search = st.sidebar.toggle("🌐 Live Web Search (Tavily)", value=True)
model_choice = st.sidebar.selectbox(
    "AI Model",
    ["openai/gpt-oss-120b", "openai/gpt-oss-20b", "qwen/qwen3.8-27b"]
)

# Chat history memory
if "messages" not in st.session_state:
    st.session_state.messages = []

for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

# User Input
if prompt := st.chat_input("Ungal kelviyai kelungal (Tamil / Tanglish / English)..."):
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)

    web_context = ""
    if use_web_search:
        with st.spinner("🌐 Internet-la search pannudhu..."):
            search_result = tavily_client.search(query=prompt, max_results=3)
            results_text = "\n".join([f"- {r['title']}: {r['content']} ({r['url']})" for r in search_result["results"]])
            web_context = f"\n\nLatest Web Search Results:\n{results_text}\nUse these results to answer accurately with links if relevant."

    system_prompt = "You are a helpful, smart AI assistant. Respond naturally in the user's language (including Tamil and Tanglish)." + web_context

    with st.chat_message("assistant"):
        with st.spinner("⚡ Thinking..."):
            chat_completion = groq_client.chat.completions.create(
                messages=[{"role": "system", "content": system_prompt}] + st.session_state.messages,
                model=model_choice,
            )
            reply = chat_completion.choices[0].message.content
            st.markdown(reply)
            st.session_state.messages.append({"role": "assistant", "content": reply})
