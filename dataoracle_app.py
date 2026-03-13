"""
DataOracle — Business-Friendly UI
====================================
Run with:  streamlit run dataoracle_app.py
Install:   pip install streamlit ollama chromadb sentence-transformers
           pip install pdfplumber openpyxl pandas python-docx python-pptx beautifulsoup4
"""

import os, json
from pathlib import Path

import streamlit as st
import ollama
import chromadb
import pandas as pd
import pdfplumber
from sentence_transformers import SentenceTransformer
from docx import Document as DocxDocument
from pptx import Presentation
from bs4 import BeautifulSoup

# ══════════════════════════════════════════════════════════════════════════════
st.set_page_config(page_title="DataOracle", page_icon="🔮", layout="wide",
                   initial_sidebar_state="expanded")

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Fraunces:ital,wght@0,300;0,600;0,900;1,300&family=Instrument+Sans:wght@400;500;600&display=swap');
*,*::before,*::after{box-sizing:border-box}
html,body,[class*="css"]{font-family:'Instrument Sans',sans-serif}
#MainMenu,footer,header{visibility:hidden}
.stApp{background:#f5f3ef}

[data-testid="stSidebar"]{background:#1c1917!important;border-right:1px solid #292524}
[data-testid="stSidebar"] *{color:#d6d3d1!important}
[data-testid="stSidebar"] h1,[data-testid="stSidebar"] h2,[data-testid="stSidebar"] h3,
[data-testid="stSidebar"] strong{color:#fafaf9!important}

.do-logo{font-family:'Fraunces',serif;font-size:28px;font-weight:900;color:#fafaf9!important;
  letter-spacing:-1px;line-height:1;padding:4px 0 20px 0}
.do-logo em{color:#f59e0b;font-style:normal}

.pill{display:inline-flex;align-items:center;gap:7px;background:rgba(245,158,11,.12);
  border:1px solid rgba(245,158,11,.25);color:#f59e0b!important;padding:4px 13px;
  border-radius:99px;font-size:11.5px;font-weight:600;letter-spacing:.04em;
  text-transform:uppercase;margin-bottom:18px}
.pill-dot{width:6px;height:6px;border-radius:50%;background:#f59e0b;
  animation:blink 2s ease-in-out infinite}
@keyframes blink{0%,100%{opacity:1}50%{opacity:.2}}

.stat-row{display:flex;gap:8px;margin-bottom:4px}
.stat-card{flex:1;background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.08);
  border-radius:10px;padding:12px 14px}
.stat-n{font-family:'Fraunces',serif;font-size:30px;font-weight:900;color:#f59e0b!important;line-height:1}
.stat-l{font-size:10px;font-weight:600;color:rgba(214,211,209,.5)!important;
  text-transform:uppercase;letter-spacing:.1em}

.fitem{display:flex;align-items:center;gap:8px;padding:5px 0;
  border-bottom:1px solid rgba(255,255,255,.05);font-size:12.5px}
.fitem:last-child{border-bottom:none}
.fext{background:rgba(245,158,11,.15);color:#f59e0b!important;padding:1px 6px;
  border-radius:4px;font-size:10px;font-weight:700;font-family:monospace;flex-shrink:0}

.hero{background:linear-gradient(135deg,#1c1917 0%,#292524 60%,#1c1917 100%);
  border-radius:18px;padding:36px 44px;margin-bottom:28px;position:relative;overflow:hidden}
.hero::after{content:'🔮';position:absolute;right:44px;top:50%;transform:translateY(-50%);
  font-size:72px;opacity:.15}
.hero-title{font-family:'Fraunces',serif;font-size:38px;font-weight:900;color:#fafaf9;
  line-height:1.1;margin:0}
.hero-title em{color:#f59e0b;font-style:normal}
.hero-sub{color:rgba(214,211,209,.65);font-size:15px;margin-top:10px;max-width:520px}

.bubble-wrap{margin:10px 0;animation:fadeUp .25s ease}
@keyframes fadeUp{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}

.bubble-you{background:#fff;border:1px solid #e5e0d8;border-radius:14px 14px 4px 14px;
  padding:14px 20px;margin-left:18%;box-shadow:0 2px 12px rgba(0,0,0,.05)}
.bubble-you-lbl{font-size:10.5px;font-weight:700;color:#a8a29e;text-transform:uppercase;
  letter-spacing:.1em;margin-bottom:5px}
.bubble-you-txt{color:#1c1917;font-size:15px;line-height:1.6}

.bubble-oracle{background:#1c1917;border:1px solid rgba(245,158,11,.2);
  border-radius:14px 14px 14px 4px;padding:16px 22px;margin-right:18%;
  box-shadow:0 4px 20px rgba(0,0,0,.12)}
.bubble-oracle-lbl{font-size:10.5px;font-weight:700;color:#f59e0b;text-transform:uppercase;
  letter-spacing:.1em;margin-bottom:6px}
.bubble-oracle-txt{color:#e7e5e4;font-size:15px;line-height:1.75;white-space:pre-wrap}

.bubble-warn{background:#fffbeb;border:1px solid #fde68a;border-left:4px solid #f59e0b;
  border-radius:10px;padding:12px 18px;margin-right:18%;color:#92400e;font-size:14px}

.src-row{display:flex;align-items:center;gap:10px;padding:6px 0;
  border-bottom:1px solid #f0ece6;font-size:12.5px;color:#57534e}
.src-row:last-child{border-bottom:none}
.src-badge{background:#fef3c7;color:#92400e;border:1px solid #fde68a;padding:1px 8px;
  border-radius:4px;font-size:10.5px;font-weight:600;flex-shrink:0}
.src-bar-bg{flex:1;height:5px;background:#e7e5e4;border-radius:3px;overflow:hidden}
.src-bar{height:100%;background:#f59e0b;border-radius:3px}
.src-score{font-size:11px;color:#a8a29e;min-width:30px;text-align:right}

[data-testid="stTextInput"] input{border:2px solid #e5e0d8!important;border-radius:12px!important;
  padding:14px 18px!important;font-family:'Instrument Sans',sans-serif!important;font-size:15px!important;
  background:#fff!important;color:#1c1917!important;transition:border-color .18s!important}
[data-testid="stTextInput"] input:focus{border-color:#f59e0b!important;
  box-shadow:0 0 0 3px rgba(245,158,11,.12)!important}

.stButton>button{background:#1c1917!important;color:#fafaf9!important;border:none!important;
  border-radius:10px!important;font-family:'Instrument Sans',sans-serif!important;font-weight:600!important;
  font-size:14px!important;padding:10px 22px!important;transition:background .18s,transform .12s!important}
.stButton>button:hover{background:#f59e0b!important;color:#1c1917!important;transform:translateY(-1px)!important}

.stTabs [data-baseweb="tab-list"]{background:transparent;gap:6px}
.stTabs [data-baseweb="tab"]{background:rgba(255,255,255,.06)!important;
  border:1px solid rgba(255,255,255,.1)!important;border-radius:8px!important;
  color:#a8a29e!important;font-family:'Instrument Sans',sans-serif!important;
  font-size:13px!important;padding:6px 16px!important}
.stTabs [aria-selected="true"]{background:#f59e0b!important;color:#1c1917!important;
  border-color:#f59e0b!important;font-weight:600!important}

hr{border-color:rgba(255,255,255,.08)!important;margin:14px 0!important}
</style>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════════════════════
# CONFIG
# ══════════════════════════════════════════════════════════════════════════════
SCRIPT_DIR           = os.path.dirname(os.path.abspath(__file__))
DATA_FOLDER          = os.path.join(SCRIPT_DIR, "my_data")
CHROMA_PATH          = os.path.join(SCRIPT_DIR, "chroma_db")
SIMILARITY_THRESHOLD = 0.25
LLM_MODEL            = "mistral"
CHUNK_SIZE           = 500
CHUNK_OVERLAP        = 50

SUGGESTED = [
    "How should I name a boolean column?",
    "Which tables contain PII data?",
    "What is the definition of churn?",
    "What is our data retention policy?",
    "Write SQL for top 10 customers by revenue",
    "Which pipelines depend on the orders table?",
    "What to do if nightly_aggregation fails?",
    "What prefix should I use for a fact table?",
]

EXT_ICON = {
    "pdf":"📄","docx":"📝","doc":"📝","pptx":"📊","ppt":"📊",
    "xlsx":"📗","xls":"📗","csv":"📋","json":"🗂","md":"📓",
    "txt":"📓","html":"🌐","htm":"🌐",
}

# ══════════════════════════════════════════════════════════════════════════════
# FILE READERS  (same logic as your pipeline)
# ══════════════════════════════════════════════════════════════════════════════
def chunk_text(text, source, file_type):
    chunks, start, n = [], 0, 0
    text = text.strip()
    while start < len(text):
        piece = text[start:start + CHUNK_SIZE].strip()
        if piece:
            chunks.append({"text": piece, "source": source, "type": file_type, "chunk": n})
        start += CHUNK_SIZE - CHUNK_OVERLAP
        n += 1
    return chunks

def read_pdf(fp):
    chunks = []
    try:
        with pdfplumber.open(fp) as pdf:
            for i, page in enumerate(pdf.pages):
                t = page.extract_text()
                if t and t.strip():
                    chunks.append({"text": t.strip(), "source": Path(fp).name,
                                   "type": "pdf", "page": i+1})
    except Exception as e:
        st.warning(f"PDF error {Path(fp).name}: {e}")
    return chunks

def read_word(fp):
    try:
        doc = DocxDocument(fp)
        parts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        for tbl in doc.tables:
            for row in tbl.rows:
                r = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                if r: parts.append(f"[Table] {r}")
        return chunk_text("\n".join(parts), Path(fp).name, "word")
    except Exception as e:
        st.warning(f"Word error {Path(fp).name}: {e}")
        return []

def read_pptx(fp):
    chunks = []
    try:
        prs = Presentation(fp)
        for i, slide in enumerate(prs.slides, 1):
            texts = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        if para.text.strip(): texts.append(para.text.strip())
                if shape.has_table:
                    for row in shape.table.rows:
                        r = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
                        if r: texts.append(f"[Table] {r}")
            if texts:
                chunks.append({"text": f"[Slide {i}] " + " ".join(texts),
                               "source": Path(fp).name, "type": "powerpoint", "page": i})
    except Exception as e:
        st.warning(f"PPTX error: {e}")
    return chunks

def read_excel(fp):
    chunks = []
    try:
        xl = pd.ExcelFile(fp)
        for sheet in xl.sheet_names:
            df = pd.read_excel(fp, sheet_name=sheet).dropna(how="all")
            for _, row in df.iterrows():
                t = " | ".join(f"{c}: {v}" for c, v in row.items() if pd.notna(v))
                if t.strip():
                    chunks.append({"text": f"[Sheet: {sheet}] {t}",
                                   "source": Path(fp).name, "type": "excel", "sheet": sheet})
    except Exception as e:
        st.warning(f"Excel error: {e}")
    return chunks

def read_csv(fp):
    chunks = []
    try:
        df = pd.read_csv(fp).dropna(how="all")
        for _, row in df.iterrows():
            t = " | ".join(f"{c}: {v}" for c, v in row.items() if pd.notna(v))
            if t.strip():
                chunks.append({"text": t, "source": Path(fp).name, "type": "csv"})
    except Exception as e:
        st.warning(f"CSV error: {e}")
    return chunks

def read_json(fp):
    chunks = []
    try:
        with open(fp, encoding="utf-8") as f:
            data = json.load(f)
        def flatten(obj, prefix=""):
            if isinstance(obj, dict):
                t = " | ".join(f"{prefix}{k}: {v}" for k, v in obj.items()
                               if not isinstance(v, (dict, list)))
                if t.strip():
                    chunks.append({"text": t, "source": Path(fp).name, "type": "json"})
                for k, v in obj.items():
                    if isinstance(v, (dict, list)): flatten(v, f"{k}.")
            elif isinstance(obj, list):
                for i, item in enumerate(obj): flatten(item, f"[{i}].")
        flatten(data)
    except Exception as e:
        st.warning(f"JSON error: {e}")
    return chunks

def read_text(fp):
    try:
        with open(fp, encoding="utf-8") as f:
            text = f.read()
        ft = "markdown" if Path(fp).suffix.lower() == ".md" else "text"
        return chunk_text(text, Path(fp).name, ft)
    except Exception as e:
        st.warning(f"Text error: {e}")
        return []

def read_html(fp):
    try:
        with open(fp, encoding="utf-8") as f:
            soup = BeautifulSoup(f.read(), "html.parser")
        return chunk_text(soup.get_text(separator="\n"), Path(fp).name, "html")
    except Exception as e:
        st.warning(f"HTML error: {e}")
        return []

READERS = {
    ".pdf": read_pdf, ".docx": read_word, ".doc": read_word,
    ".pptx": read_pptx, ".ppt": read_pptx,
    ".xlsx": read_excel, ".xls": read_excel,
    ".csv": read_csv, ".json": read_json,
    ".txt": read_text, ".md": read_text,
    ".html": read_html, ".htm": read_html,
}

# ══════════════════════════════════════════════════════════════════════════════
# CACHED RESOURCES
# ══════════════════════════════════════════════════════════════════════════════
@st.cache_resource(show_spinner=False)
def load_model():
    return SentenceTransformer("all-MiniLM-L6-v2")

@st.cache_resource(show_spinner=False)
def get_chroma():
    return chromadb.PersistentClient(path=CHROMA_PATH)

# ══════════════════════════════════════════════════════════════════════════════
# INDEX HELPER
# ══════════════════════════════════════════════════════════════════════════════
def reindex(folder, chroma_client, emb_model):
    Path(folder).mkdir(parents=True, exist_ok=True)
    files = [f for f in Path(folder).rglob("*")
             if f.is_file() and f.suffix.lower() in READERS]
    all_chunks = []
    for f in files:
        all_chunks.extend(READERS[f.suffix.lower()](str(f)))

    chroma_client.delete_collection("dataoracle")
    col = chroma_client.get_or_create_collection(
        "dataoracle", metadata={"hnsw:space": "cosine"})

    if not all_chunks:
        return col, 0

    ids, embs, docs, metas = [], [], [], []
    for i, chunk in enumerate(all_chunks):
        ids.append(f"chunk_{i}")
        embs.append(emb_model.encode(chunk["text"]).tolist())
        docs.append(chunk["text"])
        metas.append({"source": chunk.get("source","?"),
                      "type": chunk.get("type","?"),
                      "page": str(chunk.get("page","")),
                      "sheet": str(chunk.get("sheet",""))})

    for i in range(0, len(ids), 96):
        col.upsert(ids=ids[i:i+96], embeddings=embs[i:i+96],
                   documents=docs[i:i+96], metadatas=metas[i:i+96])
    return col, len(all_chunks)

# ══════════════════════════════════════════════════════════════════════════════
# ASK
# ══════════════════════════════════════════════════════════════════════════════
def ask(question, collection, emb_model, threshold=0.25, model="mistral"):
    if collection.count() == 0:
        return None, [], "no_docs"

    q_emb = emb_model.encode(question).tolist()
    results = collection.query(
        query_embeddings=[q_emb], n_results=10,
        include=["documents", "distances", "metadatas"]
    )
    if not results["distances"] or not results["distances"][0]:
        return None, [], "no_results"

    matches = [
        {"doc": d, "similarity": round(1 - dist, 3),
         "source": m.get("source","?"), "type": m.get("type","?")}
        for d, dist, m in zip(results["documents"][0],
                               results["distances"][0],
                               results["metadatas"][0])
    ]

    if matches[0]["similarity"] < threshold:
        return None, matches, "low_score"

    context = "\n\n".join(
        f"[Source: {m['source']} | Type: {m['type']}]\n{m['doc']}"
        for m in matches
    )
    prompt = (
        "Answer the question below using ONLY the document context provided.\n"
        "The context is from internal company documents about data modelling, "
        "schemas, pipelines, and policies.\n"
        "Use whatever relevant information exists in the context. "
        "Mention which document your answer is from.\n\n"
        "--- CONTEXT ---\n"
        f"{context}\n"
        "--- END CONTEXT ---\n\n"
        f"Question: {question}\n\n"
        "Answer using the context above:"
    )
    response = ollama.chat(model=model,
                           messages=[{"role": "user", "content": prompt}])
    return response["message"]["content"], matches, "ok"

# ══════════════════════════════════════════════════════════════════════════════
# SESSION STATE
# ══════════════════════════════════════════════════════════════════════════════
for k, v in [("messages",[]),("pending_q",""),
             ("indexed_files",[]),("chunk_count",0)]:
    if k not in st.session_state: st.session_state[k] = v

# ══════════════════════════════════════════════════════════════════════════════
# BOOT
# ══════════════════════════════════════════════════════════════════════════════
emb_model     = load_model()
chroma_client = get_chroma()
collection    = chroma_client.get_or_create_collection(
    "dataoracle", metadata={"hnsw:space":"cosine"})

if collection.count() != st.session_state.chunk_count:
    st.session_state.chunk_count = collection.count()
    meta = collection.get(include=["metadatas"])["metadatas"]
    st.session_state.indexed_files = sorted(
        set(m.get("source","?") for m in meta))

# ══════════════════════════════════════════════════════════════════════════════
# SIDEBAR
# ══════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown('<div class="do-logo">Data<em>Oracle</em></div>',
                unsafe_allow_html=True)

    ready = st.session_state.chunk_count > 0
    pc    = "#f59e0b" if ready else "#6b7280"
    pt    = "Ready" if ready else "No documents"
    st.markdown(
        f'<div class="pill"><div class="pill-dot" style="background:{pc}"></div>'
        f'<span style="color:{pc}!important">{pt}</span></div>',
        unsafe_allow_html=True)

    n_files = len(st.session_state.indexed_files)
    st.markdown(
        f'<div class="stat-row">'
        f'<div class="stat-card"><div class="stat-n">{st.session_state.chunk_count:,}</div>'
        f'<div class="stat-l">Chunks</div></div>'
        f'<div class="stat-card"><div class="stat-n">{n_files}</div>'
        f'<div class="stat-l">Files</div></div>'
        f'</div>', unsafe_allow_html=True)

    st.markdown("<hr>", unsafe_allow_html=True)
    tab_docs, tab_cfg = st.tabs(["📂 Documents", "⚙️ Settings"])

    with tab_docs:
        st.markdown("**Upload files**")
        uploaded = st.file_uploader(
            "files", type=[e.lstrip(".") for e in READERS],
            accept_multiple_files=True, label_visibility="collapsed")

        if uploaded:
            if st.button("➕ Index files", use_container_width=True):
                Path(DATA_FOLDER).mkdir(parents=True, exist_ok=True)
                for uf in uploaded:
                    with open(os.path.join(DATA_FOLDER, uf.name), "wb") as out:
                        out.write(uf.read())
                with st.spinner(f"Indexing {len(uploaded)} file(s)…"):
                    collection, total = reindex(DATA_FOLDER, chroma_client, emb_model)
                st.session_state.chunk_count = total
                meta = collection.get(include=["metadatas"])["metadatas"]
                st.session_state.indexed_files = sorted(
                    set(m.get("source","?") for m in meta))
                st.success(f"✅ {total:,} chunks indexed")
                st.rerun()

        st.markdown("<hr>", unsafe_allow_html=True)
        st.markdown("**Indexed files**")
        if st.session_state.indexed_files:
            for fname in st.session_state.indexed_files:
                ext  = Path(fname).suffix.lstrip(".")
                icon = EXT_ICON.get(ext, "📄")
                st.markdown(
                    f'<div class="fitem"><span class="fext">{ext.upper()}</span>'
                    f'{icon} {fname}</div>', unsafe_allow_html=True)
            st.markdown("")
            if st.button("🔄 Re-index all", use_container_width=True):
                with st.spinner("Re-indexing…"):
                    collection, total = reindex(DATA_FOLDER, chroma_client, emb_model)
                st.session_state.chunk_count = total
                meta = collection.get(include=["metadatas"])["metadatas"]
                st.session_state.indexed_files = sorted(
                    set(m.get("source","?") for m in meta))
                st.success("✅ Done"); st.rerun()
        else:
            st.markdown(
                '<span style="color:#78716c;font-size:13px">No files yet</span>',
                unsafe_allow_html=True)

    with tab_cfg:
        sel_model = st.selectbox(
            "Ollama model",
            ["mistral","llama3","gemma:2b","llama2","codellama"], index=0)
        LLM_MODEL = sel_model

        sel_thresh = st.slider(
            "Similarity threshold", 0.10, 0.80, 0.25, 0.05,
            help="Lower = more permissive. 0.25 recommended.")

        show_src = st.toggle("Show source matches", value=True)

        st.markdown("<hr>", unsafe_allow_html=True)
        if st.button("🗑 Clear conversation", use_container_width=True):
            st.session_state.messages = []; st.rerun()

# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<div class="hero">
  <div class="hero-title">Ask your data <em>anything.</em></div>
  <div class="hero-sub">DataOracle searches your uploaded documents and answers
  using a local AI model — nothing ever leaves your machine.</div>
</div>""", unsafe_allow_html=True)

# Suggested questions
if not st.session_state.messages:
    st.markdown("**Try one of these:**")
    cols = st.columns(2)
    for i, q in enumerate(SUGGESTED):
        with cols[i % 2]:
            if st.button(q, key=f"sug_{i}", use_container_width=True):
                st.session_state.pending_q = q; st.rerun()
    st.markdown("---")

# Chat history
for msg in st.session_state.messages:
    if msg["role"] == "user":
        st.markdown(
            f'<div class="bubble-wrap"><div class="bubble-you">'
            f'<div class="bubble-you-lbl">You</div>'
            f'<div class="bubble-you-txt">{msg["content"]}</div>'
            f'</div></div>', unsafe_allow_html=True)
    else:
        if msg.get("refused"):
            st.markdown(
                f'<div class="bubble-wrap"><div class="bubble-warn">'
                f'<b>Out of scope</b> — {msg["content"]}</div></div>',
                unsafe_allow_html=True)
        else:
            safe = msg["content"].replace("<","&lt;").replace(">","&gt;")
            st.markdown(
                f'<div class="bubble-wrap"><div class="bubble-oracle">'
                f'<div class="bubble-oracle-lbl">🔮 DataOracle</div>'
                f'<div class="bubble-oracle-txt">{safe}</div>'
                f'</div></div>', unsafe_allow_html=True)

            if show_src and msg.get("sources"):
                with st.expander(f"📂 {len(msg['sources'])} source matches"):
                    for m in msg["sources"]:
                        pct = int(m["similarity"] * 100)
                        st.markdown(
                            f'<div class="src-row">'
                            f'<span class="src-badge">{m["source"]}</span>'
                            f'<div class="src-bar-bg">'
                            f'<div class="src-bar" style="width:{pct}%"></div></div>'
                            f'<span class="src-score">{m["similarity"]:.2f}</span>'
                            f'</div>'
                            f'<div style="font-size:12px;color:#78716c;padding:2px 0 6px">'
                            f'{m["doc"][:120]}…</div>',
                            unsafe_allow_html=True)

# Input — use a form so it only fires on explicit submit, not every rerun
st.markdown("---")
with st.form(key="chat_form", clear_on_submit=True):
    c1, c2 = st.columns([5, 1])
    with c1:
        question = st.text_input(
            "q", label_visibility="collapsed",
            value=st.session_state.pending_q,
            placeholder="Ask anything about your documents…")
    with c2:
        send = st.form_submit_button("Ask →", use_container_width=True)

# Clear pending after loading into form
if st.session_state.pending_q:
    st.session_state.pending_q = ""

if send and question.strip():
    q = question.strip()
    st.session_state.messages.append({"role": "user", "content": q})

    with st.spinner("🔮 Searching your documents…"):
        answer, sources, status = ask(
            q, collection, emb_model,
            threshold=sel_thresh, model=LLM_MODEL)

    if status == "no_docs":
        out = {"role":"assistant",
               "content":"No documents indexed yet. Upload files using the sidebar.",
               "refused":True,"sources":[]}
    elif status in ("no_results","low_score"):
        out = {"role":"assistant",
               "content":"I couldn't find relevant content for that question. "
                         "Try rephrasing, or check the right files are indexed.",
               "refused":True,"sources":sources}
    else:
        out = {"role":"assistant","content":answer,"refused":False,"sources":sources}

    st.session_state.messages.append(out)
    st.rerun()