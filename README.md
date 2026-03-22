# 🔮 DataOracle — Ask Your Documents Anything

> A fully local RAG (Retrieval-Augmented Generation) pipeline that lets business users ask natural language questions about their internal documents — schemas, policies, pipelines, KPIs, runbooks, and more. Nothing leaves your machine.

![Python](https://img.shields.io/badge/Python-3.9+-blue?style=flat-square&logo=python)
![Streamlit](https://img.shields.io/badge/Streamlit-UI-red?style=flat-square&logo=streamlit)
![Ollama](https://img.shields.io/badge/Ollama-Local%20LLM-black?style=flat-square)
![ChromaDB](https://img.shields.io/badge/ChromaDB-Vector%20DB-green?style=flat-square)
![License](https://img.shields.io/badge/License-MIT-yellow?style=flat-square)

---

## 📸 What It Does

DataOracle lets you:

- Upload any combination of **PDF, Word, Excel, PowerPoint, CSV, JSON, Markdown, HTML** files
- Ask plain English questions like *"Which columns contain PII?"* or *"What should I do if nightly_aggregation fails?"*
- Get answers grounded in **your actual documents**, with source citations
- Run everything **100% locally** — no OpenAI API, no cloud, no data leaving your machine

---

## 🏗️ Architecture

https://ramandeepmarwaha.github.io/dataoracle/dataoracle_diagram.html

```
Your Documents (PDF/Word/Excel/PPT/JSON/CSV...)
        │
        ▼
  File Readers → Text Chunks (500 chars, 50 overlap)
        │
        ▼
  Sentence Embeddings (all-MiniLM-L6-v2)
        │
        ▼
  ChromaDB (local vector store, cosine similarity)
        │
  User Question → Embed → Semantic Search → Top 10 chunks
        │
        ▼
  Mistral / Llama3 (via Ollama) → Grounded Answer
        │
        ▼
  Streamlit UI (business-friendly chat interface)
```

---

## 📁 Project Structure

```
DataOracle/
│
├── dataoracle_app.py          # Streamlit UI (business-friendly, recommended)
├── DataOraclePipeline.py      # CLI version (terminal-based)
├── Inspect chromadbp.py # TO check what is stored in chromadb
│
├── my_data/                   # 📂 Put your documents here
│   ├── data_dictionary.xlsx
│   ├── data_governance_policy.docx
│   ├── pipeline_inventory.xlsx
│   ├── business_glossary.json
│   ├── incident_runbook.docx
│   ├── modelling_policy.docx
│   ├── sql_query_library.txt
│   └── onboarding_guide.md
│
├── chroma_db/                 # Auto-created — vector database (do not edit)
│
├── sample_docs/               # Example documents to get started
│   ├── data_dictionary.xlsx        — Tables, columns, KPI definitions
│   ├── data_governance_policy.docx — PII classification, retention, GDPR
│   ├── pipeline_inventory.xlsx     — Pipeline registry + data lineage
│   ├── business_glossary.json      — Churn, MAU, AOV, CLV definitions
│   ├── incident_runbook.docx       — Step-by-step incident response
│   ├── modelling_policy.docx       — Naming conventions, data types
│   ├── sql_query_library.txt       — Approved SQL query templates
│   └── onboarding_guide.md         — New engineer onboarding guide
│
└── README.md
```

---

## ⚡ Quick Start

### Step 1 — Install dependencies

```bash
pip install streamlit ollama chromadb sentence-transformers
pip install pdfplumber openpyxl pandas
pip install python-docx python-pptx beautifulsoup4
```

### Step 2 — Install and start Ollama

```bash
# macOS
brew install ollama

# Pull a model (pick one)
ollama pull mistral      # Recommended — 4.4GB, best instruction following
ollama pull llama3       # Alternative — 4.7GB
ollama pull gemma:2b     # Lightweight — 1.6GB (less accurate)

# Start Ollama (or open the Ollama app from your Applications folder)
ollama serve
```

### Step 3 — Add your documents

Copy your files into the `my_data/` folder. Or use the sample documents provided in `sample_docs/`.

```bash
cp sample_docs/* my_data/
```

### Step 4 — Run the UI

```bash
streamlit run dataoracle_app.py
```

Opens at **http://localhost:8501** 🚀

---

## 🖥️ UI Overview

### Sidebar
| Feature | Description |
|---|---|
| Status badge | Shows Ready / No documents with live indicator |
| Chunk & file count | How much is indexed |
| File uploader | Drag & drop any supported format |
| Indexed files list | All currently indexed files with type badges |
| Re-index button | Refresh after adding new files |
| Model selector | Switch between mistral, llama3, gemma:2b |
| Similarity threshold | Tune how strict the relevance filter is |
| Source toggle | Show/hide which documents answers came from |
| Clear conversation | Reset chat history |

### Main Area
| Feature | Description |
|---|---|
| Hero banner | App title and description |
| Suggested questions | 8 clickable example questions on first load |
| Chat bubbles | Clean user/oracle message format |
| Source matches | Expandable panel showing file + relevance score |
| Warning cards | Clear message when question is out of scope |

---

## 💬 Example Questions

Once your documents are indexed, try asking:

**Schema & Data Dictionary**
- *"What tables are in the CDM layer?"*
- *"Which columns are marked as PII?"*
- *"What data type should I use for money fields?"*

**Naming Conventions**
- *"How should I name a boolean column?"*
- *"What prefix should I use for a fact table?"*
- *"What are the approved abbreviations?"*

**KPIs & Business Terms**
- *"What is the definition of churn?"*
- *"How is Average Order Value calculated?"*
- *"What is Monthly Active Users?"*

**Pipelines & Lineage**
- *"Which pipelines run daily?"*
- *"What does nightly_aggregation do?"*
- *"Which tables does the churn model depend on?"*

**Governance & Policy**
- *"What is our data retention policy for payments?"*
- *"How do we handle GDPR deletion requests?"*
- *"What columns require encryption?"*

**Incident Response**
- *"What should I do if nightly_aggregation fails?"*
- *"How do I fix duplicate records in CDM?"*

---

## 📄 Supported File Formats

| Format | Extension | How it's read |
|---|---|---|
| PDF | `.pdf` | Per-page text extraction via pdfplumber |
| Word | `.docx` `.doc` | Paragraphs + tables via python-docx |
| PowerPoint | `.pptx` `.ppt` | Per-slide text + tables via python-pptx |
| Excel | `.xlsx` `.xls` | Per-row, per-sheet via pandas |
| CSV | `.csv` | Per-row via pandas |
| JSON | `.json` | Recursive key-value flattening |
| Text | `.txt` | Overlapping chunks |
| Markdown | `.md` | Overlapping chunks |
| HTML | `.html` `.htm` | Stripped text via BeautifulSoup |

---

## ⚙️ Configuration

Edit these constants at the top of either script:

```python
DATA_FOLDER          = "my_data"      # Where your documents live
CHROMA_PATH          = "chroma_db"    # Where the vector DB is stored
SIMILARITY_THRESHOLD = 0.25           # Min relevance score (0.1–0.8)
LLM_MODEL            = "mistral"      # Ollama model to use
CHUNK_SIZE           = 500            # Characters per chunk
CHUNK_OVERLAP        = 50             # Overlap between chunks
```

### Tuning the similarity threshold

| Value | Behaviour |
|---|---|
| `0.10 – 0.20` | Very permissive — answers almost everything |
| `0.25` | **Recommended** — good balance |
| `0.35 – 0.50` | Strict — only answers when highly confident |
| `0.50+` | Very strict — may refuse many valid questions |

---

## 🖥️ CLI Mode

If you prefer the terminal over the UI:

```bash
python3 DataOraclePipeline.py
```

**Commands:**
- Type any question and press Enter
- `reload` — re-index all files in `my_data/`
- `sources` — list all indexed files
- `quit` — exit

---

## 🔧 Troubleshooting

| Problem | Fix |
|---|---|
| `model not found` error | Run `ollama pull mistral` first |
| Ollama connection refused | Run `ollama serve` or open Ollama app |
| Answer says "context doesn't mention" | Switch to `mistral` or `llama3` — gemma:2b is too small |
| Question keeps repeating | Make sure you run with `streamlit run`, not `python3` |
| Low relevance scores | Lower `SIMILARITY_THRESHOLD` to `0.20` |
| Word doc not reading correctly | Ensure `python-docx` is installed (not `docx`) |

---

## 🛠️ How RAG Works

Traditional keyword search finds documents containing your search terms.
DataOracle uses **semantic search** — it understands *meaning*, not just words.

1. **Embed** — Every chunk of text is converted to a 384-dimension vector using `all-MiniLM-L6-v2`
2. **Store** — Vectors are stored in ChromaDB with cosine similarity indexing
3. **Query** — Your question is embedded and compared against all stored vectors
4. **Retrieve** — The top 10 most semantically similar chunks are returned
5. **Generate** — The LLM reads those chunks and generates a grounded answer

**Why not just use the LLM directly?**
- LLMs don't know your private documents
- RAG provides the specific context at query time
- The LLM already knows SQL, data engineering concepts, governance frameworks — you just supply your table names, column names, and policies

---

## 📦 Sample Documents

The `sample_docs/` folder contains 8 realistic example documents for a fictional e-commerce data platform:

| File | Contents |
|---|---|
| `data_dictionary.xlsx` | 3 sheets: Tables, Columns (with PII flags), KPI Definitions |
| `data_governance_policy.docx` | PII classification, retention schedules, GDPR rules, access controls |
| `pipeline_inventory.xlsx` | 8 pipelines with owners, SLAs, schedules + lineage sheet |
| `business_glossary.json` | Definitions for Churn, MAU, AOV, CLV, Revenue + CDM entities |
| `incident_runbook.docx` | Step-by-step fixes for pipeline failures, duplicates, GDPR SLA breaches |
| `modelling_policy.docx` | Full naming conventions, data type standards, change management |
| `sql_query_library.txt` | 8 approved queries: revenue, customers, churn, data quality |
| `onboarding_guide.md` | Day 1–5 guide, access list, CDM tables, golden rules |

---

## 🚀 Sharing With Your Team

**Same WiFi network:**
```bash
streamlit run dataoracle_app.py --server.address 0.0.0.0
```
Share your local IP (e.g. `http://192.168.1.100:8501`) with colleagues.

**Cloud deployment (free):**
1. Push to GitHub
2. Go to [share.streamlit.io](https://share.streamlit.io)
3. Connect your repo and deploy

> ⚠️ For cloud deployment, replace Ollama with [Groq](https://console.groq.com) (free API, runs mistral/llama3 in the cloud)

---

## 📋 Requirements

```
streamlit
ollama
chromadb
sentence-transformers
pdfplumber
openpyxl
pandas
python-docx
python-pptx
beautifulsoup4
```

Save as `requirements.txt` and install with:
```bash
pip install -r requirements.txt
```

---

## 🤝 Contributing

1. Fork the repo
2. Create a feature branch: `git checkout -b feature/my-feature`
3. Commit your changes: `git commit -m 'Add my feature'`
4. Push: `git push origin feature/my-feature`
5. Open a Pull Request

---

## 📄 License

MIT License — free to use, modify, and distribute.

---

*Built with ❤️ using Streamlit · ChromaDB · Sentence Transformers · Ollama*
