# =============================================================================
# DataOracle — Local RAG Pipeline for Your Own Files
# =============================================================================
# Supports ALL common file types:
#   Documents : PDF, Word (.docx/.doc), PowerPoint (.pptx/.ppt)
#   Data      : Excel (.xlsx/.xls), CSV, JSON
#   Text      : TXT, Markdown (.md)
#   Web       : HTML
#
# STEP 0: Install dependencies (run once)
# -----------------------------------------------------------------------------
# pip install ollama chromadb sentence-transformers
# pip install pdfplumber openpyxl pandas
# pip install python-docx python-pptx beautifulsoup4
#
# STEP 0b: Ollama setup (run once)
# -----------------------------------------------------------------------------
# brew install ollama
# ollama pull gemma:2b
# ollama serve    ← or just open Ollama app on Mac (runs in menu bar)
# =============================================================================

import os
import json
import ollama
import chromadb
import pandas as pd
import pdfplumber
from pathlib import Path
from sentence_transformers import SentenceTransformer

# Word
from docx import Document as DocxDocument

# PowerPoint
from pptx import Presentation

# HTML
from bs4 import BeautifulSoup

# =============================================================================
# STEP 1: Configuration
# =============================================================================

SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
DATA_FOLDER = os.path.join(SCRIPT_DIR, "my_data")
# Or use a full path:
# DATA_FOLDER = "/Users/ramandeepsingh/Documents/my_data"

CHROMA_PATH          = os.path.join(SCRIPT_DIR, "chroma_db")
SIMILARITY_THRESHOLD = 0.25
LLM_MODEL            = "mistral"
CHUNK_SIZE           = 500
CHUNK_OVERLAP        = 50

# =============================================================================
# STEP 2: File readers
# =============================================================================

def chunk_text(text: str, source: str, file_type: str) -> list:
    """Split a long block of text into overlapping chunks."""
    chunks = []
    start, chunk_num = 0, 0
    text = text.strip()
    while start < len(text):
        piece = text[start:start + CHUNK_SIZE].strip()
        if piece:
            chunks.append({
                "text":   piece,
                "source": source,
                "type":   file_type,
                "chunk":  chunk_num
            })
        start += CHUNK_SIZE - CHUNK_OVERLAP
        chunk_num += 1
    return chunks


def read_pdf(filepath: str) -> list:
    chunks = []
    try:
        with pdfplumber.open(filepath) as pdf:
            for page_num, page in enumerate(pdf.pages):
                text = page.extract_text()
                if text and text.strip():
                    chunks.append({
                        "text":   text.strip(),
                        "source": os.path.basename(filepath),
                        "type":   "pdf",
                        "page":   page_num + 1
                    })
        print(f"  [PDF]   {os.path.basename(filepath)} — {len(chunks)} pages")
    except Exception as e:
        print(f"  [ERROR] PDF {os.path.basename(filepath)}: {e}")
    return chunks


def read_word(filepath: str) -> list:
    """Extract paragraphs and tables from Word .docx files."""
    chunks = []
    try:
        doc = DocxDocument(filepath)
        full_text = []

        # Paragraphs
        for para in doc.paragraphs:
            if para.text.strip():
                full_text.append(para.text.strip())

        # Tables
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(
                    cell.text.strip() for cell in row.cells if cell.text.strip()
                )
                if row_text:
                    full_text.append(f"[Table] {row_text}")

        combined = "\n".join(full_text)
        chunks = chunk_text(combined, os.path.basename(filepath), "word")
        print(f"  [Word]  {os.path.basename(filepath)} — {len(chunks)} chunks")
    except Exception as e:
        print(f"  [ERROR] Word {os.path.basename(filepath)}: {e}")
    return chunks


def read_pptx(filepath: str) -> list:
    """Extract text from each slide of a PowerPoint file."""
    chunks = []
    try:
        prs = Presentation(filepath)
        for slide_num, slide in enumerate(prs.slides, start=1):
            slide_text = []

            for shape in slide.shapes:
                # Text boxes and titles
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        text = para.text.strip()
                        if text:
                            slide_text.append(text)

                # Tables inside slides
                if shape.has_table:
                    for row in shape.table.rows:
                        row_text = " | ".join(
                            cell.text.strip() for cell in row.cells if cell.text.strip()
                        )
                        if row_text:
                            slide_text.append(f"[Table] {row_text}")

            if slide_text:
                chunks.append({
                    "text":   f"[Slide {slide_num}] " + " ".join(slide_text),
                    "source": os.path.basename(filepath),
                    "type":   "powerpoint",
                    "page":   slide_num
                })

        print(f"  [PPT]   {os.path.basename(filepath)} — {len(chunks)} slides")
    except Exception as e:
        print(f"  [ERROR] PowerPoint {os.path.basename(filepath)}: {e}")
    return chunks


def read_excel(filepath: str) -> list:
    chunks = []
    try:
        xl = pd.ExcelFile(filepath)
        for sheet_name in xl.sheet_names:
            df = pd.read_excel(filepath, sheet_name=sheet_name).dropna(how="all")
            for i, row in df.iterrows():
                row_text = " | ".join(
                    f"{col}: {val}" for col, val in row.items() if pd.notna(val)
                )
                if row_text.strip():
                    chunks.append({
                        "text":   f"[Sheet: {sheet_name}] {row_text}",
                        "source": os.path.basename(filepath),
                        "type":   "excel",
                        "sheet":  sheet_name,
                        "row":    i
                    })
        print(f"  [Excel] {os.path.basename(filepath)} — {len(chunks)} rows across {len(xl.sheet_names)} sheet(s)")
    except Exception as e:
        print(f"  [ERROR] Excel {os.path.basename(filepath)}: {e}")
    return chunks


def read_csv(filepath: str) -> list:
    chunks = []
    try:
        df = pd.read_csv(filepath).dropna(how="all")
        for i, row in df.iterrows():
            row_text = " | ".join(
                f"{col}: {val}" for col, val in row.items() if pd.notna(val)
            )
            if row_text.strip():
                chunks.append({
                    "text":   row_text,
                    "source": os.path.basename(filepath),
                    "type":   "csv",
                    "row":    i
                })
        print(f"  [CSV]   {os.path.basename(filepath)} — {len(chunks)} rows")
    except Exception as e:
        print(f"  [ERROR] CSV {os.path.basename(filepath)}: {e}")
    return chunks


def read_json(filepath: str) -> list:
    chunks = []
    try:
        with open(filepath, "r", encoding="utf-8") as f:
            data = json.load(f)

        def flatten(obj, prefix=""):
            if isinstance(obj, dict):
                text = " | ".join(
                    f"{prefix}{k}: {v}"
                    for k, v in obj.items()
                    if not isinstance(v, (dict, list))
                )
                if text.strip():
                    chunks.append({
                        "text":   text,
                        "source": os.path.basename(filepath),
                        "type":   "json"
                    })
                for k, v in obj.items():
                    if isinstance(v, (dict, list)):
                        flatten(v, prefix=f"{k}.")
            elif isinstance(obj, list):
                for i, item in enumerate(obj):
                    flatten(item, prefix=f"[{i}].")

        flatten(data)
        print(f"  [JSON]  {os.path.basename(filepath)} — {len(chunks)} chunks")
    except Exception as e:
        print(f"  [ERROR] JSON {os.path.basename(filepath)}: {e}")
    return chunks


def read_text(filepath: str) -> list:
    try:
        with open(filepath, "r", encoding="utf-8") as f:
            text = f.read()
        ext = Path(filepath).suffix.lower()
        file_type = "markdown" if ext == ".md" else "text"
        chunks = chunk_text(text, os.path.basename(filepath), file_type)
        print(f"  [TXT]   {os.path.basename(filepath)} — {len(chunks)} chunks")
        return chunks
    except Exception as e:
        print(f"  [ERROR] Text {os.path.basename(filepath)}: {e}")
        return []


def read_html(filepath: str) -> list:
    try:
        with open(filepath, "r", encoding="utf-8") as f:
            soup = BeautifulSoup(f.read(), "html.parser")
        text = soup.get_text(separator="\n")
        chunks = chunk_text(text, os.path.basename(filepath), "html")
        print(f"  [HTML]  {os.path.basename(filepath)} — {len(chunks)} chunks")
        return chunks
    except Exception as e:
        print(f"  [ERROR] HTML {os.path.basename(filepath)}: {e}")
        return []


# =============================================================================
# STEP 3: Load ALL files from your data folder
# =============================================================================

SUPPORTED_FORMATS = {
    ".pdf":  read_pdf,
    ".docx": read_word,
    ".doc":  read_word,
    ".pptx": read_pptx,
    ".ppt":  read_pptx,
    ".xlsx": read_excel,
    ".xls":  read_excel,
    ".csv":  read_csv,
    ".json": read_json,
    ".txt":  read_text,
    ".md":   read_text,
    ".html": read_html,
    ".htm":  read_html,
}


def load_all_files(folder: str) -> list:
    all_chunks = []
    folder_path = Path(folder)

    if not folder_path.exists():
        print(f"Folder '{folder}' not found — creating it...")
        folder_path.mkdir(parents=True)
        print(f"Add your files to: {folder}")
        return []

    files_found = [
        f for f in folder_path.rglob("*")
        if f.is_file() and f.suffix.lower() in SUPPORTED_FORMATS
    ]

    if not files_found:
        print(f"\nNo supported files found in '{folder}'")
        print(f"Supported: {', '.join(sorted(SUPPORTED_FORMATS.keys()))}")
        return []

    print(f"\nFound {len(files_found)} file(s):\n")
    for f in files_found:
        reader = SUPPORTED_FORMATS[f.suffix.lower()]
        chunks = reader(str(f))
        all_chunks.extend(chunks)

    # Summary by file type
    from collections import Counter
    type_counts = Counter(c["type"] for c in all_chunks)
    print(f"\nExtraction summary:")
    for t, count in sorted(type_counts.items()):
        print(f"  {t:<12} {count} chunks")
    print(f"\nTotal: {len(all_chunks)} chunks ready to embed")
    return all_chunks


# =============================================================================
# STEP 4: Embed and store in ChromaDB
# =============================================================================

def embed_and_store(chunks: list, collection, embedding_model):
    if not chunks:
        print("No chunks to embed — add files to my_data/ and type 'reload'")
        return

    print(f"\nEmbedding {len(chunks)} chunks into ChromaDB...")
    ids, embeddings, documents, metadatas = [], [], [], []

    for i, chunk in enumerate(chunks):
        text = chunk["text"]
        embedding = embedding_model.encode(text).tolist()
        ids.append(f"chunk_{i}")
        embeddings.append(embedding)
        documents.append(text)
        metadatas.append({
            "source": chunk.get("source", "unknown"),
            "type":   chunk.get("type", "unknown"),
            "page":   str(chunk.get("page", "")),
            "sheet":  str(chunk.get("sheet", "")),
            "chunk":  str(chunk.get("chunk", i)),
        })
        if (i + 1) % 100 == 0:
            print(f"  {i + 1}/{len(chunks)} embedded...")

    batch_size = 96
    for i in range(0, len(ids), batch_size):
        collection.upsert(
            ids=ids[i:i + batch_size],
            embeddings=embeddings[i:i + batch_size],
            documents=documents[i:i + batch_size],
            metadatas=metadatas[i:i + batch_size]
        )

    print(f"Done — {len(chunks)} chunks stored in ChromaDB")


# =============================================================================
# STEP 5: ask() — semantic search + restricted Gemma
# =============================================================================

SYSTEM_PROMPT = """You are DataOracle, an AI assistant for organizational and data platform knowledge.

Your job is to answer questions using ONLY the context provided below from the user's documents.

IMPORTANT — try hard to answer from the context:
- Even if the context only partially covers the question, extract and share what IS there
- If the context contains a table, list, or rule that answers the question, use it directly
- Quote or reference specific content from the source documents when possible
- Always say which file the answer comes from e.g. "According to modelling_policy.docx..."

You cover topics like:
- Data schemas, CDM tables, columns, SQL queries
- Data pipelines, ETL/ELT, dbt models, Airflow DAGs
- Data lineage, dependencies, and impact analysis
- Company policies, HR guidelines, procedures, and compliance rules
- Data governance, PII classification, and retention policies
- Financial data, metrics, KPIs, and business rules
- Modelling standards and naming conventions
- Any content from the organization's uploaded files

ONLY refuse if the question is completely unrelated to data or the organization
e.g. "what is the capital of France" or "write me a poem" — respond:
"I'm DataOracle — I can only answer questions about your uploaded documents and data platform."

Rules:
- Use ONLY the provided context. Never hallucinate or make up data.
- If context is limited, share what you found and suggest checking the source document directly.
- Be concise and clear. Use bullet points when listing multiple items.

Context from knowledge base:
{context}"""


def ask(question: str, collection, embedding_model):

    # Guard: empty knowledge base
    if collection.count() == 0:
        print("\nDataOracle: No documents indexed yet.")
        print("  → Add your files to the my_data/ folder")
        print("  → Type 'reload' to index them\n")
        return

    # Embed the question
    q_embedding = embedding_model.encode(question).tolist()

    # Semantic search
    results = collection.query(
        query_embeddings=[q_embedding],
        n_results=10,
        include=["documents", "distances", "metadatas"]
    )

    # Guard: no results returned
    if not results["distances"] or not results["distances"][0]:
        print("\nDataOracle: No results found in knowledge base.\n")
        return

    # Show similarity scores
    # print("\nTop matches:")
    # print("─" * 72)
    # for i, (doc, dist, meta) in enumerate(zip(
    #     results["documents"][0],
    #     results["distances"][0],
    #     results["metadatas"][0]
    # )):
        sim = 1 - dist
        bar = "█" * int(sim * 20)
        src = meta.get("source", "?")
        typ = meta.get("type", "?")
        print(f"  #{i+1} [{bar:<20}] {sim:.2f} | {src} ({typ}) | {doc[:40]}...")
    print("─" * 72)

    # Threshold guard
    best = 1 - results["distances"][0][0]
    if best < SIMILARITY_THRESHOLD:
        answer = (
            "I'm DataOracle, your organizational knowledge assistant. "
            "I couldn't find relevant content in your documents for that question. "
            "Please ask something covered in your uploaded files."
        )
        print(f"\nDataOracle: {answer}\n")
        return answer

    # Build context with source labels
    context = "\n\n".join(
        f"[Source: {m.get('source','?')} | Type: {m.get('type','?')}]\n{d}"
        for d, m in zip(results["documents"][0], results["metadatas"][0])
    )

    # Gemma 2b ignores system prompts — inject everything into one user message
    combined_prompt = (
        "Answer the question below using ONLY the document context provided.\n"
        "The context is from internal company documents about data modelling, schemas, pipelines, and policies.\n"
        "Use whatever relevant information exists in the context. Mention which document your answer is from.\n\n"
        "--- CONTEXT ---\n"
        f"{context}\n"
        "--- END CONTEXT ---\n\n"
        f"Question: {question}\n\n"
        "Answer using the context above:"
    )

    response = ollama.chat(
        model=LLM_MODEL,
        messages=[{"role": "user", "content": combined_prompt}]
    )

    answer = response["message"]["content"]
    print(f"\nDataOracle: {answer}\n")
    return answer


# =============================================================================
# MAIN
# =============================================================================

if __name__ == "__main__":

    supported_list = "PDF · Word · PowerPoint · Excel · CSV · JSON · TXT · HTML"

    print("=" * 65)
    print("  DataOracle — Ask Your Documents Anything")
    print(f"  {supported_list}")
    print("=" * 65)

    print("\nLoading embedding model...")
    embedding_model = SentenceTransformer("all-MiniLM-L6-v2")
    print("Embedding model ready\n")

    chroma_client = chromadb.PersistentClient(path=CHROMA_PATH)
    collection = chroma_client.get_or_create_collection(
        name="dataoracle",
        metadata={"hnsw:space": "cosine"}
    )

    if collection.count() == 0:
        print("No knowledge base found — scanning your files...\n")
        chunks = load_all_files(DATA_FOLDER)
        embed_and_store(chunks, collection, embedding_model)
    else:
        print(f"Knowledge base loaded: {collection.count()} chunks indexed")
        print(f"Data folder: {DATA_FOLDER}")
        print("Tip: type 'reload' after adding new files\n")

    print("\n" + "=" * 65)
    print(f"  DataOracle ready!  ({collection.count()} chunks indexed)")
    print("  Commands: 'reload' | 'sources' | 'quit'")
    print("=" * 65 + "\n")

    while True:
        try:
            question = input("You: ").strip()
        except (KeyboardInterrupt, EOFError):
            print("\n\nBye!")
            break

        if not question:
            continue

        if question.lower() in ["quit", "exit", "q", "bye"]:
            print("Bye!")
            break

        # Show all indexed sources
        if question.lower() == "sources":
            all_meta = collection.get(include=["metadatas"])["metadatas"]
            sources = sorted(set(m.get("source", "?") for m in all_meta))
            print(f"\nIndexed files ({len(sources)}):")
            for s in sources:
                print(f"  • {s}")
            print()
            continue

        # Re-index all files
        if question.lower() == "reload":
            print("\nReloading all files...\n")
            chroma_client.delete_collection("dataoracle")
            collection = chroma_client.get_or_create_collection(
                name="dataoracle",
                metadata={"hnsw:space": "cosine"}
            )
            chunks = load_all_files(DATA_FOLDER)
            embed_and_store(chunks, collection, embedding_model)
            print(f"\nDone — {collection.count()} chunks indexed\n")
            continue

        ask(question, collection, embedding_model)