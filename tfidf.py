import os
import subprocess
import sys
from pathlib import Path

import streamlit as st
from sklearn.feature_extraction.text import TfidfVectorizer

os.environ.setdefault("TRANSFORMERS_NO_TF", "1")
os.environ.setdefault("TRANSFORMERS_NO_FLAX", "1")

from semantic_search import SemanticSearchEngine

TOP_K_RESULTS = 5


st.set_page_config(page_title="Semantic Document Search", page_icon="🔎", layout="wide")

st.title("TF-IDF Search for Word Documents and PDFs")
st.caption("Search your files and show the top 5 matched page previews.")


@st.cache_resource
def get_engine() -> SemanticSearchEngine:
    return SemanticSearchEngine()


@st.cache_data(show_spinner=False)
def render_pdf_page(doc_path: str, page_number: int, zoom: float = 2.0) -> bytes:
    import fitz  # PyMuPDF

    pdf_path = Path(doc_path)
    document = fitz.open(str(pdf_path))
    try:
        page = document.load_page(page_number - 1)
        matrix = fitz.Matrix(zoom, zoom)
        pixmap = page.get_pixmap(matrix=matrix, alpha=False)
        return pixmap.tobytes("png")
    finally:
        document.close()


def render_result_card(item: dict) -> None:
    with st.container(border=True):
        st.markdown(f"### #{item['rank']} | TF-IDF score: {item['score']:.4f}")
        st.write(f"Document: {item['document']}")
        st.write(f"Page: {item['page']}")
        doc_path = item.get("doc_path")
        if doc_path and Path(doc_path).suffix.lower() == ".pdf" and Path(doc_path).exists():
            try:
                st.image(
                    render_pdf_page(doc_path, int(item["page"])),
                )
            except Exception as exc:
                st.warning(f"Preview unavailable: {exc}")


@st.cache_resource(show_spinner=False)
def get_tfidf_index(index_key: tuple, corpus: tuple[str, ...]):
    vectorizer = TfidfVectorizer(stop_words="english")
    tfidf_matrix = vectorizer.fit_transform(corpus)
    return vectorizer, tfidf_matrix


def search_with_tfidf(
    engine: SemanticSearchEngine,
    query: str,
    top_k: int = TOP_K_RESULTS,
) -> list[dict]:
    if not engine.records:
        raise RuntimeError("Index is empty. Build or load an index first.")

    records = [
        record
        for record in engine.records
        if record.text
        and record.page_number != 1
        and not engine.is_toc_page(record.text)
    ]
    if not records:
        return []

    corpus = tuple(record.text for record in records)
    index_key = (
        engine.index_metadata.get("created_at") if engine.index_metadata else None,
        len(corpus),
        tuple((record.doc_path, record.page_number) for record in records),
    )
    vectorizer, tfidf_matrix = get_tfidf_index(index_key, corpus)
    query_vector = vectorizer.transform([query])
    scores = (tfidf_matrix @ query_vector.T).toarray().ravel()
    ranked_indices = scores.argsort()[::-1]

    results = []
    for idx in ranked_indices[: min(top_k, len(records))]:
        record = records[idx]
        results.append(
            {
                "rank": len(results) + 1,
                "score": float(scores[idx]),
                "document": record.doc_name,
                "doc_path": record.doc_path,
                "page": record.page_number,
                "page_text": record.text,
                "method": "TF-IDF",
            }
        )
    return results


def ensure_index(engine: SemanticSearchEngine, docs_dir: Path, index_file: Path) -> None:
    current_key = (
        str(docs_dir.resolve()),
        str(index_file.resolve()),
        SemanticSearchEngine.INDEX_SCHEMA_VERSION,
    )

    if st.session_state.get("prepared_key") == current_key and st.session_state.get("index_ready"):
        return

    st.session_state["prepared_key"] = current_key
    st.session_state["index_ready"] = False

    if index_file.exists() and SemanticSearchEngine.is_index_current(index_file, docs_dir):
        engine.load_index(index_file=index_file)
        st.session_state["index_ready"] = True
        return

    worker_script = Path(__file__).with_name("build_index_worker.py")
    command = [
        sys.executable,
        str(worker_script),
        "--docs-dir",
        str(docs_dir),
        "--index-file",
        str(index_file),
        "--timeout-seconds",
        "60",
        "--retry-timeout-seconds",
        "300",
    ]
    subprocess.run(command, check=True)
    engine.load_index(index_file=index_file)
    st.session_state["index_ready"] = True


engine = get_engine()
docs_dir = Path("documents/pdf_docs")
index_file = Path("semantic_index.pkl")

ensure_index(engine, docs_dir=docs_dir, index_file=index_file)

query = st.text_input("Enter your search", placeholder="e.g., incident reporting procedure")
st.caption(f"Showing {TOP_K_RESULTS} results per search.")

col_search, col_clear = st.columns([1, 1])
search_clicked = col_search.button("Search", type="primary", use_container_width=True)
clear_clicked = col_clear.button("Clear Results", use_container_width=True)

if clear_clicked:
    st.session_state.pop("last_results", None)
    st.rerun()

if search_clicked:
    if not query.strip():
        st.warning("Please enter a search term.")
    else:
        try:
            ensure_index(engine, docs_dir=docs_dir, index_file=index_file)
            results = search_with_tfidf(engine, query=query, top_k=TOP_K_RESULTS)
            st.session_state["last_results"] = results
            st.success(f"Found {len(results)} relevant page(s)")
        except Exception as exc:
            st.error(f"Search failed: {exc}")

results = st.session_state.get("last_results", [])
if results:
    for item in results:
        render_result_card(item)
        st.divider()
