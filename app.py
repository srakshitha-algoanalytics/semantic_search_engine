import os
import re
import subprocess
import sys
from pathlib import Path

import numpy as np
import streamlit as st
from sklearn.feature_extraction.text import TfidfVectorizer

os.environ.setdefault("TRANSFORMERS_NO_TF", "1")
os.environ.setdefault("TRANSFORMERS_NO_FLAX", "1")

from semantic_search import SemanticSearchEngine

TOP_K_RESULTS = 5
TFIDF_CANDIDATES = 20
TFIDF_WEIGHT = 0.3
EMBEDDING_WEIGHT = 0.7


st.set_page_config(page_title="Semantic Document Search", page_icon="🔎", layout="wide")

st.title("Hybrid Search for Word Documents and PDFs")
st.caption("Search your files and show the top 5 matched page previews.")


@st.cache_resource
def get_engine() -> SemanticSearchEngine:
    """
    Create and cache the semantic search engine.

    Returns:
        SemanticSearchEngine: Shared search engine instance.
    """
    return SemanticSearchEngine()


@st.cache_data(show_spinner=False)
def render_pdf_page(doc_path: str, page_number: int, zoom: float = 2.0) -> bytes:
    """
    Render one PDF page as PNG image data.

    Args:
        doc_path (str): Path to the PDF document.
        page_number (int): One-based page number to render.
        zoom (float): Rendering scale factor.

    Returns:
        bytes: PNG image data for the requested page.
    """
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
    """
    Display one ranked search result and its PDF preview.

    Args:
        item (dict): Search result containing scores and page metadata.

    Returns:
        None
    """
    with st.container(border=True):
        st.markdown(f"### #{item['rank']} | final score: {item['score']:.4f}")
        st.write(f"TF-IDF score: {item['tfidf_score']:.4f}")
        st.write(f"Embedding score: {item['embedding_score']:.4f}")
        if item.get("exact_code_match"):
            st.write("Exact document-code match: Yes")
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
    """
    Build and cache the TF-IDF index for the current page corpus.

    Args:
        index_key (tuple): Cache key identifying the loaded document index.
        corpus (tuple[str, ...]): Text extracted from searchable pages.

    Returns:
        tuple: Fitted vectorizer and sparse TF-IDF matrix.
    """
    vectorizer = TfidfVectorizer(stop_words="english")
    tfidf_matrix = vectorizer.fit_transform(corpus)
    return vectorizer, tfidf_matrix


def normalize_document_code(value: str) -> str:
    """
    Normalize a document code for punctuation-insensitive comparison.

    Args:
        value (str): Document code or page text.

    Returns:
        str: Lowercase alphanumeric representation of the value.
    """
    return re.sub(r"[^a-z0-9]+", "", value.lower())


def looks_like_document_code(query: str) -> bool:
    """
    Determine whether a query resembles a structured document code.

    Args:
        query (str): User-entered search query.

    Returns:
        bool: True when the query contains digits and code separators.
    """
    normalized = normalize_document_code(query)
    return bool(
        normalized
        and any(char.isdigit() for char in normalized)
        and any(separator in query for separator in ("/", "\\", "-", "&"))
    )


def count_content_words(text: str) -> int:
    """
    Count extracted words to estimate how much content a page contains.

    Args:
        text (str): Extracted page text.

    Returns:
        int: Number of whitespace-separated words in the page text.
    """
    return len(text.split())


def search_with_hybrid_similarity(
    engine: SemanticSearchEngine,
    query: str,
    top_k: int = TOP_K_RESULTS,
    candidate_k: int = TFIDF_CANDIDATES,
) -> list[dict]:
    """
    Search pages using TF-IDF retrieval and semantic re-ranking.

    Exact document-code matches are included in the candidate set. When
    multiple pages contain the same code, pages with more content are
    prioritized without changing the calculated hybrid score.

    Args:
        engine (SemanticSearchEngine): Loaded page records and embeddings.
        query (str): User-entered search query.
        top_k (int): Number of final results to return.
        candidate_k (int): Number of initial TF-IDF candidates to re-rank.

    Returns:
        list[dict]: Ranked page results with component and final scores.

    Raises:
        RuntimeError: If the search index is empty.
    """
    if engine.embeddings is None or not engine.records:
        raise RuntimeError("Index is empty. Build or load an index first.")

    filtered_items = [
        (idx, record)
        for idx, record in enumerate(engine.records)
        if record.text
        and record.page_number != 1
        and not engine.is_toc_page(record.text)
    ]
    records = [record for _, record in filtered_items]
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
    tfidf_scores = (tfidf_matrix @ query_vector.T).toarray().ravel()
    tfidf_candidate_indices = tfidf_scores.argsort()[::-1][: min(candidate_k, len(records))]

    exact_match_indices: list[int] = []
    normalized_query_code = normalize_document_code(query) if looks_like_document_code(query) else ""
    if normalized_query_code:
        exact_match_indices = [
            idx
            for idx, record in enumerate(records)
            if normalized_query_code in normalize_document_code(record.text)
        ]

    candidate_indices = np.array(
        list(dict.fromkeys([*exact_match_indices, *tfidf_candidate_indices])),
        dtype=int,
    )

    source_record_indices = [filtered_items[idx][0] for idx in candidate_indices]
    candidate_embeddings = engine.embeddings[source_record_indices]
    query_embedding = engine.model.encode([query], normalize_embeddings=True)[0]
    embedding_scores = candidate_embeddings @ query_embedding

    candidate_tfidf_scores = tfidf_scores[candidate_indices]
    final_scores = (
        TFIDF_WEIGHT * candidate_tfidf_scores
        + EMBEDDING_WEIGHT * embedding_scores
    )
    exact_match_mask = np.array(
        [idx in exact_match_indices for idx in candidate_indices],
        dtype=bool,
    )
    candidate_content_lengths = np.array(
        [count_content_words(records[idx].text) for idx in candidate_indices],
        dtype=int,
    )
    reranked_candidate_positions = sorted(
        range(len(final_scores)),
        key=lambda position: (
            -int(exact_match_mask[position]),
            -int(candidate_content_lengths[position])
            if exact_match_mask[position]
            else 0,
            -float(final_scores[position]),
            records[candidate_indices[position]].doc_name.lower(),
            records[candidate_indices[position]].page_number,
        ),
    )

    results = []
    for candidate_position in reranked_candidate_positions[: min(top_k, len(candidate_indices))]:
        idx = candidate_indices[candidate_position]
        record = records[idx]
        results.append(
            {
                "rank": len(results) + 1,
                "score": float(final_scores[candidate_position]),
                "tfidf_score": float(candidate_tfidf_scores[candidate_position]),
                "embedding_score": float(embedding_scores[candidate_position]),
                "exact_code_match": bool(exact_match_mask[candidate_position]),
                "content_word_count": int(candidate_content_lengths[candidate_position]),
                "document": record.doc_name,
                "doc_path": record.doc_path,
                "page": record.page_number,
                "page_text": record.text,
                "method": "Hybrid TF-IDF + semantic",
            }
        )
    return results


def ensure_index(engine: SemanticSearchEngine, docs_dir: Path, index_file: Path) -> None:
    """
    Load a current index or rebuild it when source documents change.

    Args:
        engine (SemanticSearchEngine): Search engine to prepare.
        docs_dir (Path): Directory containing source documents.
        index_file (Path): Saved index file path.

    Returns:
        None
    """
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


def main() -> None:
    """
    Run the Streamlit search interface.

    Returns:
        None
    """
    engine = get_engine()
    docs_dir = Path("documents/pdf_docs")
    index_file = Path("semantic_index.pkl")

    ensure_index(engine, docs_dir=docs_dir, index_file=index_file)

    query = st.text_input(
        "Enter your search",
        placeholder="e.g., incident reporting procedure",
    )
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
                results = search_with_hybrid_similarity(
                    engine,
                    query=query,
                    top_k=TOP_K_RESULTS,
                )
                st.session_state["last_results"] = results
                st.success(f"Found {len(results)} relevant page(s)")
            except Exception as exc:
                st.error(f"Search failed: {exc}")

    results = st.session_state.get("last_results", [])
    for item in results:
        render_result_card(item)
        st.divider()


main()
