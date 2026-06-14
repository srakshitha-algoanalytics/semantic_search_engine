import argparse
import json
import subprocess
import sys
from pathlib import Path
from typing import List

from semantic_search import PageRecord, SemanticSearchEngine


def extract_pages_for_doc(doc_path: Path, timeout_seconds: int) -> List[PageRecord]:
    """
    Extract page records from one document in a subprocess.

    Args:
        doc_path (Path): Path to the document to extract.
        timeout_seconds (int): Maximum extraction time in seconds.

    Returns:
        List[PageRecord]: Extracted page-level records.

    Raises:
        RuntimeError: If extraction times out or the subprocess fails.
    """
    command = [
        sys.executable,
        str(Path(__file__).with_name("doc_page_extractor.py")),
        "--file",
        str(doc_path),
    ]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, timeout=timeout_seconds)
    except subprocess.TimeoutExpired:
        raise RuntimeError(f"timed out after {timeout_seconds}s")
    if completed.returncode != 0:
        message = completed.stderr.strip() or completed.stdout.strip() or "unknown extractor error"
        raise RuntimeError(message)

    payload = json.loads(completed.stdout)
    return [PageRecord(**item) for item in payload]


def extract_pages_for_doc_with_retry(
    doc_path: Path,
    timeout_seconds: int,
    retry_timeout_seconds: int,
) -> List[PageRecord]:
    """
    Extract document pages and retry once with a longer timeout.

    Args:
        doc_path (Path): Path to the document to extract.
        timeout_seconds (int): Timeout for the first extraction attempt.
        retry_timeout_seconds (int): Timeout for the retry attempt.

    Returns:
        List[PageRecord]: Extracted page-level records.

    Raises:
        Exception: Re-raises the extraction error when retrying is disabled
            or the retry also fails.
    """
    try:
        return extract_pages_for_doc(doc_path, timeout_seconds)
    except Exception as first_error:
        if retry_timeout_seconds <= timeout_seconds:
            raise first_error

        print(f"RETRY|{doc_path.name}|{retry_timeout_seconds}", flush=True)
        return extract_pages_for_doc(doc_path, retry_timeout_seconds)


def main() -> None:
    """
    Build and save the page-level semantic index from command-line arguments.

    Returns:
        None

    Raises:
        FileNotFoundError: If the document directory has no supported files.
        RuntimeError: If no page content can be extracted.
    """
    parser = argparse.ArgumentParser(description="Build a semantic index for Word documents")
    parser.add_argument("--docs-dir", required=True, type=Path)
    parser.add_argument("--index-file", required=True, type=Path)
    parser.add_argument("--timeout-seconds", default=180, type=int)
    parser.add_argument("--retry-timeout-seconds", default=600, type=int)
    args = parser.parse_args()

    doc_files = SemanticSearchEngine.collect_indexable_files(args.docs_dir)
    if not doc_files:
        raise FileNotFoundError(f"No supported .doc or .pdf files found in '{args.docs_dir}'.")

    records: List[PageRecord] = []
    total_docs = len(doc_files)

    for doc_index, doc_file in enumerate(doc_files, start=1):
        print(f"INDEXING|{doc_index}|{total_docs}|{doc_file.name}", flush=True)
        try:
            page_records = extract_pages_for_doc_with_retry(
                doc_file,
                args.timeout_seconds,
                args.retry_timeout_seconds,
            )
            records.extend(page_records)
            print(f"DONE|{doc_file.name}|{len(page_records)}", flush=True)
        except Exception as exc:
            print(f"SKIP|{doc_file.name}|{exc}", flush=True)

    if not records:
        raise RuntimeError("No page content was indexed. Please verify document access.")

    engine = SemanticSearchEngine()
    engine.records = records
    corpus = [record.text for record in records]
    engine.embeddings = engine.model.encode(corpus, normalize_embeddings=True)
    engine.index_metadata = {
        "index_schema_version": SemanticSearchEngine.INDEX_SCHEMA_VERSION,
        "source_docs_dir": str(args.docs_dir.resolve()),
        "document_manifest": SemanticSearchEngine.build_document_manifest(doc_files),
    }
    engine.save_index(args.index_file)
    print(f"SAVED|{args.index_file}", flush=True)


if __name__ == "__main__":
    main()
