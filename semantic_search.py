import argparse
import json
import os
import pickle
from datetime import datetime, timezone
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Callable, List, Optional

import numpy as np # type: ignore

# Force transformers to skip TensorFlow/Flax backends to avoid protobuf conflicts.
os.environ.setdefault("TRANSFORMERS_NO_TF", "1")
os.environ.setdefault("TRANSFORMERS_NO_FLAX", "1")

from sentence_transformers import SentenceTransformer # type: ignore

SUPPORTED_EXTENSIONS = (".doc", ".pdf")
INDEX_SCHEMA_VERSION = 3


TOC_HINTS = (
    "table of contents",
    "table of content",
)


@dataclass
class PageRecord:
    doc_name: str
    doc_path: str
    page_number: int
    text: str


class SemanticSearchEngine:
    INDEX_SCHEMA_VERSION = INDEX_SCHEMA_VERSION

    def __init__(self, model_name: str = "all-MiniLM-L6-v2"):
        """
        Initialize the search engine and sentence-transformer model.

        Args:
            model_name (str): Sentence-transformer model identifier.
        """
        self.model_name = model_name
        self.model = SentenceTransformer(model_name)
        self.records: List[PageRecord] = []
        self.embeddings: np.ndarray | None = None
        self.index_metadata: dict | None = None

    @staticmethod
    def collect_indexable_files(docs_dir: Path) -> List[Path]:
        """
        Collect supported document files from a directory.

        Args:
            docs_dir (Path): Directory containing source documents.

        Returns:
            List[Path]: Sorted supported document paths.
        """
        return [
            item
            for item in sorted(docs_dir.iterdir())
            if item.is_file() and item.suffix.lower() in SUPPORTED_EXTENSIONS
        ]

    @staticmethod
    def build_document_manifest(files: List[Path]) -> List[dict]:
        """
        Build metadata used to detect source-document changes.

        Args:
            files (List[Path]): Documents included in the index.

        Returns:
            List[dict]: File names, paths, sizes, timestamps, and extensions.
        """
        manifest = []
        for doc_file in files:
            stat = doc_file.stat()
            manifest.append(
                {
                    "name": doc_file.name,
                    "path": str(doc_file.resolve()),
                    "size": stat.st_size,
                    "mtime_ns": stat.st_mtime_ns,
                    "extension": doc_file.suffix.lower(),
                }
            )
        return manifest

    @staticmethod
    def is_toc_page(text: str) -> bool:
        """
        Determine whether page text represents a table of contents.

        Args:
            text (str): Extracted page text.

        Returns:
            bool: True when the page contains a table-of-contents heading.
        """
        normalized = " ".join(text.lower().split())
        if not normalized:
            return False

        return any(hint in normalized for hint in TOC_HINTS)

    @staticmethod
    def load_index_metadata(index_file: Path) -> dict:
        """
        Load metadata from a saved index file.

        Args:
            index_file (Path): Pickled index path.

        Returns:
            dict: Saved index metadata.
        """
        with index_file.open("rb") as f:
            payload = pickle.load(f)
        return payload.get("metadata", {})

    @staticmethod
    def _extract_pages_from_doc_via_word(doc_path: Path) -> List[PageRecord]:
        """
        Extract true page boundaries from a Word document using COM.

        Args:
            doc_path (Path): Path to the legacy Word document.

        Returns:
            List[PageRecord]: Searchable non-TOC page records.

        Raises:
            RuntimeError: If Word automation support is unavailable.
        """
        # Uses Microsoft Word COM to get true page boundaries from legacy .doc files.
        try:
            import win32com.client  # type: ignore
        except ImportError as exc:
            raise RuntimeError(
                "pywin32 is not installed. Install dependencies from requirements.txt."
            ) from exc

        wd_go_to_page = 1
        wd_go_to_absolute = 1

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        try:
            document = word.Documents.Open(str(doc_path.resolve()), ReadOnly=True)
            try:
                total_pages = document.ComputeStatistics(2)
                records: List[PageRecord] = []

                for page_number in range(1, total_pages + 1):
                    start = document.GoTo(
                        What=wd_go_to_page, Which=wd_go_to_absolute, Count=page_number
                    ).Start

                    if page_number < total_pages:
                        end = (
                            document.GoTo(
                                What=wd_go_to_page,
                                Which=wd_go_to_absolute,
                                Count=page_number + 1,
                            ).Start
                            - 1
                        )
                    else:
                        end = document.Content.End

                    text = document.Range(Start=start, End=end).Text
                    clean_text = " ".join(text.split())
                    if clean_text and not SemanticSearchEngine.is_toc_page(clean_text):
                        records.append(
                            PageRecord(
                                doc_name=doc_path.name,
                                doc_path=str(doc_path),
                                page_number=page_number,
                                text=clean_text,
                            )
                        )

                return records
            finally:
                document.Close(False)
        finally:
            word.Quit()

    @staticmethod
    def _extract_pages_from_pdf(pdf_path: Path) -> List[PageRecord]:
        """
        Extract searchable page records from a PDF document.

        Args:
            pdf_path (Path): Path to the PDF file.

        Returns:
            List[PageRecord]: Searchable non-TOC page records.

        Raises:
            RuntimeError: If the PDF extraction dependency is unavailable.
        """
        try:
            from pypdf import PdfReader  # type: ignore
        except ImportError as exc:
            raise RuntimeError("pypdf is not installed. Install dependencies from requirements.txt.") from exc

        reader = PdfReader(str(pdf_path))
        records: List[PageRecord] = []
        for page_number, page in enumerate(reader.pages, start=1):
            text = page.extract_text() or ""
            clean_text = " ".join(text.split())
            if clean_text and not SemanticSearchEngine.is_toc_page(clean_text):
                records.append(
                    PageRecord(
                        doc_name=pdf_path.name,
                        doc_path=str(pdf_path),
                        page_number=page_number,
                        text=clean_text,
                    )
                )
        return records

    @staticmethod
    def extract_pages_from_file(file_path: Path) -> List[PageRecord]:
        """
        Extract page records using the handler for the file extension.

        Args:
            file_path (Path): Path to a supported document.

        Returns:
            List[PageRecord]: Extracted page-level records.

        Raises:
            RuntimeError: If the file extension is unsupported.
        """
        suffix = file_path.suffix.lower()
        if suffix == ".doc":
            return SemanticSearchEngine._extract_pages_from_doc_via_word(file_path)
        if suffix == ".pdf":
            return SemanticSearchEngine._extract_pages_from_pdf(file_path)
        raise RuntimeError(f"Unsupported file type: {file_path.suffix}")

    def build_index(
        self,
        docs_dir: Path,
        progress_callback: Optional[Callable[[int, int, str], None]] = None,
    ) -> None:
        """
        Extract documents and generate normalized page embeddings.

        Args:
            docs_dir (Path): Directory containing source documents.
            progress_callback (Optional[Callable]): Optional indexing progress
                callback receiving current count, total count, and status text.

        Returns:
            None

        Raises:
            FileNotFoundError: If no supported documents are found.
            RuntimeError: If no searchable page content is extracted.
        """
        doc_files = self.collect_indexable_files(docs_dir)
        if not doc_files:
            raise FileNotFoundError(
                f"No supported .doc or .pdf files found in '{docs_dir}'."
            )

        all_records: List[PageRecord] = []
        total_docs = len(doc_files)
        for doc_index, doc_file in enumerate(doc_files, start=1):
            print(f"Indexing: {doc_file.name}")
            if progress_callback:
                progress_callback(doc_index, total_docs, f"Indexing {doc_file.name}")
            try:
                page_records = self.extract_pages_from_file(doc_file)
                all_records.extend(page_records)
                print(f"  Added {len(page_records)} pages")
            except Exception as exc:
                print(f"  Failed to index {doc_file.name}: {exc}")
                if progress_callback:
                    progress_callback(doc_index, total_docs, f"Skipped {doc_file.name}: {exc}")

        if not all_records:
            raise RuntimeError("No page content was indexed. Please verify document access.")

        self.records = all_records
        corpus = [record.text for record in all_records]
        self.embeddings = self.model.encode(corpus, normalize_embeddings=True)
        self.index_metadata = {
            "index_schema_version": INDEX_SCHEMA_VERSION,
            "source_docs_dir": str(docs_dir.resolve()),
            "created_at": datetime.now(timezone.utc).isoformat(),
            "document_manifest": self.build_document_manifest(doc_files),
        }
        print(f"Indexed {len(self.records)} pages from {len(doc_files)} documents.")

    def save_index(self, index_file: Path) -> None:
        """
        Save records, embeddings, and metadata to disk.

        Args:
            index_file (Path): Destination pickle file.

        Returns:
            None

        Raises:
            RuntimeError: If no in-memory index is available.
        """
        if self.embeddings is None or not self.records:
            raise RuntimeError("No in-memory index to save. Run build-index first.")

        payload = {
            "model_name": self.model_name,
            "records": [asdict(record) for record in self.records],
            "embeddings": self.embeddings,
            "metadata": self.index_metadata or {},
        }
        with index_file.open("wb") as f:
            pickle.dump(payload, f)

    def load_index(self, index_file: Path) -> None:
        """
        Load records, embeddings, metadata, and model configuration.

        Args:
            index_file (Path): Saved pickle index path.

        Returns:
            None
        """
        with index_file.open("rb") as f:
            payload = pickle.load(f)

        self.model_name = payload["model_name"]
        self.model = SentenceTransformer(self.model_name)

        self.records = [PageRecord(**item) for item in payload["records"]]
        self.embeddings = payload["embeddings"]
        self.index_metadata = payload.get("metadata", {})

    @staticmethod
    def is_index_current(index_file: Path, docs_dir: Path, glob_pattern: str = "*.doc") -> bool:
        """
        Check whether an index matches the current source documents.

        Args:
            index_file (Path): Saved index path.
            docs_dir (Path): Directory containing source documents.
            glob_pattern (str): Retained compatibility argument.

        Returns:
            bool: True when schema, directory, and file manifest match.
        """
        if not index_file.exists():
            return False

        try:
            metadata = SemanticSearchEngine.load_index_metadata(index_file)
        except Exception:
            return False

        expected_manifest = SemanticSearchEngine.build_document_manifest(
            SemanticSearchEngine.collect_indexable_files(docs_dir)
        )
        return (
            metadata.get("index_schema_version") == INDEX_SCHEMA_VERSION
            and metadata.get("source_docs_dir") == str(docs_dir.resolve())
            and metadata.get("document_manifest") == expected_manifest
        )

    def search(self, query: str, top_k: int = 3) -> List[dict]:
        """
        Rank indexed pages by semantic embedding similarity.

        Args:
            query (str): Search query.
            top_k (int): Maximum number of results to return.

        Returns:
            List[dict]: Ranked page results and similarity scores.

        Raises:
            RuntimeError: If the index has not been built or loaded.
        """
        if self.embeddings is None or not self.records:
            raise RuntimeError("Index is empty. Build or load an index first.")

        query_vec = self.model.encode([query], normalize_embeddings=True)[0]
        scores = self.embeddings @ query_vec

        ranked_indices = np.argsort(scores)[::-1]

        results = []
        for idx in ranked_indices:
            record = self.records[idx]
            if record.page_number == 1 or self.is_toc_page(record.text):
                continue
            results.append(
                {
                    "rank": len(results) + 1,
                    "score": float(scores[idx]),
                    "document": record.doc_name,
                    "doc_path": record.doc_path,
                    "page": record.page_number,
                    "page_text": record.text,
                }
            )
            if len(results) >= min(top_k, len(self.records)):
                break
        return results


def parse_args() -> argparse.Namespace:
    """
    Parse command-line arguments for index building and search.

    Returns:
        argparse.Namespace: Parsed command and options.
    """
    parser = argparse.ArgumentParser(
        description="Semantic page-level search over .doc and .pdf files using sentence embeddings."
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    build_parser = subparsers.add_parser("build-index", help="Build and save page index")
    build_parser.add_argument("--docs-dir", type=Path, default=Path("."))
    build_parser.add_argument("--index-file", type=Path, default=Path("semantic_index.pkl"))

    search_parser = subparsers.add_parser("search", help="Search top-k relevant pages")
    search_parser.add_argument("--query", required=True, type=str)
    search_parser.add_argument("--top-k", type=int, default=3)
    search_parser.add_argument("--index-file", type=Path, default=Path("semantic_index.pkl"))
    search_parser.add_argument(
        "--json",
        action="store_true",
        help="Print JSON output instead of pretty text",
    )

    return parser.parse_args()


def main() -> None:
    """
    Run the requested command-line indexing or search operation.

    Returns:
        None

    Raises:
        FileNotFoundError: If a requested search index does not exist.
    """
    args = parse_args()
    engine = SemanticSearchEngine()

    if args.command == "build-index":
        engine.build_index(args.docs_dir)
        engine.save_index(args.index_file)
        print(f"Saved index: {args.index_file}")
        return

    if args.command == "search":
        if not args.index_file.exists():
            raise FileNotFoundError(
                f"Index file '{args.index_file}' not found. Run build-index first."
            )

        engine.load_index(args.index_file)
        results = engine.search(query=args.query, top_k=args.top_k)

        if args.json:
            print(json.dumps(results, indent=2))
        else:
            print(f"\nQuery: {args.query}\n")
            for item in results:
                print(f"#{item['rank']} | score={item['score']:.4f}")
                print(f"  Document: {item['document']}")
                print(f"  Page: {item['page']}")
                print(f"  Snippet: {item['snippet']}\n")


if __name__ == "__main__":
    main()
