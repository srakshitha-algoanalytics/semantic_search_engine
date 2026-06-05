import argparse
import json
from pathlib import Path
from typing import List


def clean_text(text: str) -> str:
    return " ".join((text or "").split())


def extract_doc_pages(doc_path: Path) -> List[dict]:
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError("pywin32 is not installed. Install dependencies from requirements.txt.") from exc

    wd_go_to_page = 1
    wd_go_to_absolute = 1

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    try:
        document = word.Documents.Open(str(doc_path.resolve()), ReadOnly=True)
        try:
            total_pages = document.ComputeStatistics(2)
            pages: List[dict] = []

            for page_number in range(1, total_pages + 1):
                start = document.GoTo(What=wd_go_to_page, Which=wd_go_to_absolute, Count=page_number).Start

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

                text = clean_text(document.Range(Start=start, End=end).Text)
                if text:
                    pages.append(
                        {
                            "doc_name": doc_path.name,
                            "doc_path": str(doc_path),
                            "page_number": page_number,
                            "text": text,
                        }
                    )

            return pages
        finally:
            document.Close(False)
    finally:
        word.Quit()


def extract_pdf_pages(pdf_path: Path) -> List[dict]:
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError as exc:
        raise RuntimeError("pypdf is not installed. Install dependencies from requirements.txt.") from exc

    reader = PdfReader(str(pdf_path))
    pages: List[dict] = []
    for page_number, page in enumerate(reader.pages, start=1):
        text = clean_text(page.extract_text() or "")
        if text:
            pages.append(
                {
                    "doc_name": pdf_path.name,
                    "doc_path": str(pdf_path),
                    "page_number": page_number,
                    "text": text,
                }
            )
    return pages


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract page text from one .doc or .pdf file")
    parser.add_argument("--file", required=False, type=Path)
    parser.add_argument("--doc", required=False, type=Path, help="Backward-compatible alias for --file")
    args = parser.parse_args()

    file_path = args.file or args.doc
    if file_path is None:
        raise ValueError("A file path must be provided with --file or --doc")

    suffix = file_path.suffix.lower()
    if suffix == ".doc":
        pages = extract_doc_pages(file_path)
    elif suffix == ".pdf":
        pages = extract_pdf_pages(file_path)
    else:
        raise RuntimeError(f"Unsupported file type: {file_path.suffix}")

    print(json.dumps(pages, ensure_ascii=True))


if __name__ == "__main__":
    main()
