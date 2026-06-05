# Semantic Search Engine for Word Documents

This project builds a page-level semantic index for `.doc` and `.pdf` files and returns top relevant pages for a query.

## What it does

- Reads each `.doc` and `.pdf` document in the folder.
- Extracts text page-by-page using Microsoft Word automation for `.doc` files and `pypdf` for `.pdf` files.
- Creates semantic embeddings for each page.
- On search, returns top 3 matching pages with:
  - document name
  - page number
  - relevance score
  - short snippet

## Prerequisites

- Windows
- Microsoft Word installed (required for legacy `.doc` page extraction)
- Python 3.10+

## Setup

```powershell
pip install -r requirements.txt
```

## Build the index

```powershell
python semantic_search.py build-index --docs-dir . --pattern "*.doc" --index-file semantic_index.pkl
```

## Search

```powershell
python semantic_search.py search --query "fire safety audit checklist" --top-k 3 --index-file semantic_index.pkl
```

## Streamlit frontend

Run the UI:

```powershell
streamlit run streamlit_app.py
```

In the app:

- The app automatically builds the index in the backend the first time it runs.
- On later runs, it loads the saved index instead of rebuilding it.
- Enter a query and click Search.
- You will get the full page content for the most relevant pages, along with document name and page number.
- Slow documents get one automatic retry with a longer timeout before they are skipped.
- Any skipped files are printed in the terminal for debugging.

The active document folder is `documents/pdf_docs`.

Helper scripts:

- `doc_page_extractor.py` extracts pages from one `.doc` file.
- `build_index_worker.py` builds and saves the index for the folder.

If you change the document folder or the documents themselves, the app will detect that and rebuild the index automatically.

Optional JSON output:

```powershell
python semantic_search.py search --query "incident reporting process" --top-k 3 --index-file semantic_index.pkl --json
```

## Output example

- Rank 1: `DPM EOHS Practicess  Maintenance.doc`, page 4
- Rank 2: `EOHS CPM.doc`, page 2
- Rank 3: `DPM EOHS Practicess  Quality.doc`, page 7

This gives users exactly where the content is found: document + page.
