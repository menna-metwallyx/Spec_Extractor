# Spec Extractor: Product Spec PDFs to Excel Tracker

A Python tool that reads a folder of product specification PDFs (ceramic sanitaryware BOM / spec sheets), pulls the key fields from **page 1** of each file, and writes them into one formatted Excel tracker.

It replaces opening every PDF by hand to copy the document number, article codes and latest revision.

## What it extracts

| Column | Source | Notes |
|---|---|---|
| **Document No.** | Page 1 signature table (`Written by / Revised by / Released / Document No. / Issue No.`) | Falls back to a "Doc no." line in the text, then to the number in the file name, e.g. `(8399).pdf` |
| **Issue No.** | Same table, `Issue No.` column | |
| **PDF Name** | File name | |
| **Folder** | Parent folder of the PDF | Useful when PDFs are split into sub-folders |
| **Article Code** | `Article number` field plus any page-1 table cell | **FS codes only** (`FS` + 4 or more letters/digits). Several codes are stacked in one cell, one per line |
| **Article Count** | Number of FS codes found | |
| **Last Revision** | Revision rows `R0, R1, R2…` | No revision rows or only `R0` gives `New`, otherwise the highest `R` |
| **Revision Text** | Text beside the highest revision | |
| *Piece/Pallet 1, 2* (optional) | `NN Pieces/Pallet` on page 2 onward | Off by default |

Files where something could not be found (`UNKNOWN` / `ERROR` article code, empty document number or revision) are listed at the end as **Needs review**.

## Excel output

- One row per PDF, with all FS codes in a single wrapped cell (or one row per code, see Options)
- Set column widths, Wrap Text on `Article Code` and `Revision Text`
- Frozen header row and AutoFilter
- If the output file is open in Excel, it saves as `Specs_Tracker_1.xlsx`, `_2`, … instead of failing

## Setup

```bash
git clone https://github.com/<your-username>/spec-extractor.git
cd spec-extractor
pip install -r requirements.txt
```

Requires Python 3.9+.

## Usage

### Command line

```bash
# default: reads ./pdfs, writes ./Specs_Tracker.xlsx
python spec_extractor.py

# custom folders
python spec_extractor.py -s "C:\path\to\BOM" -o "C:\path\to\Specs_Tracker.xlsx"

# one row per article code
python spec_extractor.py --separate-rows

# also extract Pieces/Pallet
python spec_extractor.py --pieces
```

### Jupyter notebook

Open `spec_extractor.ipynb`, set `SOURCE_FOLDER` and `OUTPUT_FILE` in the SETTINGS block, then run all cells.

## Options

Set these in the SETTINGS block (or with the CLI flags above):

| Setting | Default | Meaning |
|---|---|---|
| `SOURCE_FOLDER` | `./pdfs` | Folder scanned recursively for `.pdf` files |
| `OUTPUT_FILE` | `./Specs_Tracker.xlsx` | Output workbook |
| `ARTICLE_MODE` | `"same_cell"` | `"same_cell"` = one row per PDF; `"separate_rows"` = one row per FS code |
| `ARTICLE_SEPARATOR` | `"\n"` | Separator between codes in the same cell |
| `INCLUDE_PIECES_PER_PALLET` | `False` | Add the Piece/Pallet columns |

## How it works

1. Walks `SOURCE_FOLDER` and collects every PDF.
2. Opens each file with **pdfplumber** and reads page 1's tables and text.
3. Runs each extractor (document no., articles, revision) with a primary method and fallbacks.
4. Builds a **pandas** DataFrame, removes duplicates and flags rows that need review.
5. Writes to Excel and formats it with **openpyxl**.
