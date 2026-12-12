import os
import re

import pdfplumber
import pandas as pd
import argparse

from tqdm.auto import tqdm

# ============================================================
# SETTINGS
# ============================================================

SOURCE_FOLDER = r"./pdfs"
OUTPUT_FILE = r"./Specs_Tracker.xlsx"

# "same_cell"     -> one row per PDF, all FS codes stacked in ONE cell
# "separate_rows"  -> one row per FS article code
ARTICLE_MODE = "same_cell"

# what separates the codes inside the same cell ("\n" = new line)
ARTICLE_SEPARATOR = "\n"

# Set True if you also want the old Pieces/Pallet columns back
INCLUDE_PIECES_PER_PALLET = False


# ============================================================
# HELPERS
# ============================================================

def clean_text(text):
    if text is None:
        return ""
    return str(text).replace("\xa0", " ").replace("\r", "\n").strip()


def one_line(text):
    """Collapse a multi-line table cell into a single clean line."""
    text = clean_text(text)
    text = text.replace("”", '"').replace("“", '"')
    return re.sub(r"\s+", " ", text).strip()


def page1_tables(page):
    try:
        return page.extract_tables() or []
    except Exception:
        return []


# ============================================================
# 1) DOCUMENT NO.  (+ ISSUE NO.)
#
# Page 1 bottom table:
#   Written by | Revised by | Released | Document No. | Issue No.
#   01.09.2026 | ...        | ...      | 8399         | 3
#
# Fallbacks: text line, then the number in the file name.
# ============================================================

def extract_doc_no(first_page, file_name):

    doc_no = ""
    issue_no = ""

    # ---- A) from the signature table -----------------------
    for table in page1_tables(first_page):

        for row in table:

            cells = [one_line(c) for c in row]
            joined = " ".join(cells).lower()

            if "document" not in joined:
                continue

            # locate the Document No. / Issue No. header columns
            doc_col = None
            issue_col = None

            for i, c in enumerate(cells):
                low = c.lower()
                if "document" in low and doc_col is None:
                    doc_col = i
                if "issue" in low and issue_col is None:
                    issue_col = i

            if doc_col is None:
                continue

            # read the first non-empty value under the header
            start = table.index(row) + 1

            for below in table[start:]:

                vals = [one_line(c) for c in below]

                if doc_col < len(vals) and vals[doc_col]:
                    doc_no = vals[doc_col]

                if issue_col is not None and issue_col < len(vals):
                    if vals[issue_col]:
                        issue_no = vals[issue_col]

                if doc_no:
                    break

            if doc_no:
                break

        if doc_no:
            break

    # ---- B) from raw text ----------------------------------
    if not doc_no:

        text = clean_text(first_page.extract_text() or "")

        # "Doc no. ( P826)"  /  "Document No : 8399"
        m = re.search(
            r"Doc(?:ument)?\s*(?:no|number)\.?\s*[:\(]?\s*([A-Z]?\d{2,6})",
            text,
            re.IGNORECASE,
        )
        if m:
            doc_no = m.group(1)

    # ---- C) from the file name -----------------------------
    if not doc_no:
        m = re.search(r"[\(_\-\s](\d{3,6})[\)_\-\s]*\.pdf$", file_name, re.IGNORECASE)
        if m:
            doc_no = m.group(1)

    # keep digits only when it is clearly a number
    doc_no = one_line(doc_no)
    if re.fullmatch(r"\d+\.0", doc_no):
        doc_no = doc_no[:-2]

    return doc_no, one_line(issue_no)


# ============================================================
# 2) ARTICLE CODES  -  FS ONLY
#
# Page 1 only. Reads the "Article number" field, and also any
# FS code sitting in a page-1 table (multi-article specs).
# Returns 1, 2 or many codes.
# ============================================================

FS_PATTERN = re.compile(r"\bFS[A-Z0-9]{4,}\b", re.IGNORECASE)

STOP_PATTERN = re.compile(
    r"""
    Customer\s+Part\s+Number | Customer\s+Barcode | Customer\s+Code
    | UK\s+code | Product\s+owner | Cast\s+Method | Location
    | Dimensional | Dimension | External\s+Standards?
    | Nominal | Ceramic | Colour | Material | Compatible
    | Bill\s+of\s+Material | Porosity | Weight
    | Last\s+Revision | List\s+Revision | Section\s*2
    """,
    re.IGNORECASE | re.VERBOSE,
)


def extract_articles(first_page):

    codes = []

    def add(raw):
        code = one_line(raw).upper().rstrip(".,;:")
        if code and code not in codes:
            codes.append(code)

    text = clean_text(first_page.extract_text() or "")

    # ---- A) the Article number field -----------------------
    label = re.search(
        r"(?:Local\s+)?Article\s*(?:numbers?|no\.?|code)\s*:?",
        text,
        re.IGNORECASE,
    )

    if label:
        area = text[label.end():]
        stop = STOP_PATTERN.search(area)
        if stop:
            area = area[: stop.start()]
        for m in FS_PATTERN.findall(area):
            add(m)

    # ---- B) FS codes inside page-1 tables ------------------
    for table in page1_tables(first_page):
        for row in table:
            for cell in row:
                for m in FS_PATTERN.findall(one_line(cell)):
                    add(m)

    # ---- C) last resort: anywhere on page 1 ----------------
    if not codes:
        for m in FS_PATTERN.findall(text):
            add(m)

    return codes or ["UNKNOWN"]


# ============================================================
# 3) LAST REVISION
#
# No R rows / R0  -> "New"
# R1 R2 R3        -> highest R + the text beside it
# ============================================================

REV_ROW = re.compile(r"^R\s*(\d+)\b", re.IGNORECASE)


def extract_last_revision(first_page):

    revisions = {}          # {3: "text ...", 2: "...", 1: "..."}

    # ---- A) revision table ---------------------------------
    for table in page1_tables(first_page):
        for row in table:

            cells = [one_line(c) for c in row]
            if not cells or not cells[0]:
                continue

            m = REV_ROW.match(cells[0])
            if not m:
                continue

            level = int(m.group(1))
            body = one_line(" ".join(c for c in cells[1:] if c))

            if level not in revisions or len(body) > len(revisions[level]):
                revisions[level] = body

    # ---- B) plain text fallback ----------------------------
    if not revisions:

        text = clean_text(first_page.extract_text() or "")
        lines = text.splitlines()

        for i, line in enumerate(lines):

            line = one_line(line)
            m = re.match(r"^R\s*(\d+)\s+(.*)$", line, re.IGNORECASE)
            if not m:
                continue

            level = int(m.group(1))
            body = m.group(2).strip()

            # pull in following wrapped lines that start with *
            for nxt in lines[i + 1:]:
                nxt = one_line(nxt)
                if nxt.startswith("*"):
                    body += " " + nxt
                else:
                    break

            if level not in revisions or len(body) > len(revisions[level]):
                revisions[level] = body

    # ---- C) decide -----------------------------------------
    positive = [lv for lv in revisions if lv > 0]

    if not positive:
        text_r0 = revisions.get(0, "")
        return "New", text_r0

    top = max(positive)
    return f"R{top}", revisions[top]


# ============================================================
# 4) OPTIONAL - PIECES / PALLET (page 2 onward)
# ============================================================

PIECES_PATTERN = re.compile(
    r"\b(\d+)\s+Pieces?\s*/\s*Pallet\b", re.IGNORECASE
)


def extract_all_pieces(pdf):

    found = []

    for page in pdf.pages[1:]:

        page_text = page.extract_text() or ""

        for line in page_text.splitlines():

            line = re.sub(r"\s+", " ", line).strip()

            if re.search(r"\bFor\s+\d+\s+Pieces?\s*/\s*Pallet", line, re.IGNORECASE):
                continue
            if re.search(r"\bNo\.?\s*Pieces?", line, re.IGNORECASE):
                continue

            m = PIECES_PATTERN.search(line)
            if m:
                found.append(int(m.group(1)))
                break

    return found


# ============================================================
# PROCESS ONE PDF
# ============================================================

def process_pdf(pdf_path):

    file_name = os.path.basename(pdf_path)
    folder = os.path.basename(os.path.dirname(pdf_path))

    try:

        with pdfplumber.open(pdf_path) as pdf:

            if not pdf.pages:
                raise ValueError("PDF has no pages")

            first_page = pdf.pages[0]

            doc_no, issue_no = extract_doc_no(first_page, file_name)
            articles = extract_articles(first_page)
            revision, revision_text = extract_last_revision(first_page)

            pieces = extract_all_pieces(pdf) if INCLUDE_PIECES_PER_PALLET else []

        base = {
            "Document No.": doc_no,
            "Issue No.": issue_no,
            "PDF Name": file_name,
            "Folder": folder,
            "Last Revision": revision,
            "Revision Text": revision_text,
        }

        if INCLUDE_PIECES_PER_PALLET:
            base["Piece/Pallet 1"] = pieces[0] if len(pieces) >= 1 else ""
            base["Piece/Pallet 2"] = pieces[1] if len(pieces) >= 2 else ""

        if ARTICLE_MODE == "separate_rows":
            return [dict(base, **{"Article Code": a}) for a in articles]

        return [dict(base, **{
            "Article Code": ARTICLE_SEPARATOR.join(articles),
            "Article Count": len(articles),
        })]

    except Exception as e:

        print("ERROR:", file_name, "->", e)

        return [{
            "Document No.": "",
            "Issue No.": "",
            "PDF Name": file_name,
            "Folder": folder,
            "Article Code": "ERROR",
            "Last Revision": "",
            "Revision Text": "",
        }]


# ============================================================
# EXCEL FORMATTING
#
# Multiple article codes sit in ONE cell, one under the other,
# so the cell needs Wrap Text or Excel shows them on one line.
# ============================================================

def format_excel(path, df):

    from openpyxl import load_workbook
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter

    wrap_columns = ["Article Code", "Revision Text"]

    widths = {
        "Document No.": 14,
        "Issue No.": 9,
        "PDF Name": 55,
        "Folder": 16,
        "Article Code": 22,
        "Article Count": 12,
        "Last Revision": 13,
        "Revision Text": 70,
    }

    wb = load_workbook(path)
    ws = wb.active

    header = [c.value for c in ws[1]]

    for idx, name in enumerate(header, start=1):

        letter = get_column_letter(idx)
        ws.column_dimensions[letter].width = widths.get(name, 18)

        if name not in wrap_columns:
            continue

        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=idx).alignment = Alignment(
                wrap_text=True, vertical="top"
            )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # let Excel auto-fit the taller rows
    for row in range(2, ws.max_row + 1):
        ws.row_dimensions[row].height = None

    wb.save(path)


# ============================================================
# RUN
# ============================================================

def run(source_folder=SOURCE_FOLDER, output_file=OUTPUT_FILE):

    pdf_files = []

    for root, dirs, files in os.walk(source_folder):
        for file in files:
            if file.lower().endswith(".pdf"):
                pdf_files.append(os.path.join(root, file))

    pdf_files.sort()
    print("Total PDFs found:", len(pdf_files))

    all_rows = []

    for pdf_path in tqdm(pdf_files, desc="Processing PDFs"):
        all_rows.extend(process_pdf(pdf_path))

    df = pd.DataFrame(all_rows)

    final_columns = [
        "Document No.",
        "Issue No.",
        "PDF Name",
        "Folder",
        "Article Code",
        "Article Count",
        "Last Revision",
        "Revision Text",
    ]

    if ARTICLE_MODE == "separate_rows":
        final_columns.remove("Article Count")

    if INCLUDE_PIECES_PER_PALLET:
        final_columns += ["Piece/Pallet 1", "Piece/Pallet 2"]

    df = df.reindex(columns=final_columns).drop_duplicates()

    problems = df[
        (df["Article Code"].isin(["UNKNOWN", "ERROR"]))
        | (df["Document No."] == "")
        | (df["Last Revision"] == "")
    ]

    print("Files needing review:", len(problems))

    output_path = output_file
    counter = 1

    while True:
        try:
            df.to_excel(output_path, index=False, engine="openpyxl")
            break
        except PermissionError:
            base_name = os.path.splitext(output_file)[0]
            output_path = f"{base_name}_{counter}.xlsx"
            counter += 1

    format_excel(output_path, df)

    print("Saved:", output_path, "| rows:", len(df))

    return df, problems


# ============================================================
# CLI
# ============================================================

if __name__ == "__main__":

    parser = argparse.ArgumentParser(
        description="Extract Document No., Issue No., FS article codes and last revision from spec PDFs into Excel."
    )
    parser.add_argument("-s", "--source", default=SOURCE_FOLDER, help="folder with the spec PDFs (searched recursively)")
    parser.add_argument("-o", "--output", default=OUTPUT_FILE, help="output .xlsx path")
    parser.add_argument("--separate-rows", action="store_true", help="one row per FS article code instead of one row per PDF")
    parser.add_argument("--pieces", action="store_true", help="also extract Pieces/Pallet (page 2 onward)")
    args = parser.parse_args()

    if args.separate_rows:
        ARTICLE_MODE = "separate_rows"
    if args.pieces:
        INCLUDE_PIECES_PER_PALLET = True

    df, problems = run(args.source, args.output)

    if len(problems):
        print("\nNeeds review:")
        print(problems[["PDF Name", "Document No.", "Article Code", "Last Revision"]].to_string(index=False))
