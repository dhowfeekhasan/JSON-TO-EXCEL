
import argparse
import json
import re
import textwrap
from bisect import bisect_left
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Western and Indian number grouping
NUMBER = re.compile(
    r"^-?(\d+|\d{1,3}(,\d{3})+|\d{1,2}(,\d{2})*,\d{3})(\.\d+)?%?$"
)

FONT = Font(name="Arial", size=10)
BOLD = Font(name="Arial", size=10, bold=True)
THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

PAGE_GAP = 5
MIN_WIDTH, MAX_WIDTH = 6, 22

YELLOW = PatternFill("solid", fgColor="FFFF00")
HEADER = PatternFill("solid", fgColor="D9D9D9")


def clean(text):
    text = re.sub(r":(un)?selected:", "", text or "")
    return ILLEGAL_CHARACTERS_RE.sub("", text).strip()


def write(cell, text):
    """Store recognised numbers as numbers; everything else as text."""
    compact = text.replace(" ", "")
    digits = re.sub(r"\D", "", compact)
    leading_zero = re.match(r"^-?0\d", compact)

    if NUMBER.match(compact) and not leading_zero and len(digits) <= 15:
        percent = compact.endswith("%")
        body = compact.rstrip("%").replace(",", "")

        decimals = len(body.split(".")[1]) if "." in body else 0

        cell.value = float(body) / 100 if percent else float(body)

        fmt = ("#,##0" if "," in compact else "0")
        fmt += "." + "0" * decimals if decimals else ""

        cell.number_format = fmt + ("%" if percent else "")

    else:
        cell.value = text
        if text:
            cell.data_type = "s"


def header_map(table):
    """Identify table headers and the first data row."""
    cells = table["cells"]

    head_rows = {
        c["rowIndex"]
        for c in cells
        if c.get("kind") == "columnHeader"
    }

    if not head_rows:
        head_rows = {
            c["rowIndex"]
            for c in cells
            if re.match(
                r"(?i)^(sl\.?\s*no|description)",
                clean(c.get("content"))
            )
        }

    if not head_rows:
        return {}, 0

    last = min(head_rows)

    while last + 1 in head_rows:
        last += 1

    names = {}

    for c in cells:
        if c["rowIndex"] <= last:
            key = re.sub(
                r"[^a-z0-9%]",
                "",
                clean(c.get("content")).lower()
            )

            if key:
                names[key] = c["columnIndex"]

    return names, last + 1


def split_by_page(table):
    """Split tables that continue across multiple pages."""
    row_pages = {}

    for c in table["cells"]:
        if clean(c.get("content")) and c.get("boundingRegions"):
            row_pages.setdefault(c["rowIndex"], []).append(
                c["boundingRegions"][0]["pageNumber"]
            )

    page = table["boundingRegions"][0]["pageNumber"]
    groups = {}

    for r in range(table["rowCount"]):
        if r in row_pages:
            page = max(
                page,
                max(set(row_pages[r]), key=row_pages[r].count)
            )

        groups.setdefault(page, []).append(r)

    if len(groups) < 2:
        return [table]

    names, first = header_map(table)
    pieces = []

    for number, rows in groups.items():
        start, end = rows[0], rows[-1] + 1

        cells = [
            {
                **c,
                "rowIndex": c["rowIndex"] - start,
                "rowSpan": min(
                    c.get("rowSpan", 1),
                    end - c["rowIndex"]
                )
            }
            for c in table["cells"]
            if start <= c["rowIndex"] < end
        ]

        pieces.append({
            "rowCount": len(rows),
            "columnCount": table["columnCount"],
            "cells": cells,
            "spans": [],
            "boundingRegions": [{"pageNumber": number}],
            "_header": (names, max(first - start, 0)),
            "_continued": start > 0
        })

    return pieces


def normalise(data):
    """Support Document Intelligence and Content Understanding JSON."""

    result = data.get("result", data)

    if "contents" not in result:
        return data.get("analyzeResult", data)

    merged = {
        "pages": [],
        "tables": [],
        "paragraphs": []
    }

    for index, content in enumerate(result["contents"]):
        base = index * 10**9

        def adapt(item):
            span = item.get("span")

            item["spans"] = [
                {**span, "offset": span["offset"] + base}
            ] if span else []

            found = re.search(
                r"D\((\d+)",
                item.get("source", "")
            )

            page = (
                int(found.group(1))
                if found
                else content.get("startPageNumber", 1)
            )

            item["boundingRegions"] = [
                {"pageNumber": page}
            ]

            return item

        for page in content.get("pages", []):
            for word in page.get("words", []):
                word["span"] = {
                    **word["span"],
                    "offset": word["span"]["offset"] + base
                }

            merged["pages"].append(page)

        for table in content.get("tables", []):
            adapt(table)

            for cell in table["cells"]:
                adapt(cell)

            merged["tables"].append(table)

        merged["paragraphs"] += [
            adapt(p)
            for p in content.get("paragraphs", [])
        ]

    return merged


def shown(cell):
    """Get the approximate displayed Excel value."""
    if not isinstance(cell.value, (int, float)):
        return str(cell.value or "")

    fmt = cell.number_format

    places = (
        len(fmt.split(".")[1].rstrip("%"))
        if "." in fmt else 0
    )

    comma = "," if "," in fmt else ""

    value = cell.value * 100 if fmt.endswith("%") else cell.value

    return (
        f"{value:{comma}.{places}f}"
        + ("%" if fmt.endswith("%") else "")
    )


def fit_layout(ws):
    """Automatically adjust column widths and row heights."""

    spans = {
        (m.min_row, m.min_col): (
            m.max_row - m.min_row + 1,
            m.max_col - m.min_col + 1
        )
        for m in ws.merged_cells.ranges
    }

    cells = [
        c
        for row in ws.iter_rows()
        for c in row
        if c.border.left.style and c.value not in (None, "")
    ]

    texts, needed = {}, {}

    for c in cells:
        if spans.get((c.row, c.column), (1, 1))[1] > 1:
            continue

        if isinstance(c.value, (int, float)):
            needed[c.column] = max(
                needed.get(c.column, 0),
                len(shown(c)) + 2
            )

        else:
            longest = max(
                len(line)
                for line in shown(c).split("\n")
            )

            texts.setdefault(c.column, []).append(longest)

            word = max(
                (len(w) for w in shown(c).split()),
                default=0
            )

            needed[c.column] = max(
                needed.get(c.column, 0),
                min(word + 2, 14)
            )

    widths = {}

    for col in range(1, ws.max_column + 1):
        lengths = sorted(texts.get(col, []))

        typical = (
            lengths[int(0.9 * (len(lengths) - 1))] + 2
            if lengths else MIN_WIDTH
        )

        widths[col] = max(
            MIN_WIDTH,
            min(typical, MAX_WIDTH),
            needed.get(col, 0)
        )

        ws.column_dimensions[
            get_column_letter(col)
        ].width = widths[col]

    heights = {}

    for c in cells:
        if isinstance(c.value, (int, float)):
            continue

        rows, cols = spans.get(
            (c.row, c.column),
            (1, 1)
        )

        room = max(
            int(sum(
                widths[c.column + i]
                for i in range(cols)
            ) * 1.1),
            1
        )

        lines = sum(
            len(textwrap.wrap(part, room)) or 1
            for part in shown(c).split("\n")
        )

        per_row = -(-lines // rows)

        for r in range(c.row, c.row + rows):
            heights[r] = max(
                heights.get(r, 1),
                per_row
            )

    for r, lines in heights.items():
        if lines > 1:
            ws.row_dimensions[r].height = 13.5 * lines


def convert(source, target, threshold):
    """Convert Azure JSON into a formatted Excel workbook."""

    data = json.loads(
        Path(source).read_text(encoding="utf-8-sig")
    )

    data = normalise(data)

    if not data.get("pages"):
        raise ValueError(
            "Unrecognised JSON: no pages found "
            "(is the analysis 'Succeeded'?)"
        )

    low = sorted(
        w["span"]["offset"]
        for p in data["pages"]
        for w in p.get("words", [])
        if w.get("confidence", 1) < threshold
    )

    def is_low(spans):
        for s in spans:
            i = bisect_left(low, s["offset"])

            if (
                i < len(low)
                and low[i] < s["offset"] + s["length"]
            ):
                return True

        return False

    # Collect tables and free text page by page.
    blocks = {
        p["pageNumber"]: []
        for p in data["pages"]
    }

    table_spans = []

    for t in [
        piece
        for full in data.get("tables", [])
        for piece in split_by_page(full)
    ]:

        spans = (
            t.get("spans", [])
            + [
                s
                for c in t["cells"]
                for s in c.get("spans", [])
            ]
        )

        table_spans += [
            (s["offset"], s["offset"] + s["length"])
            for s in spans
        ]

        page = t["boundingRegions"][0]["pageNumber"]

        order = min(
            (s["offset"] for s in spans),
            default=0
        )

        blocks.setdefault(page, []).append(
            (order, "table", t)
        )

    for p in data.get("paragraphs", []):
        spans = p.get("spans", [])

        if not spans or any(
            a <= spans[0]["offset"] < b
            for a, b in table_spans
        ):
            continue

        page = p["boundingRegions"][0]["pageNumber"]

        blocks.setdefault(page, []).append(
            (spans[0]["offset"], "text", p)
        )

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"

    last_row = 0

    for page in sorted(blocks):

        start = (
            last_row + PAGE_GAP + 1
            if last_row else 1
        )

        row = start

        for _, kind, item in sorted(
            blocks[page],
            key=lambda b: b[0]
        ):

            # Extract normal paragraph text.
            if kind == "text":
                c = ws.cell(row, 1)

                c.value = clean(item.get("content"))
                c.data_type = "s"
                c.font = FONT

                if is_low(item["spans"]):
                    c.fill = YELLOW

                row += 1
                continue

            # Extract table cells.
            top, used = row + (row > start), set()

            for cd in item["cells"]:

                r = top + cd["rowIndex"]
                col = 1 + cd["columnIndex"]

                rs = cd.get("rowSpan", 1)
                cs = cd.get("columnSpan", 1)

                area = {
                    (i, j)
                    for i in range(r, r + rs)
                    for j in range(col, col + cs)
                }

                if area & used:
                    continue

                used |= area

                text = clean(cd.get("content"))

                cell = ws.cell(r, col)

                # Preserve extracted values.
                write(cell, text)

                head = cd.get("kind") in (
                    "columnHeader",
                    "rowHeader"
                )

                for i, j in area:
                    ws.cell(i, j).border = BOX

                cell.font = BOLD if head else FONT

                cell.alignment = Alignment(
                    wrap_text=True,
                    vertical="top"
                )

                if head:
                    cell.fill = HEADER

                if is_low(cd.get("spans", [])):
                    cell.fill = YELLOW

                if len(area) > 1:
                    ws.merge_cells(
                        start_row=r,
                        start_column=col,
                        end_row=r + rs - 1,
                        end_column=col + cs - 1
                    )

            # Move to the next table.
            row = top + item["rowCount"] + 1

        if blocks[page]:
            last_row = ws.max_row

    # Format the Excel sheet.
    fit_layout(ws)

    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0

    wb.save(target)

    return len(blocks)


def pick_files():
    """Open a file picker to select JSON files."""

    from tkinter import Tk, filedialog

    root = Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    chosen = filedialog.askopenfilenames(
        title="Select Azure JSON file(s)",
        filetypes=[
            ("JSON files", "*.json"),
            ("All files", "*.*")
        ]
    )

    root.destroy()

    return [Path(f) for f in chosen]


def main():

    ap = argparse.ArgumentParser(
        description="Azure Layout JSON to Excel"
    )

    ap.add_argument(
        "source",
        nargs="?",
        help="A JSON file or folder; leave empty to pick files"
    )

    ap.add_argument(
        "-o", "--out",
        default="output",
        help="Output folder"
    )

    ap.add_argument(
        "-c", "--confidence",
        type=float,
        default=0.90,
        help="Highlight OCR confidence below this value"
    )

    args = ap.parse_args()

    out = Path(args.out)

    if args.source is None:
        files = pick_files()
    else:
        src = Path(args.source)

        files = (
            sorted(src.glob("*.json"))
            if src.is_dir()
            else [src]
        )

    if not files:
        raise SystemExit(
            "No JSON files selected or found."
        )

    out.mkdir(parents=True, exist_ok=True)

    failed = 0

    for f in files:
        try:
            target = out / (f.stem + ".xlsx")

            pages = convert(
                f,
                target,
                args.confidence
            )

            print(
                f"OK   {f.name}: {pages} pages -> "
                f"{target.resolve()}"
            )

        except Exception as e:
            failed += 1

            print(
                f"FAIL {f.name}: "
                f"{type(e).__name__}: {e}"
            )

    raise SystemExit(1 if failed else 0)


if __name__ == "__main__":
    main()
