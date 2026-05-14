#!/usr/bin/env python3
"""
xlsx-change-log — mechanical diff for Excel files (.xlsx / .xlsm)

Walks the underlying Open XML inside two workbooks and emits a structured
per-cell change log: formula changes, value changes, style changes, new cells,
removed cells, defined-name changes, and data-validation changes.

Reads the raw XML inside the ZIP without going through openpyxl — so neither
input file is modified, and x14 data validations / macros / conditional
formatting are not corrupted.

Stdlib only. Python 3.7+.

Usage:
    python3 xlsx_change_log.py ORIGINAL.xlsx MODIFIED.xlsx
    python3 xlsx_change_log.py ORIGINAL.xlsm MODIFIED.xlsm --out diff.csv
    python3 xlsx_change_log.py ORIG.xlsm NEW.xlsm --reference expected.csv
    python3 xlsx_change_log.py ORIG.xlsm NEW.xlsm --no-style --keep-empty-drops
"""

import argparse
import csv
import os
import re
import sys
import zipfile


# ---------------------------------------------------------------------------
# Sheet discovery — parse xl/workbook.xml + xl/_rels/workbook.xml.rels
# ---------------------------------------------------------------------------

def discover_sheets(z: zipfile.ZipFile) -> dict:
    """Return {sheet_name: 'xl/worksheets/sheetN.xml'} for the workbook.

    Parses xl/workbook.xml for <sheet> entries, then resolves r:id values via
    xl/_rels/workbook.xml.rels to the actual sheet XML paths.
    """
    wb_xml = z.read("xl/workbook.xml").decode("utf-8", errors="ignore")
    rels_xml = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", errors="ignore")

    # Build rId -> target path.
    # Note: don't use [^/]* here — Type URLs contain slashes that would defeat it.
    rid_to_target = {}
    for m in re.finditer(r'<Relationship\b[^>]*?Id="(rId\d+)"[^>]*?Target="([^"]+)"', rels_xml):
        rid_to_target[m.group(1)] = m.group(2)

    sheets = {}
    for m in re.finditer(r'<sheet\b[^>]*?name="([^"]+)"[^>]*?r:id="(rId\d+)"', wb_xml):
        name, rid = m.group(1), m.group(2)
        target = rid_to_target.get(rid)
        if not target:
            continue
        if not target.startswith("xl/"):
            target = "xl/" + target
        sheets[name] = target
    return sheets


# ---------------------------------------------------------------------------
# Cell parsing — single regex over <c> elements
# ---------------------------------------------------------------------------

CELL_PATTERN = re.compile(
    r'<c r="([A-Z]+\d+)"([^>]*?)(/>|>(.*?)</c>)',
    re.DOTALL,
)

STYLE_ATTR_PATTERN = re.compile(r'\bs="(\d+)"')
FORMULA_PATTERN = re.compile(r'<f[^>]*>(.*?)</f>', re.DOTALL)
VALUE_PATTERN = re.compile(r'<v>(.*?)</v>')
INLINE_STR_PATTERN = re.compile(r'<is>.*?<t[^>]*>(.*?)</t>.*?</is>', re.DOTALL)


def parse_sheet(xml_bytes: bytes) -> dict:
    """Return {cell_addr: {'formula': str|None, 'value': str|None, 'style': str}}."""
    text = xml_bytes.decode("utf-8", errors="ignore")
    cells = {}
    for m in CELL_PATTERN.finditer(text):
        addr = m.group(1)
        attrs = m.group(2)
        body = m.group(4) or ""
        ms = STYLE_ATTR_PATTERN.search(attrs)
        style = ms.group(1) if ms else "0"
        mf = FORMULA_PATTERN.search(body)
        formula = mf.group(1) if mf else None
        mv = VALUE_PATTERN.search(body)
        value = mv.group(1) if mv else None
        if value is None:
            mi = INLINE_STR_PATTERN.search(body)
            if mi:
                value = f"[inlineStr] {mi.group(1)}"
        cells[addr] = {"formula": formula, "value": value, "style": style}
    return cells


# ---------------------------------------------------------------------------
# Workbook-level diffs
# ---------------------------------------------------------------------------

def parse_defined_names(workbook_xml: bytes) -> dict:
    text = workbook_xml.decode("utf-8", errors="ignore")
    return {
        m.group(1): m.group(2)
        for m in re.finditer(
            r'<definedName\b[^>]*?name="([^"]+)"[^>]*?>([^<]*)</definedName>',
            text,
        )
    }


def parse_data_validations(sheet_xml: bytes) -> list:
    text = sheet_xml.decode("utf-8", errors="ignore")
    return sorted(m.group(1) for m in re.finditer(r'<dataValidation\b[^>]*?sqref="([^"]+)"', text))


# ---------------------------------------------------------------------------
# Reference cross-check (optional)
# ---------------------------------------------------------------------------

def load_expected_diffs(path: str) -> set:
    """Read CSV with 'Sheet' and 'Cell' columns; return set of (sheet, cell) pairs.

    Supports range syntax in Cell column like 'G363:M363' or 'A1:A5' or 'A1:C5'.
    """
    expected = set()
    with open(path, newline="") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames or "Sheet" not in reader.fieldnames or "Cell" not in reader.fieldnames:
            raise ValueError(
                f"Reference CSV must have 'Sheet' and 'Cell' columns; got {reader.fieldnames}"
            )
        for r in reader:
            sheet = r["Sheet"]
            cell = r["Cell"].strip()
            m = re.match(r"^([A-Z]+)(\d+):([A-Z]+)(\d+)", cell)
            if m:
                c1, r1, c2, r2 = m.groups()
                for row in range(int(r1), int(r2) + 1):
                    for c in range(col_to_int(c1), col_to_int(c2) + 1):
                        expected.add((sheet, f"{int_to_col(c)}{row}"))
            else:
                expected.add((sheet, cell))
    return expected


def col_to_int(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n


def int_to_col(n: int) -> str:
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(r + ord("A")) + s
    return s


# ---------------------------------------------------------------------------
# Main diff
# ---------------------------------------------------------------------------

def is_empty(cell):
    return cell is not None and not cell["formula"] and not cell["value"]


def cell_sort_key(addr):
    m = re.match(r"([A-Z]+)(\d+)", addr)
    if not m:
        return (10**9, addr)
    return (int(m.group(2)), col_to_int(m.group(1)))


def diff_workbooks(orig_path, new_path, args):
    z_orig = zipfile.ZipFile(orig_path)
    z_new = zipfile.ZipFile(new_path)

    sheets_orig = discover_sheets(z_orig)
    sheets_new = discover_sheets(z_new)
    all_sheets = sorted(set(sheets_orig) | set(sheets_new))

    expected = set()
    if args.reference:
        expected = load_expected_diffs(args.reference)

    rows = []
    per_sheet_summary = {}

    # ---- Per-sheet cell diff ----
    for sheet in all_sheets:
        if sheet not in sheets_orig:
            rows.append({
                "Sheet": sheet, "Cell": "(entire sheet)",
                "Change Type": "NEW_SHEET", "In change_log": "",
                "Orig Formula": "", "New Formula": "",
                "Orig Value": "", "New Value": "",
                "Orig Style": "", "New Style": "",
            })
            per_sheet_summary[sheet] = "NEW_SHEET"
            continue
        if sheet not in sheets_new:
            rows.append({
                "Sheet": sheet, "Cell": "(entire sheet)",
                "Change Type": "REMOVED_SHEET", "In change_log": "",
                "Orig Formula": "", "New Formula": "",
                "Orig Value": "", "New Value": "",
                "Orig Style": "", "New Style": "",
            })
            per_sheet_summary[sheet] = "REMOVED_SHEET"
            continue

        try:
            xml_orig = z_orig.read(sheets_orig[sheet])
            xml_new = z_new.read(sheets_new[sheet])
        except KeyError:
            continue

        cells_orig = parse_sheet(xml_orig)
        cells_new = parse_sheet(xml_new)
        addrs = sorted(set(cells_orig) | set(cells_new), key=cell_sort_key)

        sheet_diffs = 0
        empty_drops = 0
        for addr in addrs:
            o = cells_orig.get(addr)
            n = cells_new.get(addr)
            if o == n:
                continue
            if args.no_style and o is not None and n is not None:
                if (o["formula"] == n["formula"]
                        and o["value"] == n["value"]
                        and o["style"] != n["style"]):
                    continue
            if not args.keep_empty_drops:
                if (o is None and is_empty(n)) or (n is None and is_empty(o)):
                    empty_drops += 1
                    continue

            diff_types = []
            if o is None:
                diff_types.append("NEW_CELL")
            elif n is None:
                diff_types.append("REMOVED_CELL")
            else:
                if o["formula"] != n["formula"]:
                    diff_types.append("FORMULA")
                if o["value"] != n["value"]:
                    diff_types.append("VALUE")
                if not args.no_style and o["style"] != n["style"]:
                    diff_types.append("STYLE")
            if not diff_types:
                continue
            in_log = "EXPECTED" if (sheet, addr) in expected else ("UNEXPECTED" if expected else "")
            rows.append({
                "Sheet": sheet, "Cell": addr,
                "Change Type": "+".join(diff_types),
                "In change_log": in_log,
                "Orig Formula": truncate(o["formula"] if o else "", 200),
                "New Formula": truncate(n["formula"] if n else "", 200),
                "Orig Value": (o["value"] if o else "") or "",
                "New Value": (n["value"] if n else "") or "",
                "Orig Style": (o["style"] if o else ""),
                "New Style": (n["style"] if n else ""),
            })
            sheet_diffs += 1

        if sheet_diffs:
            note = f" (+{empty_drops} empty-cell drops filtered)" if empty_drops else ""
            per_sheet_summary[sheet] = f"{sheet_diffs}{note}"

    # ---- Workbook defined names ----
    try:
        dn_orig = parse_defined_names(z_orig.read("xl/workbook.xml"))
        dn_new = parse_defined_names(z_new.read("xl/workbook.xml"))
    except KeyError:
        dn_orig, dn_new = {}, {}
    dn_diffs = 0
    for name in sorted(set(dn_orig) | set(dn_new)):
        if dn_orig.get(name) == dn_new.get(name):
            continue
        kind = ("NEW" if name not in dn_orig
                else "REMOVED" if name not in dn_new
                else "MODIFIED")
        in_log = "EXPECTED" if ("(workbook.xml)", name) in expected else ("UNEXPECTED" if expected else "")
        rows.append({
            "Sheet": "(workbook.xml)", "Cell": name,
            "Change Type": f"DEFINED_NAME_{kind}",
            "In change_log": in_log,
            "Orig Formula": "", "New Formula": "",
            "Orig Value": dn_orig.get(name, ""),
            "New Value": dn_new.get(name, ""),
            "Orig Style": "", "New Style": "",
        })
        dn_diffs += 1
    if dn_diffs:
        per_sheet_summary["(workbook.xml definedNames)"] = dn_diffs

    # ---- Data validations across all sheets ----
    dv_diffs_total = 0
    for sheet in all_sheets:
        if sheet not in sheets_orig or sheet not in sheets_new:
            continue
        try:
            dv_orig = set(parse_data_validations(z_orig.read(sheets_orig[sheet])))
            dv_new = set(parse_data_validations(z_new.read(sheets_new[sheet])))
        except KeyError:
            continue
        added = sorted(dv_new - dv_orig)
        removed = sorted(dv_orig - dv_new)
        for sqref in added:
            in_log = "EXPECTED" if (sheet, sqref) in expected else ("UNEXPECTED" if expected else "")
            rows.append({
                "Sheet": sheet, "Cell": sqref,
                "Change Type": "NEW_DATA_VALIDATION",
                "In change_log": in_log,
                "Orig Formula": "", "New Formula": "",
                "Orig Value": "", "New Value": "(validation added)",
                "Orig Style": "", "New Style": "",
            })
            dv_diffs_total += 1
        for sqref in removed:
            in_log = "EXPECTED" if (sheet, sqref) in expected else ("UNEXPECTED" if expected else "")
            rows.append({
                "Sheet": sheet, "Cell": sqref,
                "Change Type": "REMOVED_DATA_VALIDATION",
                "In change_log": in_log,
                "Orig Formula": "", "New Formula": "",
                "Orig Value": "(validation removed)", "New Value": "",
                "Orig Style": "", "New Style": "",
            })
            dv_diffs_total += 1
    if dv_diffs_total:
        per_sheet_summary["(dataValidations)"] = dv_diffs_total

    # ---- Cross-reference: claimed in log but not seen ----
    if expected:
        seen = {(r["Sheet"], r["Cell"]) for r in rows}
        for ref in sorted(expected - seen):
            sheet, cell = ref
            rows.append({
                "Sheet": sheet, "Cell": cell,
                "Change Type": "MISSING_FROM_DIFF",
                "In change_log": "EXPECTED — but no diff detected",
                "Orig Formula": "", "New Formula": "",
                "Orig Value": "", "New Value": "",
                "Orig Style": "", "New Style": "",
            })

    z_orig.close()
    z_new.close()
    return rows, per_sheet_summary


def truncate(s, n):
    s = "" if s is None else str(s)
    return s if len(s) <= n else s[: n - 1] + "…"


def write_csv(rows, path):
    cols = [
        "Sheet", "Cell", "Change Type", "In change_log",
        "Orig Formula", "New Formula", "Orig Value", "New Value",
        "Orig Style", "New Style",
    ]
    with open(path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for r in rows:
            w.writerow(r)


def print_summary(rows, per_sheet_summary, used_reference):
    print(f"\nTotal diff rows: {len(rows)}")
    if per_sheet_summary:
        print("\nDiff summary by sheet:")
        for sheet, n in per_sheet_summary.items():
            print(f"  {sheet}: {n}")
    if used_reference:
        counts = {"EXPECTED": 0, "UNEXPECTED": 0, "MISSING": 0}
        for r in rows:
            tag = r["In change_log"]
            if tag.startswith("EXPECTED — but"):
                counts["MISSING"] += 1
            elif tag == "EXPECTED":
                counts["EXPECTED"] += 1
            elif tag == "UNEXPECTED":
                counts["UNEXPECTED"] += 1
        print(f"\nReconciliation against --reference CSV:")
        print(f"  EXPECTED (diff present and logged):  {counts['EXPECTED']}")
        print(f"  UNEXPECTED (diff present, no log):   {counts['UNEXPECTED']}")
        print(f"  MISSING (logged, but no diff):       {counts['MISSING']}")


# ---------------------------------------------------------------------------
# Optional: write a highlighted copy of the modified workbook
# ---------------------------------------------------------------------------

# Change types whose rows correspond to a cell present in the modified workbook
# (i.e., something we can actually highlight). REMOVED_CELL is excluded because
# the cell isn't in `modified`; same for REMOVED_SHEET and REMOVED_DATA_VALIDATION.
HIGHLIGHTABLE_TYPES = {
    "NEW_CELL", "FORMULA", "VALUE", "STYLE",
    "FORMULA+VALUE", "FORMULA+STYLE", "VALUE+STYLE",
    "FORMULA+VALUE+STYLE",
    "NEW_DATA_VALIDATION",  # cells with new data validations exist in modified
}


def apply_highlight(modified_path, output_path, rows, color_hex):
    """Write a copy of `modified_path` to `output_path` with changed cells highlighted.

    Strategy: extract the .xlsm zip, add one new fill (color_hex) to xl/styles.xml,
    clone each base cellXfs entry encountered with the new fillId, and rewrite each
    changed cell's `s="N"` attribute to point at the cloned style. Preserves
    every cell's original number format, font, alignment, and borders.
    """
    import shutil
    import tempfile

    if len(color_hex) == 6:
        color_hex = "FF" + color_hex  # add alpha
    color_hex = color_hex.upper()

    # Group cells to highlight by sheet
    by_sheet = {}
    for r in rows:
        if r["Change Type"] not in HIGHLIGHTABLE_TYPES:
            continue
        sheet = r["Sheet"]
        cell_or_ref = r["Cell"]
        # Skip workbook-level / non-cell rows
        if sheet.startswith("(") or "(entire sheet)" in cell_or_ref:
            continue
        # Expand sqref ranges for data validations (e.g. "D125:D125" or "A1 B2")
        for cell in _expand_sqref(cell_or_ref):
            by_sheet.setdefault(sheet, set()).add(cell)

    if not by_sheet:
        print("No highlightable cells found; --highlight skipped.")
        return

    total = sum(len(v) for v in by_sheet.values())
    print(f"\nHighlighting {total} cells across {len(by_sheet)} sheets (color #{color_hex[2:]})...")

    # Extract zip to a temp workdir
    workdir = tempfile.mkdtemp(prefix="xlsx_highlight_")
    try:
        with zipfile.ZipFile(modified_path) as z:
            z.extractall(workdir)

        # Build sheet name -> XML path map from the just-extracted workbook.xml
        with zipfile.ZipFile(modified_path) as z:
            sheet_paths = discover_sheets(z)

        # Read styles.xml
        styles_path = os.path.join(workdir, "xl/styles.xml")
        with open(styles_path) as f:
            styles_xml = f.read()

        # Read all the sheet XMLs we need
        sheet_xmls = {}
        for sheet in by_sheet:
            rel = sheet_paths.get(sheet)
            if not rel:
                print(f"  warning: sheet {sheet!r} not found in modified workbook; skipping")
                continue
            full = os.path.join(workdir, rel)
            with open(full) as f:
                sheet_xmls[sheet] = f.read()

        # Collect unique base style indices across all cells
        base_styles = set()
        for sheet, cells in by_sheet.items():
            xml = sheet_xmls.get(sheet)
            if xml is None:
                continue
            for cell in cells:
                base_styles.add(_get_cell_style(xml, cell))

        # Patch styles.xml: add new fill + clone xfs
        styles_xml, style_map = _patch_styles(styles_xml, base_styles, color_hex)
        with open(styles_path, "w") as f:
            f.write(styles_xml)

        # Rewrite each cell with its highlight style index
        for sheet, cells in by_sheet.items():
            xml = sheet_xmls.get(sheet)
            if xml is None:
                continue
            for cell in cells:
                base = _get_cell_style(xml, cell)
                new_idx = style_map[base]
                xml = _set_cell_style(xml, cell, new_idx)
            rel = sheet_paths[sheet]
            with open(os.path.join(workdir, rel), "w") as f:
                f.write(xml)

        # Repack
        if os.path.exists(output_path):
            os.remove(output_path)
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as z:
            for root, _, files in os.walk(workdir):
                for fn in files:
                    full = os.path.join(root, fn)
                    arc = os.path.relpath(full, workdir).replace(os.sep, "/")
                    z.write(full, arc)
        print(f"Wrote {output_path} ({os.path.getsize(output_path):,} bytes)")
    finally:
        shutil.rmtree(workdir, ignore_errors=True)


def _expand_sqref(ref):
    """Expand a sqref string (one or more space-separated ranges) into a list of cells.

    Examples:
      'D125'        -> ['D125']
      'D125:D127'   -> ['D125', 'D126', 'D127']
      'A1 B2:B3'    -> ['A1', 'B2', 'B3']
    """
    out = []
    for part in ref.split():
        m = re.match(r"^([A-Z]+)(\d+):([A-Z]+)(\d+)$", part)
        if m:
            c1, r1, c2, r2 = m.groups()
            for row in range(int(r1), int(r2) + 1):
                for c in range(col_to_int(c1), col_to_int(c2) + 1):
                    out.append(f"{int_to_col(c)}{row}")
        elif re.match(r"^[A-Z]+\d+$", part):
            out.append(part)
    return out


def _get_cell_style(sheet_xml, addr):
    m = re.search(rf'<c r="{addr}"([^>]*)>', sheet_xml)
    if not m:
        return 0
    ms = re.search(r'\bs="(\d+)"', m.group(1))
    return int(ms.group(1)) if ms else 0


def _set_cell_style(sheet_xml, addr, new_style_idx):
    pat = rf'(<c r="{addr}")([^>]*)(/?>)'

    def sub(m):
        head, attrs, close = m.group(1), m.group(2), m.group(3)
        if re.search(r'\bs="\d+"', attrs):
            new_attrs = re.sub(r'\bs="\d+"', f's="{new_style_idx}"', attrs)
        else:
            new_attrs = f' s="{new_style_idx}"' + attrs
        return head + new_attrs + close

    new_xml, n = re.subn(pat, sub, sheet_xml, count=1)
    if n != 1:
        # Cell might not exist as a populated <c>; ignore silently
        return sheet_xml
    return new_xml


def _patch_styles(styles_xml, base_style_indices, color_hex):
    """Add a new fill + cloned cellXfs entries; return (new_xml, base_idx -> new_idx map)."""
    new_fill_xml = (
        f'<fill><patternFill patternType="solid">'
        f'<fgColor rgb="{color_hex}"/><bgColor indexed="64"/>'
        f'</patternFill></fill>'
    )

    # 1. Add fill
    m_fills = re.search(r'<fills count="(\d+)">(.*?)</fills>', styles_xml, re.DOTALL)
    old_count = int(m_fills.group(1))
    new_fill_idx = old_count
    new_fills_block = (
        f'<fills count="{old_count + 1}">{m_fills.group(2)}{new_fill_xml}</fills>'
    )
    styles_xml = styles_xml[:m_fills.start()] + new_fills_block + styles_xml[m_fills.end():]

    # 2. Parse cellXfs (lazy regex — never let [^/]* swallow a self-closing /> inside)
    m_xfs = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles_xml, re.DOTALL)
    old_xf_count = int(m_xfs.group(1))
    xf_block = m_xfs.group(2)
    xfs = re.findall(r'<xf\b[^>]*?(?:/>|>.*?</xf>)', xf_block, re.DOTALL)

    style_map = {}
    new_xfs = []
    next_idx = old_xf_count
    for base in sorted(base_style_indices):
        try:
            orig_xf = xfs[base]
        except IndexError:
            orig_xf = xfs[0]
        new_xf = _clone_xf_with_fill(orig_xf, new_fill_idx)
        new_xfs.append(new_xf)
        style_map[base] = next_idx
        next_idx += 1

    new_xfs_block = (
        f'<cellXfs count="{old_xf_count + len(new_xfs)}">{xf_block}{"".join(new_xfs)}</cellXfs>'
    )
    styles_xml = styles_xml[:m_xfs.start()] + new_xfs_block + styles_xml[m_xfs.end():]
    return styles_xml, style_map


def _clone_xf_with_fill(orig_xf, new_fill_idx):
    new_xf = orig_xf
    if re.search(r'\bfillId="\d+"', new_xf):
        new_xf = re.sub(r'\bfillId="\d+"', f'fillId="{new_fill_idx}"', new_xf)
    else:
        new_xf = re.sub(r'(<xf\b)', rf'\1 fillId="{new_fill_idx}"', new_xf, count=1)
    if re.search(r'\bapplyFill="\d"', new_xf):
        new_xf = re.sub(r'\bapplyFill="\d"', 'applyFill="1"', new_xf)
    else:
        new_xf = re.sub(r'(<xf\b)', r'\1 applyFill="1"', new_xf, count=1)
    return new_xf


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="xlsx-change-log",
        description="Mechanical structural diff of two .xlsx / .xlsm files.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""\
Examples:
  Basic diff of two workbooks:
    python3 xlsx_change_log.py orig.xlsx modified.xlsx

  With output CSV and an expected-diffs reference:
    python3 xlsx_change_log.py orig.xlsm new.xlsm --out diff.csv --reference expected.csv

  Ignore style-only differences (e.g. cellXfs reordering after a Save As):
    python3 xlsx_change_log.py orig.xlsx new.xlsx --no-style

  Keep empty-cell drops (default is to treat them as noise):
    python3 xlsx_change_log.py orig.xlsx new.xlsx --keep-empty-drops

  Write a highlighted copy of the modified workbook (neither input is touched):
    python3 xlsx_change_log.py orig.xlsx new.xlsx --highlight new-highlighted.xlsx

  Custom highlight color (8-digit AARRGGBB or 6-digit RGB):
    python3 xlsx_change_log.py orig.xlsx new.xlsx --highlight out.xlsx --highlight-color FFFF00
""",
    )
    parser.add_argument("original", help="Path to the unmodified workbook (.xlsx or .xlsm)")
    parser.add_argument("modified", help="Path to the modified workbook (.xlsx or .xlsm)")
    parser.add_argument("--out", default="xlsx_change_log.csv",
                        help="Output CSV path (default: xlsx_change_log.csv)")
    parser.add_argument("--reference", default=None,
                        help="Optional CSV of expected diffs with 'Sheet' and 'Cell' columns. "
                             "Each diff is then tagged EXPECTED or UNEXPECTED.")
    parser.add_argument("--no-style", action="store_true",
                        help="Ignore style-index-only differences (treat formula+value match as no diff).")
    parser.add_argument("--keep-empty-drops", action="store_true",
                        help="Include cell removals where the original was an empty placeholder. "
                             "Default is to filter these as noise.")
    parser.add_argument("--summary-only", action="store_true",
                        help="Print summary to stdout, do not write CSV.")
    parser.add_argument("--highlight", default=None, metavar="OUTFILE",
                        help="Write a copy of the modified workbook to OUTFILE with every "
                             "changed cell highlighted. Neither input file is modified.")
    parser.add_argument("--highlight-color", default="FF66CC", metavar="HEX",
                        help="Fill color for --highlight, as a 6- or 8-digit hex string "
                             "(default: FF66CC, hot pink). 6 digits are treated as RGB; "
                             "8 digits as AARRGGBB.")
    args = parser.parse_args(argv)

    for p in (args.original, args.modified):
        if not os.path.exists(p):
            print(f"FATAL: file not found: {p}", file=sys.stderr)
            return 1
        if not zipfile.is_zipfile(p):
            print(f"FATAL: not a valid .xlsx/.xlsm (ZIP) file: {p}", file=sys.stderr)
            return 1

    rows, summary = diff_workbooks(args.original, args.modified, args)
    if not args.summary_only:
        write_csv(rows, args.out)
        print(f"Wrote {args.out} ({len(rows)} rows)")
    print_summary(rows, summary, used_reference=bool(args.reference))

    if args.highlight:
        apply_highlight(args.modified, args.highlight, rows, args.highlight_color)

    return 0


if __name__ == "__main__":
    sys.exit(main())
