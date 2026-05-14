"""
xlsx-diff v0.1 — pre-alpha

Mechanical diff of two .xlsx / .xlsm files. Walks every cell in every sheet,
compares (formula, cached value, style index), and emits a structured CSV
listing every difference. Also diffs workbook-level definedNames and per-sheet
dataValidations.

⚠ v0.1 is the BatPaC-specific port. It hardcodes the BatPaC sheet list and
cross-references against `change_log.csv`. See PLAN.md for the generalization
roadmap (auto-discover sheets from workbook.xml, drop change_log requirement,
add CLI args, etc.).

For now this file is checked in as a working baseline to refactor from — NOT
as a finished tool.

Usage (BatPaC, today):  python3 xlsx_diff.py
Future usage (v0.2+):   python3 xlsx_diff.py orig.xlsx modified.xlsx --out diff.csv
"""

import csv, os, re, sys, zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(HERE, "BatPaC 5.2 2024-12-19.xlsm")
DST = os.path.join(HERE, "BatPaC 5.2 Dry Electrode.xlsm")
CHANGELOG = os.path.join(HERE, "change_log.csv")
OUT = os.path.join(HERE, "cell_diff.csv")

# Sheet name -> XML filename. Diff every sheet, not just the four we patched —
# so we'd catch any accidental cross-sheet leakage.
SHEET_FILES = {
    "About BatPaC":                  "xl/worksheets/sheet1.xml",
    "Dashboard":                     "xl/worksheets/sheet2.xml",
    "Summary of Results":            "xl/worksheets/sheet3.xml",
    "Materials Inventory":           "xl/worksheets/sheet4.xml",
    "MESC":                          "xl/worksheets/sheet5.xml",
    "Chem":                          "xl/worksheets/sheet6.xml",
    "Battery Design":                "xl/worksheets/sheet7.xml",
    "BMS":                           "xl/worksheets/sheet8.xml",
    "Cost Input":                    "xl/worksheets/sheet9.xml",
    "Manufacturing Costs":           "xl/worksheets/sheet10.xml",
    "Cost Breakdown":                "xl/worksheets/sheet11.xml",
    "Detailed Cost Breakdown":       "xl/worksheets/sheet12.xml",
    "Recycle":                       "xl/worksheets/sheet13.xml",
    "Thermal":                       "xl/worksheets/sheet14.xml",
    "USABC Data":                    "xl/worksheets/sheet15.xml",
    "Tool-CAM Cost":                 "xl/worksheets/sheet16.xml",
    "Tool-Generate Chem Couple":     "xl/worksheets/sheet17.xml",
    "Default Vehicle Configurations": "xl/worksheets/sheet18.xml",
    "Vehicle Considerations":        "xl/worksheets/sheet19.xml",
    "Lists":                         "xl/worksheets/sheet20.xml",
}


def parse_sheet(xml_bytes):
    """Return dict cell_addr -> {'formula': str|None, 'value': str|None, 'style': str}."""
    text = xml_bytes.decode("utf-8", errors="ignore")
    cells = {}
    # Match both self-closing and full <c> elements
    pattern = re.compile(
        r'<c r="([A-Z]+\d+)"([^>]*?)(/>|>(.*?)</c>)',
        re.DOTALL
    )
    for m in pattern.finditer(text):
        addr = m.group(1)
        attrs = m.group(2)
        body = m.group(4) or ""
        # Style index (default 0 if not present)
        ms = re.search(r'\bs="(\d+)"', attrs)
        style = ms.group(1) if ms else "0"
        # Formula
        mf = re.search(r'<f[^>]*>(.*?)</f>', body, re.DOTALL)
        formula = mf.group(1) if mf else None
        # Cached value (or inline string)
        mv = re.search(r'<v>(.*?)</v>', body)
        value = mv.group(1) if mv else None
        mi = re.search(r'<is>.*?<t[^>]*>(.*?)</t>.*?</is>', body, re.DOTALL)
        if mi and value is None:
            value = f"[inlineStr] {mi.group(1)}"
        cells[addr] = {"formula": formula, "value": value, "style": style}
    return cells


def parse_defined_names(workbook_xml):
    """Return dict name -> target."""
    text = workbook_xml.decode("utf-8", errors="ignore")
    out = {}
    for m in re.finditer(r'<definedName name="([^"]+)"[^>]*>([^<]*)</definedName>', text):
        out[m.group(1)] = m.group(2)
    return out


def parse_data_validations(sheet_xml):
    """Return list of sqref strings (cell ranges) that have validations."""
    text = sheet_xml.decode("utf-8", errors="ignore")
    out = []
    for m in re.finditer(r'<dataValidation[^>]*sqref="([^"]+)"', text):
        out.append(m.group(1))
    return sorted(out)


def load_expected_diffs(changelog_path):
    """Read change_log.csv and return set of (sheet, cell) pairs claimed to be changed."""
    expected = set()
    with open(changelog_path) as f:
        for r in csv.DictReader(f):
            sheet = r["Sheet"]
            cell = r["Cell"]
            # Expand "G363:M363 (7 cols)" → 7 cells
            m = re.match(r"^([A-Z])(\d+):([A-Z])(\d+)", cell)
            if m:
                c1, r1, c2, r2 = m.groups()
                for c in range(ord(c1), ord(c2) + 1):
                    expected.add((sheet, f"{chr(c)}{r1}"))
            else:
                expected.add((sheet, cell))
    return expected


def main():
    if not os.path.exists(SRC) or not os.path.exists(DST):
        print("FATAL: source or patched file missing", file=sys.stderr)
        return 1

    expected = load_expected_diffs(CHANGELOG)
    print(f"Expected diffs (from change_log.csv): {len(expected)}")

    # Open both files
    z_src = zipfile.ZipFile(SRC)
    z_dst = zipfile.ZipFile(DST)

    rows = []
    summary = {}

    # ----- Per-sheet cell diff -----
    for sheet_name, sheet_path in SHEET_FILES.items():
        try:
            src_xml = z_src.read(sheet_path)
            dst_xml = z_dst.read(sheet_path)
        except KeyError:
            continue
        src_cells = parse_sheet(src_xml)
        dst_cells = parse_sheet(dst_xml)
        all_addrs = sorted(set(src_cells) | set(dst_cells), key=lambda a: (int(re.match(r'[A-Z]+(\d+)', a).group(1)), a))
        sheet_diffs = 0
        empty_drops = 0
        for addr in all_addrs:
            s = src_cells.get(addr)
            d = dst_cells.get(addr)
            if s == d:
                continue
            # Filter noise: empty placeholder cells (no formula/value) that get dropped
            # when the patcher wholesale-replaces a row (e.g. Dashboard rows 125/127).
            # These were formatting reservations, not data.
            def is_empty(c):
                return c is not None and not c["formula"] and not c["value"]
            if (s is None and is_empty(d)) or (d is None and is_empty(s)):
                empty_drops += 1
                continue
            diff_types = []
            if s is None:
                diff_types.append("NEW_CELL")
            elif d is None:
                diff_types.append("REMOVED_CELL")
            else:
                if s["formula"] != d["formula"]:
                    diff_types.append("FORMULA")
                if s["value"] != d["value"]:
                    diff_types.append("VALUE")
                if s["style"] != d["style"]:
                    diff_types.append("STYLE")
            if not diff_types:
                continue
            in_log = "EXPECTED" if (sheet_name, addr) in expected else "UNEXPECTED"
            rows.append({
                "Sheet": sheet_name, "Cell": addr,
                "Change": "+".join(diff_types),
                "In change_log": in_log,
                "Orig Formula": (s["formula"] if s else "")[:120] if s and s["formula"] else "",
                "New Formula":  (d["formula"] if d else "")[:120] if d and d["formula"] else "",
                "Orig Value":   (s["value"] if s else "") or "",
                "New Value":    (d["value"] if d else "") or "",
                "Orig Style":   (s["style"] if s else ""),
                "New Style":    (d["style"] if d else ""),
            })
            sheet_diffs += 1
        if sheet_diffs:
            note = f" (+ {empty_drops} empty-cell drops filtered as noise)" if empty_drops else ""
            summary[sheet_name] = f"{sheet_diffs}{note}"

    # ----- Workbook defined names -----
    src_dn = parse_defined_names(z_src.read("xl/workbook.xml"))
    dst_dn = parse_defined_names(z_dst.read("xl/workbook.xml"))
    dn_diffs = 0
    for name in sorted(set(src_dn) | set(dst_dn)):
        if src_dn.get(name) == dst_dn.get(name):
            continue
        kind = "NEW" if name not in src_dn else ("REMOVED" if name not in dst_dn else "MODIFIED")
        in_log = "EXPECTED" if ("(workbook.xml)", name) in expected else "UNEXPECTED"
        rows.append({
            "Sheet": "(workbook.xml)", "Cell": name,
            "Change": f"DEFINED_NAME_{kind}",
            "In change_log": in_log,
            "Orig Formula": "", "New Formula": "",
            "Orig Value": src_dn.get(name, ""),
            "New Value": dst_dn.get(name, ""),
            "Orig Style": "", "New Style": "",
        })
        dn_diffs += 1
    if dn_diffs:
        summary["(workbook.xml definedNames)"] = dn_diffs

    # ----- Data validations on Dashboard -----
    src_dv = parse_data_validations(z_src.read("xl/worksheets/sheet2.xml"))
    dst_dv = parse_data_validations(z_dst.read("xl/worksheets/sheet2.xml"))
    new_dvs = set(dst_dv) - set(src_dv)
    rem_dvs = set(src_dv) - set(dst_dv)
    for sqref in sorted(new_dvs):
        rows.append({
            "Sheet": "Dashboard", "Cell": sqref,
            "Change": "NEW_DATA_VALIDATION",
            "In change_log": "EXPECTED" if any(c in sqref for c in ("D125", "D127")) else "UNEXPECTED",
            "Orig Formula": "", "New Formula": "",
            "Orig Value": "", "New Value": "(validation added)",
            "Orig Style": "", "New Style": "",
        })
    for sqref in sorted(rem_dvs):
        rows.append({
            "Sheet": "Dashboard", "Cell": sqref,
            "Change": "REMOVED_DATA_VALIDATION",
            "In change_log": "UNEXPECTED",
            "Orig Formula": "", "New Formula": "",
            "Orig Value": "(validation removed)", "New Value": "",
            "Orig Style": "", "New Style": "",
        })
    if new_dvs or rem_dvs:
        summary["Dashboard dataValidations"] = len(new_dvs) + len(rem_dvs)

    z_src.close()
    z_dst.close()

    # ----- Cross-reference: expected diffs not seen in file -----
    seen = set((r["Sheet"], r["Cell"]) for r in rows)
    missing_from_diff = expected - seen
    for sheet, cell in sorted(missing_from_diff):
        # Skip the (workbook.xml) defined-name rows — they appear in expected with the name as cell
        rows.append({
            "Sheet": sheet, "Cell": cell,
            "Change": "MISSING_FROM_DIFF",
            "In change_log": "EXPECTED — but no diff detected",
            "Orig Formula": "", "New Formula": "",
            "Orig Value": "", "New Value": "",
            "Orig Style": "", "New Style": "",
        })

    # ----- Write CSV -----
    cols = ["Sheet", "Cell", "Change", "In change_log",
            "Orig Formula", "New Formula", "Orig Value", "New Value",
            "Orig Style", "New Style"]
    with open(OUT, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for r in rows:
            w.writerow(r)
    print(f"\nWrote {OUT} ({len(rows)} rows)")

    # ----- Summary -----
    print("\nDiff summary by sheet:")
    for sheet, n in summary.items():
        print(f"  {sheet}: {n} diffs")

    # Categorize: expected vs unexpected
    counts = {"EXPECTED": 0, "UNEXPECTED": 0, "MISSING": 0}
    for r in rows:
        if r["In change_log"].startswith("EXPECTED — but"):
            counts["MISSING"] += 1
        elif r["In change_log"] == "EXPECTED":
            counts["EXPECTED"] += 1
        else:
            counts["UNEXPECTED"] += 1
    print(f"\nReconciliation against change_log.csv:")
    print(f"  ✅ EXPECTED (diff in file matches log entry):   {counts['EXPECTED']}")
    print(f"  ⚠️  UNEXPECTED (diff in file, NOT in log):       {counts['UNEXPECTED']}")
    print(f"  ⚠️  MISSING (in log, no diff in file):            {counts['MISSING']}")

    # Print unexpected diff details (these are the ones to investigate)
    if counts["UNEXPECTED"]:
        print(f"\nUNEXPECTED diffs (first 30):")
        n = 0
        for r in rows:
            if r["In change_log"] == "UNEXPECTED" and n < 30:
                of = r["Orig Formula"][:60] if r["Orig Formula"] else ""
                nf = r["New Formula"][:60] if r["New Formula"] else ""
                print(f"  {r['Sheet']}!{r['Cell']:6} [{r['Change']:25}] orig={of!r:65} new={nf!r}")
                n += 1
        if counts["UNEXPECTED"] > 30:
            print(f"  ... and {counts['UNEXPECTED'] - 30} more in {OUT}")

    if counts["MISSING"]:
        print(f"\nMISSING diffs (claimed in log but no actual difference):")
        for r in rows:
            if r["In change_log"].startswith("EXPECTED — but"):
                print(f"  {r['Sheet']}!{r['Cell']}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
