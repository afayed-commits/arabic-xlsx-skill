#!/usr/bin/env python3
"""Audit an Arabic .xlsx workbook before delivery. Standard library only.

Checks:
  1. Every worksheet has the right-to-left view flag set.
  2. Workbook XML contains no `_xlfn` prefixes, no post-2007 function names
     that commonly produce #NAME? when written programmatically, and no
     literal #REF! / #NAME? errors.
  3. Chart XML (if any): text categories use <strRef>, not <numRef>.

Usage:  python3 audit_arabic_xlsx.py file.xlsx [more.xlsx ...]
Exit code 0 = clean, 1 = problems found, 2 = could not read a file.
This script only reads; it never modifies the workbook.
"""

import re
import sys
import zipfile

MODERN_FUNCTIONS = [
    "XLOOKUP", "FILTER", "TEXTJOIN", "ENCODEURL", "IFS", "MAXIFS",
    "MINIFS", "CONCAT", "SWITCH", "SORT", "UNIQUE", "SEQUENCE",
    "LET", "LAMBDA", "TEXTSPLIT", "TEXTBEFORE", "TEXTAFTER",
]
ERROR_LITERALS = ["#REF!", "#NAME?", "#VALUE!", "#DIV/0!"]


def audit(path):
    problems = []
    try:
        zf = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as exc:
        print(f"{path}: cannot read ({exc})")
        return 2

    names = zf.namelist()

    # 1. Right-to-left flag on every sheet.
    sheets = [n for n in names
              if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]
    if not sheets:
        problems.append("no worksheets found — is this a real .xlsx?")
    for sheet in sorted(sheets):
        xml = zf.read(sheet).decode("utf-8", "replace")
        if 'rightToLeft="1"' not in xml and "rightToLeft='1'" not in xml:
            problems.append(f"{sheet}: rightToLeft flag missing")

    # 2. Scan all XML parts for _xlfn, modern functions, error literals.
    pattern = re.compile(
        r"(_xlfn\.|" + "|".join(MODERN_FUNCTIONS) + r"\s*\(|"
        + "|".join(re.escape(e) for e in ERROR_LITERALS) + r")")
    for name in names:
        if not name.endswith(".xml"):
            continue
        xml = zf.read(name).decode("utf-8", "replace")
        for match in sorted(set(pattern.findall(xml))):
            problems.append(f"{name}: found {match!r}")

    # 3. Chart category references must be strRef for text categories.
    for name in names:
        if re.match(r"xl/charts/chart\d+\.xml$", name):
            xml = zf.read(name).decode("utf-8", "replace")
            if "<cat><numRef>" in xml:
                problems.append(
                    f"{name}: categories stored as <numRef>; "
                    "text categories need <strRef> or Excel may repair")

    if problems:
        print(f"{path}: {len(problems)} problem(s)")
        for problem in problems:
            print(f"  - {problem}")
        return 1
    print(f"{path}: clean ({len(sheets)} sheet(s), RTL set, no _xlfn/modern "
          "functions or error literals)")
    return 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(2)
    sys.exit(max(audit(p) for p in sys.argv[1:]))
