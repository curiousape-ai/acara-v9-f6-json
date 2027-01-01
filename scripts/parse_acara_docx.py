#!/usr/bin/env python3
"""Parse Australian Curriculum v9 F-6 content descriptions from ACARA's
official DOCX downloads into a flat JSON dataset.

Reproducibility script for the `acara-v9-f6-json` dataset. Given the seven
official curriculum-content DOCX files (URLs below), it extracts every
content description with its AC9 code, strand, year level(s), subject and
learning area.

Method
------
Each DOCX lays out content descriptions in tables. A table whose header row
begins "Strand: <name>" starts a new strand; the same header row carries the
year label ("Foundation", "Year 3", "Years 1-2"). Tables headed
"Sub-strand: <name>" continue the current strand and year. Within a content
table, the first cell of each body row holds the description text followed by
its AC9 code, usually on its own line; codes are matched with the regex
\\bAC9[A-Z0-9]+\\b. Year levels are taken from the table's year label - the
document's own placement of each code - not inferred from the code string.

Australian Curriculum v9 (c) ACARA (Australian Curriculum, Assessment and
Reporting Authority), licensed CC BY 4.0. This script is MIT licensed.

Usage
-----
    python parse_acara_docx.py <docx-dir> -o out.json
    python parse_acara_docx.py <docx-dir> --verify reference.json

<docx-dir> must contain the seven files named as in DOCX_SOURCES keys
(e.g. mathematics.docx). Download them from the URLs in DOCX_SOURCES.
Requires: python-docx  (pip install python-docx)
"""

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path
from zipfile import BadZipFile

try:
    from docx import Document
    from docx.opc.exceptions import PackageNotFoundError
    from lxml.etree import XMLSyntaxError
except ImportError:  # pragma: no cover
    sys.exit("python-docx is required: pip install python-docx")

# Official ACARA download URLs, as published on v9.australiancurriculum.edu.au
# (the v9. host 301-redirects to www.; both work). Verified 2026-07-09.
_BASE = ("https://www.australiancurriculum.edu.au/content/dam/en/curriculum/"
         "ac-version-9/downloads")
DOCX_SOURCES = {
    "english": {
        "url": f"{_BASE}/english/english-curriculum-content-f-6-v9.docx",
        "subject": "English",
        "learningArea": "English",
    },
    "mathematics": {
        "url": f"{_BASE}/mathematics/mathematics-curriculum-content-f-6-v9.docx",
        "subject": "Mathematics",
        "learningArea": "Mathematics",
    },
    "science": {
        "url": f"{_BASE}/science/science-curriculum-content-f-6-v9.docx",
        "subject": "Science",
        "learningArea": "Science",
    },
    "health-and-physical-education": {
        "url": (f"{_BASE}/health-and-physical-education/"
                "health-and-physical-education-curriculum-content-f-6-v9.docx"),
        "subject": "Health and Physical Education",
        "learningArea": "Health and Physical Education",
    },
    "hass": {
        "url": (f"{_BASE}/humanities-and-social-sciences/hass-f-6/"
                "humanities-and-social-sciences-hass-f-6-curriculum-content-v9.docx"),
        "subject": "HASS F-6",
        "learningArea": "Humanities and Social Sciences",
    },
    "digital-technologies": {
        "url": (f"{_BASE}/technologies/digital-technologies/"
                "technologies-digital-technologies-curriculum-content-f-6-v9.docx"),
        "subject": "Digital Technologies",
        "learningArea": "Technologies",
    },
    "design-and-technologies": {
        "url": (f"{_BASE}/technologies/design-and-technologies/"
                "technologies-design-and-technologies-curriculum-content-f-6-v9.docx"),
        "subject": "Design and Technologies",
        "learningArea": "Technologies",
    },
}

CODE_RE = re.compile(r"\bAC9[A-Z0-9]+\b")
F6_SET = ["F", "1", "2", "3", "4", "5", "6"]

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
_SPACE_RE = re.compile("[\u00a0\u2007\u2009\u202f]")


def _walk_text(el, seg):
    """Depth-first text extraction handling OMML fractions and hyphens."""
    if el.tag == _M + "f":  # OMML fraction -> 'numerator/denominator'
        num, den = el.find(_M + "num"), el.find(_M + "den")
        if num is not None and den is not None:
            n = "".join(t.text or "" for t in num.iter(_M + "t"))
            d = "".join(t.text or "" for t in den.iter(_M + "t"))
            seg.append(f"{n}/{d}")
        return  # do not descend: fraction already rendered
    if el.tag in (_W + "t", _M + "t"):
        if el.text:
            seg.append(el.text)
        return
    if el.tag == _W + "noBreakHyphen":
        seg.append("-")
        return
    if el.tag == _W + "tab":
        seg.append(" ")
        return
    if el.tag in (_W + "br", _W + "cr"):
        seg.append("\n")
        return
    for child in el:
        _walk_text(child, seg)


def cell_text(cell):
    """Cell text including OMML equation fractions (rendered as 'n/d').

    python-docx's cell.text silently drops math runs, which ACARA uses for
    fractions (e.g. in AC9M3N02). This walks the raw XML instead.
    """
    paragraphs = []
    for p in cell._tc.iter(_W + "p"):
        seg = []
        _walk_text(p, seg)
        paragraphs.append("".join(seg))
    return "\n".join(paragraphs)


def clean_text(text):
    """Normalise unicode spaces to ASCII and collapse runs of spaces."""
    text = _SPACE_RE.sub(" ", text)
    text = re.sub(r" {2,}", " ", text)
    return text.strip()


def parse_year_label(label):
    """'Foundation' -> ['F']; 'Year 3' -> ['3']; 'Years 1-2' -> ['1','2'].

    Handles hyphen, en dash and em dash; 'Foundation to Year 2' -> F,1,2.
    Returns None if the label is not a year label.
    """
    label = clean_text(label)
    if not label:
        return None
    if re.fullmatch(r"Foundation( [Yy]ear)?", label):
        return ["F"]
    m = re.fullmatch(r"Foundation to Year ([1-6])", label)
    if m:
        end = F6_SET.index(m.group(1))
        return F6_SET[: end + 1]
    m = re.fullmatch(r"Year ([1-6])", label)
    if m:
        return [m.group(1)]
    m = re.fullmatch(r"Years ([1-6])\s*[-–—]\s*([1-6])", label)
    if m:
        i, j = F6_SET.index(m.group(1)), F6_SET.index(m.group(2))
        return F6_SET[i : j + 1] if i <= j else None
    return None


def parse_docx(path, subject, learning_area):
    """Extract content-description records from one curriculum DOCX."""
    try:
        doc = Document(str(path))
    except (PackageNotFoundError, BadZipFile, XMLSyntaxError, KeyError,
            ValueError, OSError) as exc:
        raise ValueError(f"{path}: cannot read DOCX ({exc})") from exc

    records = {}
    strand = None
    years = None
    for table_number, table in enumerate(doc.tables, 1):
        rows = iter(table.rows)
        header = next(rows, None)
        if header is None:
            continue
        header_cells = [clean_text(cell.text) for cell in header.cells]
        location = f"{path}: table {table_number}"
        strand_cells = {c for c in header_cells if c.startswith("Strand:")}
        if strand_cells:
            if len(strand_cells) != 1:
                raise ValueError(f"{location}: conflicting strand headers")
            strand = next(iter(strand_cells)).split(":", 1)[1].strip()
            year_labels = {tuple(y) for c in header_cells if (y := parse_year_label(c))}
            if not strand or len(year_labels) != 1:
                raise ValueError(f"{location}: expected a strand and one F–6 year label")
            years = next(iter(year_labels))
        elif any(c.startswith("Sub-strand:") for c in header_cells):
            if strand is None:
                raise ValueError(f"{location}: sub-strand has no preceding strand")
        else:
            continue  # year-level descriptions, achievement standards, etc.
        for row_number, row in enumerate(rows, 2):
            if not row.cells:
                continue
            cell = clean_text(cell_text(row.cells[0]))
            codes = list(CODE_RE.finditer(cell))
            if not codes:
                continue
            row_location = f"{location}, row {row_number}"
            if len(codes) != 1:
                raise ValueError(f"{row_location}: expected exactly one AC9 code")
            match = codes[0]
            code = match.group()
            description = clean_text(cell[:match.start()])
            if not description or cell[match.end():].strip():
                raise ValueError(f"{row_location}: {code} must follow a description")
            if code in records:
                previous = records[code]
                if (previous["description"], previous["strand"]) != (description, strand):
                    raise ValueError(f"{row_location}: conflicting records for {code}")
                previous["years"].extend(y for y in years if y not in previous["years"])
                continue
            records[code] = {
                "code": code,
                "learningArea": learning_area,
                "subject": subject,
                "strand": strand,
                "year": None,  # set below
                "description": description,
                "years": list(years),
            }
    for rec in records.values():
        rec["years"].sort(key=F6_SET.index)
        rec["year"] = rec["years"][0] if len(rec["years"]) == 1 else None
    return list(records.values())


def parse_all(docx_dir):
    docx_dir = Path(docx_dir)
    out = []
    for stem, cfg in DOCX_SOURCES.items():
        path = docx_dir / f"{stem}.docx"
        if not path.is_file():
            raise ValueError(f"missing DOCX file {path} - download it from {cfg['url']}")
        records = parse_docx(path, cfg["subject"], cfg["learningArea"])
        if not records:
            raise ValueError(f"{path}: no content descriptions found")
        out.extend(records)
    return out


SUBJECT_COUNTS = {
    "English": 189,
    "Mathematics": 139,
    "Science": 77,
    "Health and Physical Education": 59,
    "HASS F-6": 84,
    "Digital Technologies": 38,
    "Design and Technologies": 28,
}
RECORD_FIELDS = {"code", "learningArea", "subject", "strand", "year",
                 "description", "years"}


def validate_dataset(records, source):
    """Validate the published F–6 release and index it by unique code."""
    if not isinstance(records, list):
        raise ValueError(f"{source}: expected an array of records")
    areas = {cfg["subject"]: cfg["learningArea"] for cfg in DOCX_SOURCES.values()}
    indexed = {}
    counts = Counter()
    for position, record in enumerate(records, 1):
        location = f"{source}: record {position}"
        if not isinstance(record, dict) or record.keys() != RECORD_FIELDS:
            raise ValueError(f"{location}: unexpected record fields")
        code = record["code"]
        if not isinstance(code, str) or not CODE_RE.fullmatch(code):
            raise ValueError(f"{location}: invalid AC9 code {code!r}")
        location = f"{location} ({code})"
        if code in indexed:
            raise ValueError(f"{location}: duplicate code")
        subject = record["subject"]
        if (not isinstance(subject, str) or subject not in areas
                or record["learningArea"] != areas[subject]):
            raise ValueError(f"{location}: invalid subject/learning area pairing")
        for field in ("strand", "description"):
            value = record[field]
            if not isinstance(value, str) or not value.strip():
                raise ValueError(f"{location}: {field} must be non-empty text")
        years = record["years"]
        if not isinstance(years, list) or not years or any(y not in F6_SET for y in years):
            raise ValueError(f"{location}: invalid F–6 years {years!r}")
        start = F6_SET.index(years[0])
        if years != F6_SET[start:start + len(years)]:
            raise ValueError(f"{location}: years must be contiguous and in F–6 order")
        if record["year"] != (years[0] if len(years) == 1 else None):
            raise ValueError(f"{location}: year is inconsistent with years")
        indexed[code] = record
        counts[subject] += 1
    for subject, expected in SUBJECT_COUNTS.items():
        if counts[subject] != expected:
            raise ValueError(f"{source}: {subject} has {counts[subject]} records, expected {expected}")
    return indexed


def verify(records, reference_path):
    """Check that parsed records exactly reproduce the published dataset."""
    try:
        with open(reference_path, encoding="utf-8") as f:
            reference = json.load(f)
    except (ValueError, OSError) as exc:
        raise ValueError(f"{reference_path}: cannot read reference JSON ({exc})") from exc

    expected = validate_dataset(reference, reference_path)
    parsed = validate_dataset(records, "parsed dataset")
    missing = sorted(expected.keys() - parsed.keys())
    extra = sorted(parsed.keys() - expected.keys())
    if missing or extra:
        raise ValueError(f"code sets differ: missing {missing}, unexpected {extra}")
    diffs = [
        f"{code}.{field}: reference={record[field]!r}, parsed={parsed[code][field]!r}"
        for code, record in expected.items()
        for field in sorted(RECORD_FIELDS)
        if record[field] != parsed[code][field]
    ]
    if diffs:
        raise ValueError("dataset differs from reference:\n  " + "\n  ".join(diffs))
    print(f"PASS: {len(records)} records exactly reproduce the reference dataset "
          "(all fields, order-independent).")
    return diffs


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("docx_dir", help="directory containing the seven DOCX files")
    ap.add_argument("-o", "--output", help="write records to this JSON file")
    ap.add_argument("--verify", metavar="REFERENCE_JSON",
                    help="check that output reproduces the published dataset")
    args = ap.parse_args(argv)

    try:
        records = parse_all(args.docx_dir)
        validate_dataset(records, "parsed dataset")
        order = {cfg["subject"]: i for i, cfg in enumerate(DOCX_SOURCES.values())}
        records.sort(key=lambda r: (order[r["subject"]], r["code"]))
        print(f"parsed {len(records)} content descriptions "
              f"across {len({r['subject'] for r in records})} subjects")
        if args.verify:
            verify(records, args.verify)
        if args.output:
            with open(args.output, "w", encoding="utf-8") as f:
                json.dump(records, f, indent=1, ensure_ascii=False)
                f.write("\n")
            print(f"wrote {args.output}")
    except (OSError, ValueError) as exc:
        ap.exit(1, f"error: {exc}\n")


if __name__ == "__main__":
    main()
