import io
import json
import os
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.oxml import parse_xml

from scripts.parse_acara_docx import main, parse_all, parse_docx, validate_dataset, verify

ROOT = Path(__file__).resolve().parents[1]
REFERENCE = ROOT / "data" / "acara-v9-f6-content-descriptions.json"


class WorktreeTempCase(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(dir=os.environ.get("TMPDIR"))
        self.addCleanup(temp.cleanup)
        self.directory = Path(temp.name)


class ParserTests(WorktreeTempCase):
    @staticmethod
    def table(doc, header, *rows):
        table = doc.add_table(rows=1, cols=len(header))
        for cell, value in zip(table.rows[0].cells, header):
            cell.text = value
        for text in rows:
            cells = table.add_row().cells
            cells[0].text = text
            if len(cells) > 1:
                cells[1].text = "Elaboration references AC9M6N99"
        return table

    def parse(self, doc):
        path = self.directory / "math.docx"
        doc.save(path)
        return parse_docx(path, "Mathematics", "Mathematics")

    def test_placement_controls_years_and_matching_repeats_combine(self):
        doc = Document()
        self.table(doc, ["Achievement standard"], "Ignore this AC9M6N98")
        self.table(doc, ["Strand: Number", "Years 3–4"], "Read numbers\nAC9M1N01")
        self.table(doc, ["Sub-strand: Comparing"], "Compare numbers AC9M1N02")
        self.table(doc, ["Strand: Number", "Years 1—2"], "Read numbers\nAC9M1N01")
        self.table(doc, ["Strand: Number", "Foundation to Year 2"], "Count\nAC9MFN01")

        records = {record["code"]: record for record in self.parse(doc)}
        self.assertEqual(set(records), {"AC9M1N01", "AC9M1N02", "AC9MFN01"})
        self.assertEqual(records["AC9M1N01"]["years"], ["1", "2", "3", "4"])
        self.assertIsNone(records["AC9M1N01"]["year"])
        self.assertEqual(records["AC9M1N02"]["years"], ["3", "4"])
        self.assertEqual(records["AC9M1N02"]["strand"], "Number")
        self.assertEqual(records["AC9MFN01"]["years"], ["F", "1", "2"])

    def test_preserves_math_and_word_text_nodes(self):
        doc = Document()
        table = self.table(doc, ["Strand: Number", "Year\u00a03"], "")
        paragraph = table.rows[1].cells[0].paragraphs[0]
        paragraph.add_run("Compare\tunit")
        paragraph.add_run()._r.append(parse_xml(
            '<w:noBreakHyphen xmlns:w="http://schemas.openxmlformats.org/'
            'wordprocessingml/2006/main"/>'
        ))
        paragraph.add_run("fractions\u202f")
        paragraph._p.append(parse_xml(
            '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
            '<m:f><m:num><m:r><m:t>1</m:t></m:r></m:num>'
            '<m:den><m:r><m:t>10</m:t></m:r></m:den></m:f></m:oMath>'
        ))
        paragraph.add_run().add_break()
        paragraph.add_run("AC9M3N02")

        record, = self.parse(doc)
        self.assertEqual(record["description"], "Compare unit-fractions 1/10")
        self.assertEqual(record["year"], "3")

    def test_new_strand_cannot_inherit_previous_year(self):
        for label in ("", "Year 7", "Years 6–2", "Foundation to Year 9"):
            with self.subTest(label=label):
                doc = Document()
                self.table(doc, ["Strand: Number", "Year 1"], "Count AC9M1N01")
                self.table(doc, ["Strand: Algebra", label], "Sort AC9M1A01")
                with self.assertRaisesRegex(ValueError, r"math.docx: table 2.*year label"):
                    self.parse(doc)

    def test_orphan_substrand_fails(self):
        doc = Document()
        self.table(doc, ["Sub-strand: Comparing"], "Compare numbers AC9M1N02")
        with self.assertRaisesRegex(ValueError, "sub-strand has no preceding strand"):
            self.parse(doc)

    def test_malformed_description_rows_fail_with_location(self):
        for text, error in (
            ("Compare AC9M1N01 and AC9M1N02", "exactly one AC9 code"),
            ("AC9M1N01", "must follow a description"),
            ("Compare AC9M1N01 trailing text", "must follow a description"),
        ):
            with self.subTest(text=text):
                doc = Document()
                self.table(doc, ["Strand: Number", "Year 1"], text)
                with self.assertRaisesRegex(ValueError, f"table 1, row 2:.*{error}"):
                    self.parse(doc)

    def test_duplicate_code_with_conflicting_description_fails(self):
        doc = Document()
        self.table(doc, ["Strand: Number", "Year 1"], "Count AC9M1N01")
        self.table(doc, ["Strand: Number", "Year 2"], "Compare AC9M1N01")
        with self.assertRaisesRegex(ValueError, "conflicting records for AC9M1N01"):
            self.parse(doc)

    def test_missing_invalid_and_empty_sources_report_the_file(self):
        path = self.directory / "english.docx"
        with self.assertRaisesRegex(ValueError, "missing DOCX file .*english.docx"):
            parse_all(self.directory)
        path.write_text("This is not a DOCX file.", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "english.docx: cannot read DOCX"):
            parse_all(self.directory)
        Document().save(path)
        with self.assertRaisesRegex(ValueError, "english.docx: no content descriptions"):
            parse_all(self.directory)


class DatasetTests(WorktreeTempCase):
    def setUp(self):
        super().setUp()
        self.records = json.loads(REFERENCE.read_text(encoding="utf-8"))

    def test_published_dataset_integrity(self):
        indexed = validate_dataset(self.records, REFERENCE)
        self.assertEqual(len(indexed), 614)
        self.assertEqual(indexed["AC9TDIFP01"]["years"], ["F"])
        self.assertIn("1/10", indexed["AC9M3N02"]["description"])

    def test_rejects_duplicate_codes_and_missing_subject_records(self):
        with self.assertRaisesRegex(ValueError, "duplicate code"):
            validate_dataset([self.records[1], *self.records[1:]], "duplicate")
        with self.assertRaisesRegex(ValueError, "English has 188 records, expected 189"):
            validate_dataset(self.records[1:], "incomplete")

    def test_rejects_schema_and_relationship_errors(self):
        for changes, error in (
            ({"source": "unexpected"}, "unexpected record fields"),
            ({"learningArea": "Mathematics"}, "invalid subject/learning area"),
            ({"description": " "}, "description must be non-empty"),
            ({"years": ["7"]}, "invalid F–6 years"),
            ({"years": ["1", "3"]}, "years must be contiguous"),
            ({"year": None}, "year is inconsistent"),
        ):
            with self.subTest(changes=changes):
                altered = [dict(self.records[0], **changes), *self.records[1:]]
                with self.assertRaisesRegex(ValueError, error):
                    validate_dataset(altered, "altered")

    def test_verify_accepts_reordering_and_reports_changed_fields(self):
        with redirect_stdout(io.StringIO()):
            verify(list(reversed(self.records)), REFERENCE)
        self.records[0]["description"] = "Changed"
        with self.assertRaisesRegex(ValueError, r"AC9E1LA01\.description"):
            verify(self.records, REFERENCE)

    def test_cli_preserves_existing_output_when_verification_fails(self):
        output = self.directory / "out.json"
        output.write_text("existing output", encoding="utf-8")
        self.records[0]["description"] = "Changed"
        stderr = io.StringIO()
        with patch("scripts.parse_acara_docx.parse_all", return_value=self.records):
            with redirect_stdout(io.StringIO()), redirect_stderr(stderr):
                with self.assertRaises(SystemExit) as exc:
                    main([str(self.directory), "-o", str(output), "--verify", str(REFERENCE)])
        self.assertEqual(exc.exception.code, 1)
        self.assertIn("AC9E1LA01.description", stderr.getvalue())
        self.assertEqual(output.read_text(encoding="utf-8"), "existing output")


if __name__ == "__main__":
    unittest.main()
