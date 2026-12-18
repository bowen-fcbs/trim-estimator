"""Tests for takeoff_to_quote.py. All data here is made up; never commit customer takeoffs.

Run:  python3 -m unittest templates/test_takeoff_to_quote.py   (or: python3 -m pytest templates)
"""
import csv
import os
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import openpyxl  # noqa: E402

import takeoff_to_quote as tq  # noqa: E402


def make_xlsx(path, sheets):
    """sheets: {name: [row, ...]} -> xlsx file."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        for row in rows:
            ws.append(row)
    wb.save(path)
    return path


def run_import(path, **kw):
    stats = {}
    lines, info, job = tq.import_files([path], stats=stats, **kw)
    return lines, info, job, stats


def by_desc(lines, text):
    hits = [ln for ln in lines if text in ln["desc"]]
    assert hits, f"no line with {text!r}: {[ln['desc'] for ln in lines]}"
    return hits[0]


class ClassifyTests(unittest.TestCase):
    def code(self, desc, header="", sheet=""):
        return tq.classify(desc, "", header, sheet)[0][:8]

    def test_trim_and_doors(self):
        self.assertEqual(self.code("BASE - 1x10 POPLAR BASE", sheet="INTERIOR"), "06 20 00")
        self.assertEqual(self.code("3068 LH PREHUNG 2-PANEL"), "08 17 43")
        self.assertEqual(self.code("3068 FIBERGLASS ENTRY DOOR"), "08 17 13")
        self.assertEqual(self.code("PASSAGE LEVER SATIN NICKEL"), "08 71 00")
        self.assertEqual(self.code("GRAB BAR 36 IN"), "10 28 00")

    def test_casing_under_a_doors_header_is_trim(self):
        self.assertEqual(self.code("DOOR CASING 2-1/4 COLONIAL", header="DOORS"), "06 20 00")
        self.assertEqual(self.code("CASING 1024 POPLAR", header="DOOR CSG"), "06 20 00")

    def test_trim_header_wins_over_window_unit(self):
        self.assertEqual(self.code("WINDOW TYPE A", header="WOOD WINDOW CASING AND TRIMS"), "06 20 00")

    def test_profile_numbers_are_not_door_sizes(self):
        self.assertEqual(self.code("3972 BRICK MOULD"), "06 20 00")
        self.assertEqual(self.code("FC3972BM", header="WINDOW HEAD"), "06 20 00")

    def test_back_band_is_interior(self):
        self.assertEqual(self.code("RADIUS JAMB", header="RADIUS BACK BAND"), "06 20 00")
        self.assertEqual(self.code("5/4 X 8 PVC BAND BOARD", sheet="EXTERIOR"), "06 20 13")

    def test_sheet_domains(self):
        self.assertEqual(self.code("2X4X8 SPF STUD", sheet="FRAMING"), "06 10 00")
        self.assertEqual(self.code("1-3/4 X 11-7/8 LVL", sheet="FRAMING"), "06 17 00")
        self.assertEqual(self.code("HARDIE PLANK LAP 8.25", sheet="EXTERIOR"), "07 46 00")
        self.assertEqual(self.code("SOMETHING UNKNOWN", sheet="EXTERIOR"), "06 20 13")
        self.assertEqual(self.code("SOMETHING UNKNOWN"), "")


class HelperTests(unittest.TestCase):
    def test_fmt_dim(self):
        self.assertEqual(tq.fmt_dim(36, "width (in)"), "3'-0\"")
        self.assertEqual(tq.fmt_dim(84, "height"), "7'-0\"")
        self.assertEqual(tq.fmt_dim(3.33, "width"), "3'-4\"")
        self.assertEqual(tq.fmt_dim(7.5, "height"), "7'-6\"")
        self.assertEqual(tq.fmt_dim("3/0", "width"), "3/0")

    def test_split_remark(self):
        self.assertEqual(tq.split_remark("BASE - 1F  (CONFIRM PROFILE)"), ("BASE - 1F", "CONFIRM PROFILE"))
        self.assertEqual(tq.split_remark("BASE (1F)"), ("BASE (1F)", ""))

    def test_name_from_file(self):
        self.assertEqual(tq.name_from_file("/x/Oak_Hall_TAKEOFF_EXCEL.xlsx"), "Oak Hall")
        self.assertEqual(tq.name_from_file("Pine Court Takeoff rev2.xlsx"), "Pine Court")

    def test_csi_from_value(self):
        self.assertTrue(tq.csi_from_value("08 71 00").startswith("08 71 00 "))
        self.assertTrue(tq.csi_from_value("087100").startswith("08 71 00 "))
        self.assertEqual(tq.csi_from_value("Door hardware"), "")


class HeelcutStyleTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        hdr = ["SKU", "QTY", "WASTE %", "QTY W/ WASTE", "UOM", "NOTES", "SHEETS"]
        self.path = make_xlsx(os.path.join(self.tmp, "Sample Takeoff.xlsx"), {
            "Estimator Review": [["Project", "Sample Cottage"], ["Prepared by", "Test Estimator"]],
            "INTERIOR": [
                ["SAMPLE COTTAGE - INTERIOR"],
                hdr,
                ["BASE"],
                ["18P", 100, 0.1, 110, "LF", "BASE - 1F  (CONFIRM PROFILE WITH GC)", "A2.1"],
                ["FC6003QR", 50, 0.1, None, "LF", "SHOE - 1F", "A2.1"],
                ["DOORS"],
                ["3068 LH", 2, None, None, "EA", "#01 HALL TO BATH", None],
                ["CLOSET ROD", 0, None, None, "EA", "NOT USED", None],
                ["MYSTERY ITEM", 3, None, None, "BAG", "SOMETHING", None],
            ],
        })

    def test_lines(self):
        lines, info, job, stats = run_import(self.path)
        self.assertEqual(len(lines), 4)
        base = by_desc(lines, "BASE - 1F")
        self.assertEqual(base["desc"], "18P - BASE - 1F")  # remark stripped from the customer text
        self.assertEqual(base["qty"], 110)  # QTY W/ WASTE wins
        self.assertIn("CONFIRM PROFILE WITH GC", base["int_note"])
        self.assertTrue(any(f.startswith("check note") for f in base["flags"]))
        self.assertTrue(base["csi"].startswith("06 20 00"))
        shoe = by_desc(lines, "SHOE")
        self.assertEqual(shoe["qty"], 55)  # 50 + 10% computed when QTY W/ WASTE is blank
        door = by_desc(lines, "3068")
        self.assertTrue(door["csi"].startswith("08 17 43"))
        odd = by_desc(lines, "MYSTERY")
        self.assertIn("UOM 'BAG' is not on the template list", odd["flags"])
        self.assertEqual(len(stats["zero_qty"]), 1)
        self.assertEqual(job.get("job"), "Sample Cottage")
        self.assertTrue(any("Estimator Review: skipped" in s for s in info))


class DoorScheduleTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.path = make_xlsx(os.path.join(self.tmp, "doors.xlsx"), {
            "Door Schedule": [
                ["INTERIOR DOOR SCHEDULE"],
                ["Door #", "Type", "Width (in)", "Height (in)", "Thickness", "HW Set", "Casing LF", "Notes"],
                ["101", "A", 36, 84, "1-3/4", "HW1", 17, None],
                ["102", "A", 36, 84, "1-3/4", "HW1", 17, None],
                ["103", "B", 30, 84, "1-3/4", "HW2", 17, "Confirm swing"],
                ["104", "A", 36, 96, "1-3/4", "HW1", 18, None],
                ["TOTAL", None, None, None, None, None, 69, None],
            ],
        })

    def test_grouping(self):
        lines, info, job, stats = run_import(self.path)
        doors = [ln for ln in lines if ln["uom"] == "EA"]
        self.assertEqual(len(doors), 3)
        a = by_desc(doors, "3'-0\" x 7'-0\"")
        self.assertEqual(a["qty"], 2)
        self.assertEqual(a["mark"], "Type A")
        self.assertEqual(a["cust_note"], "Openings: 101, 102")
        self.assertIn("1-3/4 thick", a["desc"])
        b = by_desc(doors, "2'-6\"")
        self.assertTrue(b["flags"])  # 'Confirm swing'
        sets = {ln["mark"]: ln for ln in lines if ln["uom"] == "SET"}
        self.assertEqual(sets["HW1"]["qty"], 3)
        self.assertEqual(sets["HW1"]["group"], "")  # blank on purpose: estimator decides Base / Excluded
        self.assertTrue(any("casing lf" in x for x in stats["ignored_numeric"]))


class HeaderlessTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.path = make_xlsx(os.path.join(self.tmp, "planswift.xlsx"), {
            "Export": [
                ["3 - Windows", 6],
                ["3.1 - Single Windows", 6],
                ["Window Type A - ", 4, 4, "EA", None, "3.1 - Single Windows", "Single Windows", "A101"],
                ["Window Type B - ", 2, 2, "EA", None, "3.1 - Single Windows", "Single Windows", "A102"],
                ["TRIM"],
                ["CASING", "2-1/4 COLONIAL", 300, "LF"],
                ["SILL", "5/4 X 6 POPLAR", 42],
            ],
        })

    def test_rows(self):
        lines, info, job, stats = run_import(self.path)
        self.assertEqual(len(lines), 4)
        a = by_desc(lines, "Window Type A")
        self.assertTrue(a["csi"].startswith("08 50 00"))
        self.assertEqual((a["qty"], a["uom"]), (4, "EA"))
        self.assertEqual(a["int_note"], "3.1 - Single Windows; A101")  # repeated folder name dropped
        casing = by_desc(lines, "CASING")
        self.assertEqual(casing["desc"], "CASING - 2-1/4 COLONIAL")
        self.assertTrue(casing["csi"].startswith("06 20 00"))
        sill = by_desc(lines, "SILL")
        self.assertIn("no UOM", sill["flags"])


class GenericListTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.csv_path = os.path.join(self.tmp, "list.csv")
        with open(self.csv_path, "w", newline="") as f:
            w = csv.writer(f)
            w.writerow(["Description", "Qty", "UOM", "Building", "CSI", "Alternate"])
            w.writerow(["Grab bar 36in stainless", "12", "EA", "Bldg 1", "10 28 00", ""])
            w.writerow(["Grab bar 42in stainless", "6", "each", "Bldg 2", "", ""])
            w.writerow(["Keypad deadbolt", "40", "EA", "Bldg 1", "08 71 00", "Alt 1"])
            w.writerow(["", "25", "LF", "", "", ""])
        self.xlsx_path = make_xlsx(os.path.join(self.tmp, "mixed.xlsx"), {
            "Takeoff": [
                ["WINDOW TRIM"],
                ["ITEM", "Quantity (EA)", "Quantity (LF)"],
                ["WINDOW TYPE A", 4, None],
                ["WINDOW SILL"],
                ["5/4 x 12 sill w/ bullnose", None, 67],
                [None, 120, None],
                ["DOOR HARDWARE", "Quantity"],
                ["DOOR CLOSER", 14],
                ["PANIC HARDWARE", 5],
            ],
        })

    def test_csv(self):
        lines, info, job, stats = run_import(self.csv_path)
        self.assertEqual(len(lines), 3)
        g1 = by_desc(lines, "36in")
        self.assertEqual((g1["area"], g1["uom"]), ("Bldg 1", "EA"))
        self.assertTrue(g1["csi"].startswith("10 28 00"))
        self.assertEqual(by_desc(lines, "42in")["uom"], "EA")  # 'each' normalized
        self.assertEqual(by_desc(lines, "Keypad")["group"], "Alt 1")
        self.assertEqual(stats["no_desc"], ["list r5: 25"])

    def test_two_qty_columns_and_category_header(self):
        lines, info, job, stats = run_import(self.xlsx_path)
        self.assertEqual(by_desc(lines, "WINDOW TYPE A")["uom"], "EA")
        sill = by_desc(lines, "sill w/ bullnose")
        self.assertEqual((sill["qty"], sill["uom"]), (67, "LF"))
        self.assertTrue(sill["csi"].startswith("06 20 00"))
        closer = by_desc(lines, "DOOR CLOSER")
        self.assertEqual(closer["qty"], 14)
        self.assertTrue(closer["csi"].startswith("08 71 00"))
        self.assertEqual(len(stats["no_desc"]), 1)
        self.assertEqual(stats["no_qty"], [])  # title rows are context, not missing quantities


class EndToEndTests(unittest.TestCase):
    def test_quote_csv_report_and_rebuild(self):
        tmp = tempfile.mkdtemp()
        src = make_xlsx(os.path.join(tmp, "Elm Street Takeoff.xlsx"), {
            "INTERIOR": [
                ["SKU", "QTY", "UOM", "NOTES", "AREA"],
                ["18P", 200, "LF", "BASE", "Unit A"],
                ["3068 LH", 4, "EA", "PREHUNG 2-PANEL", "Unit B"],
                ["PASSAGE LEVER", 4, "EA", "SATIN NICKEL", "Unit B"],
            ],
        })
        out = os.path.join(tmp, "out")
        q, c, r = tq.main([src, "--out-dir", out, "--gc", "Test Builders", "--set", "tax=6%"])
        self.assertTrue(os.path.basename(q).startswith("Elm Street - Quote"))
        for p in (q, c, r):
            self.assertTrue(os.path.exists(p), p)
        wb = openpyxl.load_workbook(q)
        ld = wb["Line Detail"]
        got = [(ld.cell(row=r_, column=3).value, ld.cell(row=r_, column=6).value, ld.cell(row=r_, column=7).value)
               for r_ in range(6, 9)]
        self.assertEqual([g[2] for g in got], [200, 4, 4])
        self.assertTrue(got[0][0].startswith("06 20 00"))
        self.assertTrue(got[2][0].startswith("08 71 00"))
        self.assertIsNone(ld.cell(row=9, column=6).value)  # no example rows left behind
        ji = wb["Job Info"]
        vals = {ji.cell(row=i, column=1).value: ji.cell(row=i, column=2).value for i in range(1, 80)}
        self.assertEqual(vals["Job Name"], "Elm Street")
        self.assertEqual(vals["General Contractor"], "Test Builders")
        self.assertAlmostEqual(vals["Sales Tax Rate on Material"], 0.06)
        self.assertEqual((vals["Area 1"], vals["Area 2"]), ("Unit A", "Unit B"))
        self.assertIn("3 lines imported", open(r).read())

        # edit the CSV and rebuild from it
        rows = list(csv.DictReader(open(c, encoding="utf-8-sig")))
        rows[0]["Mat Unit Cost"] = "1.25"
        with open(c, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0]))
            w.writeheader()
            w.writerows(rows)
        q2, _, _ = tq.main(["--lines", c, "--out-dir", os.path.join(tmp, "out2"), "--job-name", "Elm Street"])
        ld2 = openpyxl.load_workbook(q2)["Line Detail"]
        self.assertEqual(ld2.cell(row=6, column=9).value, 1.25)
        self.assertEqual(ld2.cell(row=8, column=7).value, 4)

    def test_blank_template_unchanged_by_refactor(self):
        tmp = tempfile.mkdtemp()
        p = tq.bqt.build(os.path.join(tmp, "blank.xlsx"))
        wb = openpyxl.load_workbook(p)
        self.assertEqual(wb.sheetnames[:3], ["Instructions", "Job Info", "Line Detail"])
        ex = wb["Line Detail"].cell(row=6, column=6)
        self.assertTrue(ex.value and ex.font.i)  # blue-italic example rows only in the blank template


if __name__ == "__main__":
    unittest.main()
