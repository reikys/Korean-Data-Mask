from contextlib import redirect_stderr, redirect_stdout
import csv
from io import StringIO
from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

import openpyxl
from openpyxl.comments import Comment
from korean_data_mask import main, run, MaskError


class MaskTests(unittest.TestCase):
    def setUp(self):
        root = tempfile.TemporaryDirectory()
        self.addCleanup(root.cleanup)
        self.src = Path(root.name) / "in.csv"
        self.dst = Path(root.name) / "out.csv"

    def csv(self, text, cols=(), encoding="utf-8"):
        self.src.write_bytes(text.encode(encoding))
        initial = self.src.read_bytes()
        run(self.src, self.dst, cols)
        self.assertEqual(self.src.read_bytes(), initial)
        with self.dst.open(encoding="utf-8-sig", newline="") as stream:
            return list(csv.reader(stream))

    def xlsx(self, book, cols=()):
        self.src = self.src.with_suffix(".xlsx")
        self.dst = self.dst.with_suffix(".xlsx")
        book.save(self.src)
        initial = self.src.read_bytes()
        run(self.src, self.dst, cols)
        self.assertEqual(self.src.read_bytes(), initial)
        return openpyxl.load_workbook(self.dst)

    def test_csv_encodings(self):
        for enc in ("utf-8", "utf-8-sig", "cp949"):
            with self.subTest(enc=enc):
                self.assertEqual(self.csv("예시\n01000000000", encoding=enc), [["예시"], ["[전화]"]])
                self.assertTrue(self.dst.read_bytes().startswith(b"\xef\xbb\xbf"))
                self.dst.unlink()

    def test_multiple_patterns(self):
        result = self.csv('항목\n"010-0000-0000, 000000-0000000\n안내 test+tag@example.invalid"')
        self.assertEqual(result[1], ["[전화], [주민번호]\n안내 [이메일]"])

    def test_numeric_email(self):
        self.assertEqual(self.csv("항목\n0000000000000@example.invalid")[1], ["[이메일]"])

    def test_phone_variants(self):
        rows = self.csv("전화\n+82 10 0000 0000\n02.000.0000\n031-000-0000\n07000000000")
        self.assertEqual(rows[1:], [["[전화]"]] * 4)

    def test_selected(self):
        self.assertEqual(self.csv(" 이름 ,비고,기타\n예시,,정상", ["이름", "비고"])[1], ["[지정열]", "", "정상"])

    def test_protect_excel_csv(self):
        self.assertEqual(self.csv("값\n =1+1\n@abc\n-5\n+5")[1:], [["' =1+1"], ["'@abc"], ["'-5"], ["'+5"]])

    def test_ambiguous_and_missing(self):
        for text in ("다른열\n가", "이름, 이름 \n가,나"):
            with self.assertRaises(MaskError):
                self.csv(text, ["이름"])
            self.assertFalse(self.dst.exists())

    def test_invalid_csv(self):
        for text in ("", "열,값\n하나", '열\n"미완성', "a\x00b"):
            with self.assertRaises(MaskError):
                self.csv(text)
            self.assertFalse(self.dst.exists())

    def test_refuse_existing(self):
        self.src.write_bytes(b"header\nexample")
        self.dst.write_bytes(b"untouched")
        for dest in (self.src, self.dst):
            with self.assertRaises(MaskError):
                run(self.src, dest)
        self.assertEqual(self.src.read_bytes(), b"header\nexample")
        self.assertEqual(self.dst.read_bytes(), b"untouched")

    def test_refuse_different_formats(self):
        with self.assertRaises(MaskError):
            run(self.src, self.dst.with_suffix(".xlsx"))

    def test_cli_no_content_in_errors(self):
        self.src.write_bytes(b"demo@example.invalid\nmissing,column")
        log = StringIO()
        with redirect_stdout(log), redirect_stderr(log):
            self.assertEqual(main([str(self.src), str(self.dst)]), 2)
        self.assertNotIn("demo@", log.getvalue())
        self.assertFalse(self.dst.exists())

    def test_corrupt_excel(self):
        src, dst = self.src.with_suffix(".xlsx"), self.dst.with_suffix(".xlsx")
        src.write_bytes(b"corrupt")
        with redirect_stderr(StringIO()):
            self.assertEqual(main([str(src), str(dst)]), 2)
        self.assertFalse(dst.exists())

    def test_excel_rebuild(self):
        book = openpyxl.Workbook()
        book.properties.creator = "synthetic-author"
        sheet = book.active
        sheet.title = "synthetic-title"
        sheet.append(["이름", "전화", "메일", "연산", "문자", "숫자", "정상"])
        sheet.append(["테스트", "010-0000-0000", "demo@example.invalid", "=1+1", "=2+2", 1000000000, 12])
        sheet["E2"].data_type = "s"
        sheet["G2"].hyperlink = "https://example.invalid"
        sheet["G2"].comment = Comment("synthetic-note", "anonymous")
        book.create_sheet("기타").append(["이름"])
        hidden = book.create_sheet("hidden")
        hidden["A1"] = "synthetic-hidden"
        hidden.sheet_state = "hidden"
        out = self.xlsx(book, ["이름"])
        self.assertEqual(out.sheetnames, ["Sheet1", "Sheet2"])
        self.assertEqual(list(out.active.values)[1], ("[지정열]", "[전화]", "[이메일]", "[수식]", "=2+2", "[숫자셀]", 12))
        self.assertEqual(out.active["E2"].data_type, "s")
        with ZipFile(self.dst) as archive:
            content = b"".join(archive.read(name) for name in archive.namelist())
        for token in (b"synthetic-", b"example.invalid", b"010-0000"):
            self.assertNotIn(token, content)

    def test_excel_hidden_columns(self):
        book = openpyxl.Workbook()
        book.active.column_dimensions["A"].hidden = True
        with self.assertRaises(MaskError):
            self.xlsx(book)
        self.assertFalse(self.dst.exists())

    def test_excel_missing_header_on_second_sheet(self):
        book = openpyxl.Workbook()
        book.active.append(["이름"])
        book.create_sheet("기타").append(["자료"])
        with self.assertRaises(MaskError):
            self.xlsx(book, ["이름"])
        self.assertFalse(self.dst.exists())


if __name__ == "__main__":
    unittest.main()
