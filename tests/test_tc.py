"""실제 Excel 검사와 별개로 개발판을 열기 전의 값과 복사 열 계약을 확인한다."""
import tempfile
import unittest
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from vst.build import generate
from vst.history import load_catalog


class TCWorkbookTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with tempfile.TemporaryDirectory() as tmp:
            path = generate("efst", load_catalog()["efst"], Path(tmp))
            with ZipFile(path) as z:
                sheets = ET.fromstring(z.read("xl/workbook.xml")).findall(".//{*}sheet")
                index = [s.get("name") for s in sheets].index("TC Generator")
                sheet = ET.fromstring(z.read(f"xl/worksheets/sheet{index+1}.xml"))
                strings = ["".join(s.itertext()) for s in ET.fromstring(z.read("xl/sharedStrings.xml"))]
                cls.cells = {}
                cls.formulas = set()
                for c in sheet.findall(".//{*}c"):
                    ref = c.get("r")
                    value = c.findtext("{*}v")
                    cls.cells[ref] = strings[int(value)] if c.get("t") == "s" else value
                    if c.find("{*}f") is not None:
                        cls.formulas.add(ref)

    def test_copy_columns(self):
        labels = ["Time", "Area", "Sector", "Dataset", "Activity", "Expected Output"]
        for n in range(1, 6):
            labels.extend([f"ATS Activity{n}", f"ATS Evaluation{n}"])
        self.assertEqual([self.cells[c+"12"] for c in "BCDEFGHIJKLMNOPQ"], labels)
        for r in range(13, 23):
            for col in "FGHIJKLMNOPQ":
                self.assertIn(f"{col}{r}", self.formulas)
            for col in "LMNOPQ":
                self.assertFalse(self.cells[f"{col}{r}"])

    def test_example_positions(self):
        addresses = ["E018", "E418", "E818", "F018", "F418", "F818",
                     "0018", "0418", "0818", "1018"]
        for r, low in enumerate(addresses, 13):
            self.assertEqual(self.cells[f"B{r}"], str(r - 17))
            high = 1 if r < 19 else 2
            self.assertEqual(self.cells[f"H{r}"],
                             f"ModbusTCP_Write:\n1,100,6,0x503 4 0x{high} 0x{low} 0 64;")
        self.assertEqual(self.cells["J17"], "ModbusTCP_Write:\n1,100,6,0x503 4 0x1 0xF600 0 12;")

    def test_trigger(self):
        for row, flag in [(13, 0), (16, 0), (17, 1), (22, 1)]:
            self.assertEqual(self.cells[f"I{row}"], f"ModbusTCP_Read:\nDemo_Flag,{flag},==;")
            self.assertEqual(self.cells[f"K{row}"], f"ModbusTCP_Read:\nTotal_Alarm_Count,{flag},==;")
