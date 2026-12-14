"""가상 모델의 저장 순서와 Excel 미리보기 값을 독립적인 기준값으로 검사한다."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from vst.build import generate
from vst.history import load_catalog


class AddressMapTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with TemporaryDirectory() as temp:
            path = generate("efst", load_catalog()["efst"], Path(temp))
            with ZipFile(path) as package:
                workbook = ET.fromstring(package.read("xl/workbook.xml"))
                tabs = [item.get("name") for item in workbook.findall(".//{*}sheet")]
                number = tabs.index("Address Map") + 1
                root = ET.fromstring(package.read(f"xl/worksheets/sheet{number}.xml"))
                cls.values = {c.get("r"): c.findtext("{*}v") for c in root.findall(".//{*}c")}
                cls.filter = root.find("{*}autoFilter").get("ref")
                cls.config = tabs.index("Configuration") + 1
                cls.settings = ET.fromstring(package.read(f"xl/worksheets/sheet{cls.config}.xml"))

    def test_areas(self):
        self.assertEqual(self.filter, "B12:O524")
        for row, area, sector, dataset, address in [
            (13, "Area1", 30, 1, "0x01E018"),
            (19, "Area1", 32, 1, "0x020018"),
            (42, "Area1", 39, 3, "0x027818"),
            (43, "Area2", 40, 1, "0x028018"),
            (102, "Area2", 59, 3, "0x03B818"),
        ]:
            with self.subTest(row=row):
                self.assertEqual([self.values[f"{col}{row}"] for col in "CDEF"],
                                 [area, str(sector), str(dataset), address])

    def test_all_example_rows_and_disabled_steps(self):
        self.assertEqual(self.values["L102"], "ModbusTCP_Write:\n1,100,6,0x503 4 0x3 0xBA00 0 12;")
        for row in range(13, 103):
            self.assertEqual(self.values[f"B{row}"], str(row-12))
            self.assertTrue(self.values[f"K{row}"])
            self.assertTrue(self.values[f"L{row}"])
            for col in "HIJMNO":
                self.assertFalse(self.values[f"{col}{row}"])
        for row in (103, 524):
            for col in "BCDEFGHIJKLMNO":
                self.assertFalse(self.values[f"{col}{row}"])

    def test_default_configuration(self):
        for addr, expected in {"C41": "30", "D41": "39", "C42": "40", "D42": "59",
                               "E41": "30", "E42": "60", "G42": "0"}.items():
            self.assertEqual(self.settings.findtext(f".//{{*}}c[@r='{addr}']/{{*}}v"), expected)
