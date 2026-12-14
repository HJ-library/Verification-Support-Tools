import re
import tempfile
import unittest
from datetime import date
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from vst.build import BUILDERS, check_release, generate
from vst.history import ROOT, label, load_catalog, sync
from vst.modbus import read_flash, write_api


class ModbusTests(unittest.TestCase):
    def test_preserve_raw_and_zero(self):
        self.assertEqual(write_api(0, 3, ["0xFE", "00004", 0]),
                         "ModbusTCP_Write:\n0,3,3,0xFE 00004 0;")

    def test_word_boundaries(self):
        cases = [
            (0xFFFF, 1, "0x0 0xFFFF 0 1"),
            (0x10000, 1, "0x1 0x0000 0 1"),
            (0xABCDEF01, 65537, "0xABCD 0xEF01 1 1"),
            (0xFFFFFFFF, 1, "0xFFFF 0xFFFF 0 1"),
        ]
        for addr, length, expected in cases:
            with self.subTest(addr=addr):
                self.assertEqual(read_flash(1, 9, addr, length),
                                 f"ModbusTCP_Write:\n1,9,6,0x503 4 {expected};")

    def test_invalid_read(self):
        for addr, length in [(0, 0), (False, 2), (-1, 1), (0xFFFFFFFF, 2), (1, 2**32)]:
            with self.subTest(address=addr, length=length), self.assertRaises(ValueError):
                read_flash(1, 0, addr, length)

    def test_invalid_register(self):
        for bad in [None, "", False, 0.5, -1, "65536", "0xFFFFF", "0x", " 1", "2 3", "2;", "=1"]:
            with self.subTest(value=bad), self.assertRaises(ValueError):
                write_api(1, 0, [bad])

    def test_quantity_and_address(self):
        self.assertEqual(write_api(1, 65535, [0]), "ModbusTCP_Write:\n1,65535,1,0;")
        for args in [(1, 0, []), (1, 65535, [0, 0]), (1, 0, [0]*121), (True, 1, [0])]:
            with self.subTest(args=args), self.assertRaises(ValueError):
                write_api(*args)


class CatalogTests(unittest.TestCase):
    def test_release_checks(self):
        catalog = load_catalog()
        for project in catalog.values():
            project["history"][0]["date"] = date(2026, 1, 1)
        check_release(catalog, False)
        with self.assertRaises(ValueError):
            check_release(catalog, True)
        suite = catalog["vst"]["history"][0]
        suite["tools"].pop("mtst")
        with self.assertRaises(ValueError):
            check_release(catalog, False)
        del catalog["mtst"]["history"][0]["date"]
        check_release(catalog, False, "efst")
        with self.assertRaises(ValueError):
            check_release(catalog, False, "mtst")

    def test_history_is_current(self):
        catalog = load_catalog()
        sync(catalog)
        self.assertEqual(catalog["vst"]["history"][0]["tools"], {
            key: catalog[key]["history"][0]["version"] for key in BUILDERS
        })

    def test_bad_catalog(self):
        raw = (ROOT / "versions.toml").read_text(encoding="utf-8")
        with tempfile.TemporaryDirectory() as temp:
            file = Path(temp) / "input.toml"
            for original, changed in [('version = "0.1.0"', 'version = "01.1.0"'),
                                      ('efst = "0.1.0"', 'efst = "9.9.9"'),
                                      ('schema = "1.0"', 'schema = ""')]:
                file.write_text(raw.replace(original, changed, 1), encoding="utf-8")
                with self.subTest(original=original), self.assertRaises(ValueError):
                    load_catalog(file)

    def test_independent_workbooks(self):
        catalog = load_catalog()
        for key in BUILDERS:
            project = catalog[key]
            version = label(project["history"][0])
            with self.subTest(tool=key), tempfile.TemporaryDirectory() as temp:
                path = generate(key, project, Path(temp))
                with self.assertRaises(FileExistsError):
                    generate(key, project, Path(temp))
                self.assertIn(version, path.name)
                with ZipFile(path) as archive:
                    self.assertIsNone(archive.testzip())
                    for member in archive.namelist():
                        self.assertNotRegex(member, r"(?i)externalLinks|vbaProject|comments|connections|embeddings")
                        if member.endswith((".xml", ".rels")):
                            data = archive.read(member)
                            self.assertFalse(b'TargetMode="External"' in data, member)
                            self.assertIsNone(re.search(rb"(?i)file:/{2}|\b[A-Z]:[\\/]|#REF!", data), member)
                            # Excel 2021에서 지원하는 TEXTJOIN도 OOXML에는 _xlfn. 접두어를 쓴다.
                            functions = set(re.findall(rb"_xlfn\.([A-Za-z0-9_.]+)", data))
                            self.assertLessEqual(functions, {b"TEXTJOIN"} if key == "mtst" else set())
                    props = ET.fromstring(archive.read("docProps/core.xml"))
                    self.assertFalse(props.findtext("{*}creator"))
                    self.assertFalse(props.findtext("{*}lastModifiedBy"))
                    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
                    sheets = workbook.findall(".//{*}sheet")
                    self.assertTrue(all(s.get("state", "visible") == "visible" for s in sheets))
                    self.assertEqual(sheets[-1].get("name"), "History")
                    self.assertEqual(sheets[-2].get("name"), "Guide")
                    guide = ET.fromstring(archive.read(f"xl/worksheets/sheet{len(sheets)-1}.xml"))
                    targets = {link.get("location") for link in guide.findall(".//{*}hyperlink")}
                    for sheet in sheets:
                        name = sheet.get("name")
                        if name != "Guide":
                            self.assertIn(f"'{name}'!B2", targets)
                    strings = ["".join(s.itertext()) for s in ET.fromstring(archive.read("xl/sharedStrings.xml"))]
                    for i in range(1, len(sheets)+1):
                        xml = ET.fromstring(archive.read(f"xl/worksheets/sheet{i}.xml"))
                        self.assertIsNotNone(xml.find("{*}sheetProtection"))
                        idx = xml.find(".//{*}c[@r='B2']/{*}v").text
                        self.assertIn(version, strings[int(idx)])
                        self.assertIn(project["name"], strings[int(idx)])
                        self.assertFalse(xml.findall(".//{*}c[@t='e']"))
                    history = xml
                    for ref, expected in [("B7", version), ("C7", str(project["history"][0].get("date", "미배포")))]:
                        index = history.find(f".//{{*}}c[@r='{ref}']/{{*}}v").text
                        self.assertEqual(strings[int(index)], expected)
                    for change in project["history"][0]["changes"]:
                        for text in change:
                            self.assertIn(text, strings)
