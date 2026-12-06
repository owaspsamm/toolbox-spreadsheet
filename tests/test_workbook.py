from io import BytesIO
from pathlib import Path
import unittest
from zipfile import ZipFile

from openpyxl import load_workbook


TEMPLATE = Path(__file__).resolve().parents[1] / "resources" / "SAMM_spreadsheet.xlsx"


class WorkbookTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with TEMPLATE.open("rb") as template:
            workbook = load_workbook(template)
        cls.output = BytesIO()
        workbook.save(cls.output)
        cls.addClassCleanup(cls.output.close)

    def test_saved_workbook_has_no_external_workbook_links(self):
        with ZipFile(self.output) as package:
            external_parts = [
                name for name in package.namelist()
                if name.startswith("xl/externalLinks/")
            ]
        self.assertEqual(external_parts, [])

    def test_saved_dropdowns_resolve_to_local_answer_lists(self):
        self.output.seek(0)
        workbook = load_workbook(self.output)
        getting_started = workbook.index(workbook["Getting Started"])

        for sheet, cell in (("Interview", "F18"), ("Roadmap", "F22")):
            with self.subTest(sheet=sheet, cell=cell):
                dropdown, = (
                    rule for rule in workbook[sheet].data_validations.dataValidation
                    if rule.type == "list" and cell in rule
                )
                name = workbook.defined_names[dropdown.formula1]
                (source_sheet, source_range), = name.destinations
                self.assertEqual(source_sheet, "DV-Lists")
                scoped_name = workbook.defined_names.get(dropdown.formula1, getting_started)
                self.assertEqual(list(scoped_name.destinations), [(source_sheet, source_range)])
                self.assertTrue(workbook[source_sheet][source_range][1][0].value)
