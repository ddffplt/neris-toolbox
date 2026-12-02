import io
import unittest
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from openpyxl import load_workbook

import incidents_with_IA as report


class DateConversionExportTests(unittest.TestCase):
    def test_call_date_conversions_are_added_to_applicable_sheets(self):
        incidents = [
            {
                "neris_id": "incident-1",
                "base": {"department_neris_id": "FD25017001"},
                "dispatch": {"call_create": "2026-11-01T06:00:00+00:00"},
                "casualty_rescues": [{"type": "CIVILIAN"}],
            },
            {
                "neris_id": "incident-2",
                "base": {"department_neris_id": "FD25017001"},
                "dispatch": {},
                "casualty_rescues": [{"type": "FIREFIGHTER"}],
            },
        ]
        analyses = [{"neris_id": "analysis-1", "base": {"neris_id_incident": "incident-1"}}]
        with TemporaryDirectory() as output_dir, patch("sys.stdout", new_callable=io.StringIO):
            path = report.export_to_excel(
                incidents, Mock(), state_code="MA", analyses=analyses,
                dept_names={"FD25017001": "Department"}, output_dir=output_dir,
            )
            workbook = load_workbook(path)
            try:
                self.assertEqual(
                    workbook.sheetnames,
                    ["Overview", "Raw Data", "Casualty & Rescue", "Incident Analyses"],
                )
                self.assertTrue(workbook.calculation.fullCalcOnLoad)
                self.assertTrue(workbook.calculation.forceFullCalc)
                expected_headers = [
                    "Call Date", "Call Date (Eastern Time Zone)",
                    "Call Date (Eastern Time Zone) Date",
                    "Call Date (Eastern Time Zone) Time",
                    "Call Date (Eastern Time Zone) Month",
                    "Call Date (Eastern Time Zone) Year",
                    "Call Date (Eastern Time Zone) Hour",
                ]
                for name in ("Overview", "Casualty & Rescue"):
                    sheet = workbook[name]
                    headers = [cell.value for cell in sheet[1]]
                    start = headers.index("Call Date") + 1
                    self.assertEqual(headers[start - 1:start + 6], expected_headers)
                    self.assertEqual(sheet.cell(2, start).value, "2026-11-01T06:00:00+00:00")
                    self.assertTrue(sheet.cell(2, start + 1).value.startswith("=IF("))
                    self.assertEqual(sheet.cell(2, start + 1).number_format, "mm/dd/yy hh:mm")
                    self.assertEqual(sheet.cell(2, start + 2).number_format, "mm/dd/yy")
                    self.assertEqual(sheet.cell(2, start + 3).number_format, "hh:mm")
                    self.assertIsNone(sheet.cell(3, start).value)
                    self.assertTrue(sheet.cell(3, start + 1).value.startswith("=IF("))
                    self.assertEqual(sheet.freeze_panes, "A2")
                for name in ("Raw Data", "Incident Analyses"):
                    headers = [cell.value for cell in workbook[name][1]]
                    self.assertNotIn("Call Date (Eastern Time Zone)", headers)
            finally:
                workbook.close()


if __name__ == "__main__":
    unittest.main()
