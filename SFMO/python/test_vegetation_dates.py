import io
import os
import unittest
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

import IncidentPull_VegetationFires as report


class VegetationDateTests(unittest.TestCase):
    def test_dst_end_compares_incident_timestamp(self):
        incident = {
            "neris_id": "incident-1",
            "base": {"department_neris_id": "FD1"},
            "dispatch": {"call_create": "2026-11-01T06:00:00+00:00"},
            "casualty_rescues": [{"type": "CIVILIAN"}],
        }
        client = Mock()
        client.get_entity.return_value = {"name": "Department"}
        with TemporaryDirectory() as directory:
            previous = os.getcwd()
            try:
                os.chdir(directory)
                with patch("sys.stdout", new_callable=io.StringIO):
                    path = report.export_to_excel([incident], client)
                workbook = load_workbook(path)
                try:
                    for name in ("Overview", "Casualty & Rescue"):
                        sheet = workbook[name]
                        headers = [cell.value for cell in sheet[1]]
                        utc_cell = f"{get_column_letter(headers.index('Call Date') + 1)}2"
                        formula = sheet.cell(2, headers.index("Call Date (Eastern Time Zone)") + 1).value
                        timestamp = (
                            f"DATE(VALUE(LEFT({utc_cell},4)),VALUE(MID({utc_cell},6,2)),"
                            f"VALUE(MID({utc_cell},9,2)))+"
                            f"TIME(VALUE(MID({utc_cell},12,2)),VALUE(MID({utc_cell},15,2)),"
                            f"VALUE(MID({utc_cell},18,2)))"
                        )
                        self.assertIn(f"{timestamp}<DATE(VALUE(LEFT({utc_cell},4)),11,1)", formula)
                finally:
                    workbook.close()
            finally:
                os.chdir(previous)


if __name__ == "__main__":
    unittest.main()
