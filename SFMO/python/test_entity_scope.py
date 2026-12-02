import importlib.util
import importlib
import io
import unittest
from datetime import datetime, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from prompt_snippets import prompt_entity_scope, select_entities


ENTITIES = {
    "FD25017001": "First Department",
    "FD25017002": "Second Department",
    "FD25025001": "Third Department",
}


class EntityScopeTests(unittest.TestCase):
    def test_selects_state_county_individual_and_multiple(self):
        self.assertEqual(select_entities(ENTITIES, "statewide"), ENTITIES)
        self.assertEqual(
            list(select_entities(ENTITIES, "fd25_prefix", entity_prefix="fd25017*")),
            ["FD25017001", "FD25017002"],
        )
        self.assertEqual(
            list(select_entities(ENTITIES, "entity", entity_id="first department")),
            ["FD25017001"],
        )
        self.assertEqual(
            list(select_entities(ENTITIES, "multiple_entities",
                                 entity_names=["FD25025001", "Second Department"])),
            ["FD25025001", "FD25017002"],
        )

    def test_missing_ambiguous_and_empty_scopes_fail(self):
        with self.assertRaisesRegex(ValueError, "No entity matched"):
            select_entities(ENTITIES, "multiple_entities", entity_names=["FD25017001", "missing"])
        with self.assertRaisesRegex(ValueError, "ambiguous"):
            select_entities({"FD1": "Same", "FD2": "same"}, "entity", entity_id="same")
        with self.assertRaisesRegex(ValueError, "No entities matched"):
            select_entities(ENTITIES, "fd25_prefix", entity_prefix="FD25003")

    def test_prompt_validates_county_and_state(self):
        with patch("builtins.input", side_effect=["2", "FD25002", "fd25017*"]):
            self.assertEqual(prompt_entity_scope("MA"), ("fd25_prefix", None, "FD25017", []))
        with patch("builtins.input", return_value="2"):
            with self.assertRaisesRegex(ValueError, "Massachusetts"):
                prompt_entity_scope("VA")

    def test_tagged_report_prompts_for_scope(self):
        path = Path(__file__).parent / "client-credentials" / "StateActivityReport_w_IncTypeCount.py"
        spec = importlib.util.spec_from_file_location("client_state_report", path)
        report = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(report)
        with patch("builtins.input", side_effect=["MA", "4", "FD25017001, Third Department", "1"]):
            self.assertEqual(
                report.prompt_config(),
                ("MA", "multiple_entities", None, None,
                 ["FD25017001", "Third Department"], "All Records", None, None),
            )

    def test_tagged_report_only_fetches_selected_departments(self):
        path = Path(__file__).parent / "client-credentials" / "StateActivityReport_w_IncTypeCount.py"
        spec = importlib.util.spec_from_file_location("client_state_report_main", path)
        report = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(report)
        selections = [
            ("statewide", None, None, [], set(ENTITIES)),
            ("fd25_prefix", None, "FD25017", [], {"FD25017001", "FD25017002"}),
            ("entity", "FD25025001", None, [], {"FD25025001"}),
            ("multiple_entities", None, None, ["First Department", "FD25025001"],
             {"FD25017001", "FD25025001"}),
        ]
        for scope, entity_id, prefix, names, expected in selections:
            with self.subTest(scope=scope), \
                    patch("sys.stdout", new_callable=io.StringIO), \
                    patch.object(report, "ensure_dependencies"), \
                    patch.object(report, "prompt_config",
                                 return_value=("MA", scope, entity_id, prefix, names, "All Records", None, None)), \
                    patch.object(report, "authenticate", return_value=Mock()), \
                    patch.object(report, "fetch_all_entities", return_value=ENTITIES), \
                    patch.object(report, "fetch_incidents_for_entity",
                                 return_value={"months": {}, "types": {}, "total": 0, "multiple_types": 0}) as incidents, \
                    patch.object(report, "fetch_nars_for_entity", return_value=set()) as nars, \
                    patch.object(report, "generate_month_columns", return_value=["Jan-2025"]), \
                    patch.object(report, "export_to_excel", return_value="report.xlsx"):
                report.main()
                self.assertEqual({call.args[2] for call in incidents.call_args_list}, expected)
                self.assertEqual({call.args[2] for call in nars.call_args_list}, expected)

    def test_legacy_incident_exports_filter_before_fetching(self):
        modules = [
            "IncidentPull_StructureFires", "IncidentPull_ResidentialFires",
            "IncidentPull_SingleFamily", "IncidentPull_Multifamily",
            "IncidentPull_LithiumIonBatteries", "IncidentPull_VegetationFires",
        ]
        batch = [{"neris_id": eid, "name": name} for eid, name in ENTITIES.items()]
        for module_name in modules:
            module = importlib.import_module(module_name)
            client = Mock()
            client.list_entities.side_effect = [{"entities": batch, "total_count": len(batch)},
                                                {"entities": []}]
            kwargs = {"entity_scope": "multiple_entities",
                      "entity_names": ["First Department", "FD25025001"]}
            with self.subTest(module=module_name), \
                    patch.object(module, "get_department_incidents", return_value=[]) as fetch:
                incidents, entity_ids = module.get_statewide_incidents(client, state="MA", **kwargs)
                self.assertEqual(incidents, [])
                self.assertEqual(set(entity_ids), {"FD25017001", "FD25025001"})
                self.assertEqual({call.args[1] for call in fetch.call_args_list}, set(entity_ids))

    def test_legacy_incident_exports_fetch_only_county(self):
        modules = [
            "IncidentPull_StructureFires", "IncidentPull_ResidentialFires",
            "IncidentPull_SingleFamily", "IncidentPull_Multifamily",
            "IncidentPull_LithiumIonBatteries", "IncidentPull_VegetationFires",
        ]
        batch = [{"neris_id": eid, "name": name} for eid, name in ENTITIES.items()]
        for module_name in modules:
            module = importlib.import_module(module_name)
            client = Mock()
            client.list_entities.side_effect = [{"entities": batch, "total_count": len(batch)},
                                                {"entities": []}]
            prefix_arg = "county_prefix" if module_name == "IncidentPull_LithiumIonBatteries" else "entity_prefix"
            with self.subTest(module=module_name), \
                    patch.object(module, "get_department_incidents", return_value=[]) as fetch:
                incidents, entity_ids = module.get_statewide_incidents(
                    client, state="MA", entity_scope="fd25_prefix", **{prefix_arg: "FD25017"},
                )
                self.assertEqual(incidents, [])
                self.assertEqual(set(entity_ids), {"FD25017001", "FD25017002"})
                self.assertEqual({call.args[1] for call in fetch.call_args_list}, set(entity_ids))

    def test_unit_response_reports_fetch_selected_entities(self):
        batch = [{"neris_id": eid, "name": name} for eid, name in ENTITIES.items()]
        for module_name in ("IncidentPullMAUnitResponses", "IncidentPullMAUnitResponsestoMVAs"):
            module = importlib.import_module(module_name)
            client = Mock()
            client.list_entities.return_value = {"entities": batch, "total_count": len(batch)}
            with self.subTest(module=module_name), \
                    patch.object(module, "get_entity_incidents", return_value=[]) as fetch:
                module.get_scoped_incidents(
                    client, "MA", entity_scope="multiple_entities",
                    entity_names=["First Department", "FD25025001"],
                )
                self.assertEqual(
                    {call.args[1] for call in fetch.call_args_list},
                    {"FD25017001", "FD25025001"},
                )

    def test_lithium_report_passes_incidents_and_entity_ids_to_export(self):
        report = importlib.import_module("IncidentPull_LithiumIonBatteries")
        args = SimpleNamespace(
            range_type=None, start_date=None, end_date=None, entity_id=None,
            statewide=False, max_incidents=None, page_size=None, state=None,
            national=False, require_structure_battery=False, require_outside_battery=False,
        )
        incident = {"neris_id": "incident-1"}
        with patch("sys.stdout", new_callable=io.StringIO), \
                patch.object(report, "ensure_dependencies"), \
                patch.object(report, "parse_cli_args", return_value=args), \
                patch.object(report, "prompt_config",
                             return_value=("fd25_prefix", None, "FD25017", [], "All Records", None, None)), \
                patch.object(report, "authenticate", return_value=Mock()), \
                patch.object(report, "get_statewide_incidents",
                             return_value=([incident], ["FD25017001"])) as fetch, \
                patch.object(report, "filter_incidents_by_date", side_effect=lambda items, *_: items), \
                patch.object(report, "incident_matches_lithium_filter", return_value=True), \
                patch.object(report, "export_to_excel") as export:
            report.main()
            self.assertEqual(fetch.call_args.kwargs["county_prefix"], "FD25017")
            self.assertEqual(export.call_args.args[0], [incident])
            self.assertEqual(export.call_args.kwargs["entity_ids"], ["FD25017001"])


class IncidentsWithIATests(unittest.TestCase):
    def setUp(self):
        self.report = importlib.import_module("incidents_with_IA")

    def test_prompts_support_shared_date_ranges_and_modified_since(self):
        with patch("builtins.input", side_effect=["MA", "4", "First Department,FD25025001",
                                                   "8", "N", ""]), \
                patch("sys.stdout", new_callable=io.StringIO):
            cfg = self.report.prompt_config()
        self.assertEqual(cfg["entity_scope"], "multiple_entities")
        self.assertEqual(cfg["entity_names"], ["First Department", "FD25025001"])
        self.assertEqual(cfg["range_type"], "Occurred in 2026")
        self.assertEqual(
            self.report.calculate_date_range(cfg["range_type"]),
            (datetime(2026, 1, 1, tzinfo=timezone.utc),
             datetime(2026, 12, 31, 23, 59, 59, tzinfo=timezone.utc)),
        )
        with patch("builtins.input", side_effect=["MA", "1", "11", "7d", "N", ""]), \
                patch("sys.stdout", new_callable=io.StringIO):
            cfg = self.report.prompt_config()
        self.assertEqual(cfg["last_modified"], "after(7d)")
        self.assertEqual(self.report.calculate_date_range(cfg["range_type"]), (None, None))

    def test_custom_range_rejects_reversed_dates(self):
        with patch("builtins.input", side_effect=["MA", "3", "First Department", "10",
                                                   "2026-03-10", "2026-03-01",
                                                   "2026-03-01", "2026-03-10", "N", ""]), \
                patch("sys.stdout", new_callable=io.StringIO):
            cfg = self.report.prompt_config()
        self.assertEqual(
            self.report.calculate_date_range(cfg["range_type"], cfg["start_date"], cfg["end_date"]),
            (datetime(2026, 3, 1, tzinfo=timezone.utc),
             datetime(2026, 3, 10, 23, 59, 59, tzinfo=timezone.utc)),
        )

    def test_entity_pagination_without_total_and_failed_page(self):
        batch = [{"neris_id": eid, "name": name} for eid, name in ENTITIES.items()]
        client = Mock()
        client.list_entities.side_effect = [
            {"entities": batch[:2]}, {"entities": batch[2:]},
        ]
        with patch("sys.stdout", new_callable=io.StringIO):
            self.assertEqual(self.report.fetch_state_entities(client, "MA", page_size=2), ENTITIES)
        client.list_entities.side_effect = [
            {"entities": batch[:2]}, RuntimeError("request failed"),
        ]
        with patch("sys.stdout", new_callable=io.StringIO), \
                self.assertRaisesRegex(RuntimeError, "page 2.*request failed"):
            self.report.fetch_state_entities(client, "MA", page_size=2)

    def test_authentication_uses_client_credentials_without_password_fallback(self):
        with patch("neris_auth.authenticate_client_credentials", return_value=Mock()) as auth, \
                patch("neris_auth.authenticate_with_password") as password_auth:
            self.assertIs(self.report.authenticate(), auth.return_value)
            auth.assert_called_once_with()
            password_auth.assert_not_called()
        with patch("neris_auth.authenticate_client_credentials", side_effect=RuntimeError("login failed")), \
                patch("neris_auth.authenticate_with_password") as password_auth, \
                self.assertRaisesRegex(RuntimeError, "login failed"):
            self.report.authenticate()
        password_auth.assert_not_called()

    def test_main_fetches_only_selected_incidents_and_analyses(self):
        selections = [
            ("statewide", None, None, [], set(ENTITIES)),
            ("fd25_prefix", None, "FD25017", [], {"FD25017001", "FD25017002"}),
            ("entity", "First Department", None, [], {"FD25017001"}),
            ("multiple_entities", None, None, ["First Department", "FD25025001"],
             {"FD25017001", "FD25025001"}),
        ]
        for scope, entity_id, prefix, names, expected in selections:
            cfg = {
                "state_code": "MA", "entity_scope": scope, "entity_id": entity_id,
                "entity_prefix": prefix, "entity_names": names, "range_type": "Occurred in 2026",
                "start_date": None, "end_date": None, "last_modified": None,
                "include_analyses": True, "export_dir": "unused",
            }
            def incident_for(client, eid, **kwargs):
                return [{"neris_id": eid}]

            def analysis_for(client, eid, **kwargs):
                return [{"base": {"neris_id_incident": eid}}]

            with self.subTest(scope=scope), \
                    patch("sys.stdout", new_callable=io.StringIO), \
                    patch.object(self.report, "ensure_dependencies"), \
                    patch.object(self.report, "prompt_config", return_value=cfg), \
                    patch.object(self.report, "authenticate", return_value=Mock()), \
                    patch.object(self.report, "fetch_state_entities", return_value=ENTITIES), \
                    patch.object(self.report, "get_department_incidents", side_effect=incident_for) as fetch, \
                    patch.object(self.report, "get_department_analyses", side_effect=analysis_for) as analyses, \
                    patch.object(self.report, "export_to_excel") as export:
                self.report.main()
                self.assertEqual({call.args[1] for call in fetch.call_args_list}, expected)
                self.assertEqual({call.args[1] for call in analyses.call_args_list}, expected)
                self.assertEqual({item["neris_id"] for item in export.call_args.args[0]}, expected)
                self.assertEqual(
                    {item["base"]["neris_id_incident"] for item in export.call_args.kwargs["analyses"]},
                    expected,
                )
                for call in fetch.call_args_list:
                    self.assertEqual(call.kwargs["call_create_start"], datetime(2026, 1, 1, tzinfo=timezone.utc))
                    self.assertEqual(call.kwargs["call_create_end"], datetime(2026, 12, 31, 23, 59, 59, tzinfo=timezone.utc))


if __name__ == "__main__":
    unittest.main()
