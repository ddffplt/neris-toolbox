"""
NERIS Incident Export Tool
--------------------------
Fetches incidents from the NERIS API for a state, county, or selected
departments, and exports them to a formatted Excel file with Overview, Raw
Data, and (if applicable) Casualty & Rescue and Incident Analyses sheets.

Uses the shared NERIS API client credentials for authentication.

Every setting is asked for at the command line when the script runs. All
prompts are plain text input.

"""

import sys
import subprocess
import os
import copy
import re
import traceback
import json
import math
from datetime import datetime

from prompt_snippets import (
    DATE_RANGE_OPTIONS, calculate_date_range, prompt_entity_scope, select_entities,
)


DEFAULT_EXPORT_DIR = os.path.join(os.path.expanduser("~"), "Documents", "NERIS Exports")
MAX_WORKERS        = 8   


def ensure_dependencies():
    def pip_install(*packages):
        subprocess.run(
            [sys.executable, "-m", "pip", "install", *packages, "--quiet"],
            check=True
        )

    try:
        import pandas   
        import openpyxl 
    except ImportError:
        print("Installing pandas and openpyxl...")
        pip_install("pandas", "openpyxl")
        print("✓ pandas and openpyxl installed")

    try:
        from neris_api_client import NerisApiClient  
        print("✓ Dependencies ready")
    except ImportError:
        print("Installing neris-api-client...")
        pip_install("neris-api-client")
        print("✓ neris-api-client installed")

MODIFIED_SINCE_OPTION = "Modified Since (update existing set)"

LAST_MODIFIED_RE = re.compile(
    r"^(before|after)\(((\d{1,3}[yMdhms])|((19|20)\d{2}-\d{2}-\d{2}"
    r"T\d{2}:\d{2}:\d{2}(\.\d+)?((\+|\-)\d{2}:\d{2})?))\)$"
)


def build_last_modified(value):
    """Turn '7d', '2026-11-01', an ISO timestamp, or a raw 'after(...)'
    expression into a valid last_modified filter. Returns None if invalid."""
    v = (value or "").strip()
    if not v:
        return None
    if v.startswith(("after(", "before(")):
        expr = v
    elif re.fullmatch(r"\d{1,3}[yMdhms]", v):
        expr = f"after({v})"
    else:
        try:
            dt = datetime.fromisoformat(v)
        except ValueError:
            return None
        if dt.tzinfo is None:
            dt = dt.astimezone()
        expr = f"after({dt.replace(microsecond=0).isoformat()})"
    return expr if LAST_MODIFIED_RE.match(expr) else None


def ask(prompt, default=None, required=True, keep_spaces=False):
    """Plain-text prompt (works in VS Code). Returns the typed string,
    or the default if Enter is pressed. keep_spaces=True returns the text
    exactly as typed (used for passwords)."""
    suffix = f" [{default}]" if default not in (None, "") else ""
    while True:
        raw   = input(f"{prompt}{suffix}: ").rstrip("\r\n")
        value = raw if keep_spaces else raw.strip()
        if value:
            return value
        if default not in (None, ""):
            return str(default)
        if not required:
            return ""
        print("  A value is required.")


def ask_choice(title, options, default=1):
    """Numbered menu; returns the chosen option text."""
    print(f"\n{title}")
    for i, opt in enumerate(options, 1):
        print(f"  {i}. {opt}")
    while True:
        choice = ask("Select option", default)
        if choice.isdigit() and 1 <= int(choice) <= len(options):
            return options[int(choice) - 1]
        print("  Invalid selection, try again.")


def ask_yes_no(prompt, default=True):
    while True:
        value = ask(prompt, "Y" if default else "N").lower()
        if value in ("y", "yes"):
            return True
        if value in ("n", "no"):
            return False
        print("  Please answer Y or N.")


def ask_date(prompt):
    while True:
        value = ask(f"{prompt} (YYYY-MM-DD)")
        try:
            return datetime.strptime(value, "%Y-%m-%d").date()
        except ValueError:
            print("  Invalid format, use YYYY-MM-DD.")


def prompt_config():
    """Ask for every setting at the command line. Returns a dict."""
    print("\n" + "=" * 60)
    print("  NERIS Incident Export Tool")
    print("=" * 60)

    print("\n── Query Parameters ─────────────────────────────")
    while True:
        state_code = ask("State Code (e.g. MA, MI, VA)").upper()
        if re.fullmatch(r"[A-Z]{2}", state_code):
            break
        print("  Use the 2-letter state code.")
    try:
        scope, entity_id, entity_prefix, entity_names = prompt_entity_scope(state_code)
    except ValueError as exc:
        sys.exit(str(exc))

    range_type = ask_choice("Date Range Options:", DATE_RANGE_OPTIONS + [MODIFIED_SINCE_OPTION])

    start_date = end_date = None
    if range_type == "Custom Date Range":
        while True:
            start_date = ask_date("Start date")
            end_date   = ask_date("End date")
            if start_date <= end_date:
                break
            print("  Start date is after end date, try again.")

    last_modified = None
    if range_type == MODIFIED_SINCE_OPTION:
        print("\nPull incidents created or changed since when?")
        print("  e.g. 7d (last 7 days), 12h, 2M (2 months), 2026-11-01,")
        print("  or the timestamp printed at the end of a previous run")
        while True:
            last_modified = build_last_modified(ask("Modified since"))
            if last_modified:
                break
            print("  Not recognized, try again.")
        print(f"  Filter: last_modified = {last_modified}")

    print("\n── Output ───────────────────────────────────────")
    include_analyses = ask_yes_no("Include Incident Analyses sheet? (Y/N)", True)
    export_dir = os.path.expanduser(ask("Save exports to folder", DEFAULT_EXPORT_DIR))

    return {
        "entity_id":        entity_id,
        "entity_scope":     scope,
        "entity_prefix":    entity_prefix,
        "entity_names":     entity_names,
        "state_code":       state_code,
        "range_type":       range_type,
        "start_date":       start_date,
        "end_date":         end_date,
        "last_modified":    last_modified,
        "include_analyses": include_analyses,
        "export_dir":       export_dir,
    }


def authenticate():
    from neris_auth import authenticate_client_credentials
    return authenticate_client_credentials()


def _response_json(res):
    """The NERIS client returns a dict on success, but on an HTTP error it
    prints the error and returns the raw response instead of raising. Turn
    that into a real exception so a failed request isn't mistaken for an
    empty result."""
    if isinstance(res, dict):
        return res
    status = getattr(res, "status_code", None)
    if status is not None and status >= 400:
        detail = ""
        try:
            detail = res.text[:300]
        except Exception:
            pass
        raise RuntimeError(f"HTTP {status}: {detail}")
    if hasattr(res, "json"):
        return res.json()
    raise RuntimeError(f"Unexpected API response: {str(res)[:300]}")


def get_department_incidents(client, neris_id_entity,
                              call_create_start=None, call_create_end=None,
                              max_incidents=None, page_size=100, quiet=False,
                              last_modified=None):
    """Fetch every incident for one department.

    quiet=True is used by the state workflow: no per-page output, and errors
    are raised (instead of printed) so the caller can record which
    departments failed.
    """
    all_incidents = []
    next_cursor   = None
    page_count    = 0

    def log(*args, **kwargs):
        if not quiet:
            print(*args, **kwargs)

    log(f"\nFetching incidents for: {neris_id_entity}")
    if call_create_start:
        log(f"  call_create >= {call_create_start:%Y-%m-%d %H:%M:%S}")
    if call_create_end:
        log(f"  call_create <= {call_create_end:%Y-%m-%d %H:%M:%S}")
    if last_modified:
        log(f"  last_modified = {last_modified}")
    if not call_create_start and not call_create_end and not last_modified:
        log("  No date filter — retrieving all records")

    while True:
        page_count += 1
        log(f"  Page {page_count}... ", end="", flush=True)

        kwargs = {"neris_id_entity": neris_id_entity, "page_size": page_size}
        if call_create_start: kwargs["call_create_start"] = call_create_start
        if call_create_end:   kwargs["call_create_end"]   = call_create_end
        if last_modified:     kwargs["last_modified"]     = last_modified
        if next_cursor:       kwargs["cursor"]             = next_cursor

        try:
            res = _response_json(client.list_incidents(**kwargs))
        except Exception as e:
            if quiet:
                raise
            print(f"\n✗ Error on page {page_count}: {e}")
            traceback.print_exc()
            break

        incidents = res.get("incidents", [])
        if not incidents:
            log("empty page — done.")
            break

        all_incidents.extend(incidents)
        log(f"{len(incidents)} fetched  (running total: {len(all_incidents)})")

        if max_incidents and len(all_incidents) >= max_incidents:
            all_incidents = all_incidents[:max_incidents]
            log(f"✓ Reached max limit of {max_incidents}")
            break

        next_cursor = res.get("next_cursor")
        if not next_cursor:
            log("  No more pages.")
            break

    log(f"\n{'='*50}")
    log(f"Total incidents retrieved: {len(all_incidents)}")
    log(f"{'='*50}")
    return all_incidents


def get_department_analyses(client, neris_id_entity, last_modified=None,
                            page_size=100):
    """Fetch every incident analysis for one department via
    GET /incident_analysis. Raises on API errors."""
    analyses    = []
    next_cursor = None
    while True:
        params = {"neris_id_entity": neris_id_entity, "page_size": page_size}
        if last_modified:
            params["last_modified"] = last_modified
        if next_cursor:
            params["cursor"] = next_cursor

        res   = _response_json(client._call("get", "/incident_analysis", params=params))
        batch = res.get("incident_analyses", []) or []
        if not batch:
            break
        analyses.extend(batch)

        next_cursor = res.get("next_cursor")
        if not next_cursor:
            break
    return analyses


def fetch_state_entities(client, state_code, page_size=100):
    """Page through every registered entity in a state.

    Returns a dict { neris_id: name }.
    """
    all_entities = {}
    page_number  = 1

    print(f"\nFetching all registered entities for state: {state_code}")
    while True:
        print(f"  Page {page_number}... ", end="", flush=True)
        try:
            res = _response_json(client.list_entities(
                state=state_code, page_size=page_size, page_number=page_number))
        except Exception as e:
            raise RuntimeError(f"list_entities failed (page {page_number}): {e}") from e

        batch = res.get("entities", [])
        if not batch:
            print("empty — done.")
            break

        for ent in batch:
            eid = ent.get("neris_id", "")
            if eid:
                all_entities[eid] = ent.get("name", "")

        print(f"retrieved {len(batch)} (total so far: {len(all_entities)})")

        total_count = res.get("total_count")
        if (total_count is not None and len(all_entities) >= total_count) or len(batch) < page_size:
            break
        page_number += 1

    print(f"\n{'='*50}")
    print(f"Total registered departments: {len(all_entities)}")
    print(f"{'='*50}")
    return all_entities


def get_state_incidents(client, entities, call_create_start=None,
                        call_create_end=None, max_workers=None,
                        last_modified=None, include_analyses=False):
    """Fetch incidents (and optionally incident analyses) for every entity
    in parallel.

    Returns (all_incidents, all_analyses, failures) where failures is a list
    of (neris_id, error message) for departments whose pull failed.
    """
    from concurrent.futures import ThreadPoolExecutor, as_completed

    max_workers   = max_workers or MAX_WORKERS
    eids          = list(entities.keys())
    all_incidents = []
    all_analyses  = []
    dept_results  = {}
    completed     = 0

    print(f"\nFetching incidents for {len(eids)} departments "
          f"({max_workers} at a time)...")
    if call_create_start:
        print(f"  call_create >= {call_create_start:%Y-%m-%d %H:%M:%S}")
    if call_create_end:
        print(f"  call_create <= {call_create_end:%Y-%m-%d %H:%M:%S}")
    if last_modified:
        print(f"  last_modified = {last_modified}")
    if not call_create_start and not call_create_end and not last_modified:
        print("  No date filter — retrieving all records")
    print("  (progress every 25 departments)\n")

    def fetch_one(eid):
        incs = get_department_incidents(
            client, eid,
            call_create_start=call_create_start,
            call_create_end=call_create_end,
            last_modified=last_modified,
            quiet=True,
        )
        ias, ia_error = [], ""
        if include_analyses:
            try:
                ias = get_department_analyses(client, eid, last_modified=last_modified)
            except Exception as e:
                ia_error = f"incident analyses: {e}"
        return incs, ias, ia_error

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {executor.submit(fetch_one, eid): eid for eid in eids}
        for future in as_completed(futures):
            eid = futures[future]
            try:
                incs, ias, ia_error = future.result()
                all_incidents.extend(incs)
                all_analyses.extend(ias)
                dept_results[eid] = {"count": len(incs), "error": ia_error}
                if ia_error:
                    print(f"  ⚠ {eid} ({entities.get(eid, '')}): {ia_error}")
            except Exception as e:
                dept_results[eid] = {"count": 0, "error": str(e)}
                print(f"  ⚠ {eid} ({entities.get(eid, '')}): {e}")

            completed += 1
            if completed % 25 == 0 or completed == len(eids):
                print(f"  {completed}/{len(eids)} departments | "
                      f"{len(all_incidents)} incidents"
                      + (f" | {len(all_analyses)} analyses" if include_analyses else "")
                      + " so far")

    failures = sorted((eid, r["error"]) for eid, r in dept_results.items() if r["error"])
    print(f"\n{'='*50}")
    print(f"Total incidents retrieved: {len(all_incidents)}")
    if include_analyses:
        print(f"Total incident analyses retrieved: {len(all_analyses)}")
    if failures:
        print(f"⚠ {len(failures)} department(s) had errors; that data is NOT in the export:")
        for eid, err in failures:
            print(f"    {eid} ({entities.get(eid, '')}): {err}")
    print(f"{'='*50}")
    return all_incidents, all_analyses, failures

def export_to_excel(incidents, client, department_id=None,
                    state_code=None, dept_names=None, analyses=None,
                    output_dir=None):
    """Export incidents to Excel.

    Single-department run: pass department_id (name is looked up).
    State run: pass state_code and dept_names {neris_id: name}.
    analyses: list of incident analyses for the "Incident Analyses" sheet.
    """
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    analyses = analyses or []
    if not incidents and not analyses:
        print("⚠ Nothing to export.")
        return None

    timestamp  = datetime.now().strftime("%Y%m%d_%H%M%S")
    if state_code:
        dept_label = state_code
    elif department_id:
        dept_label = department_id.replace("FD", "")
    else:
        dept_label = "dept"
    output_dir = output_dir or DEFAULT_EXPORT_DIR
    os.makedirs(output_dir, exist_ok=True)
    filename   = os.path.join(output_dir, f"neris_incidents_{dept_label}_{timestamp}.xlsx")

    # Department name lookup: { neris_id: name }
    dept_names = dict(dept_names or {})
    if department_id and department_id not in dept_names:
        try:
            entity = client.get_entity(department_id)
            dept_names[department_id] = entity.get("name", "")
            print(f"Department: {dept_names[department_id]}")
        except Exception as e:
            print(f"  Could not fetch department name: {e}")

    def name_for(dept_id):
        return dept_names.get(dept_id, "") or dept_names.get(department_id or "", "")

    def extract_list_field(lst, key):
        if not lst or not isinstance(lst, list):
            return ""
        return "||".join(
            str(item.get(key, ""))
            for item in lst
            if isinstance(item, dict) and item.get(key)
        )

    def join_list(lst):
        if not lst or not isinstance(lst, list):
            return ""
        return "||".join(str(x) for x in lst if x)

    def get_coordinates_from_point(point_obj):
        """Extract (lat, lon) from a GeoJSON point geometry object."""
        if not point_obj or not isinstance(point_obj, dict):
            return None, None
        geometry = point_obj.get("geometry", {})
        if geometry and isinstance(geometry, dict):
            coords = geometry.get("coordinates", [])
            if coords and len(coords) >= 2:
                return coords[1], coords[0]   # GeoJSON is [lon, lat]
        return None, None

    def get_location_data(loc_dict, point_obj=None):
        """Return a flat dict of address fields from a location object."""
        if not loc_dict or not isinstance(loc_dict, dict):
            return {}
        lat, lon = get_coordinates_from_point(point_obj)
        return {
            "street_number": loc_dict.get("number", ""),
            "street_prefix": loc_dict.get("street_prefix_direction", ""),
            "street_name":   loc_dict.get("street", ""),
            "street_type":   loc_dict.get("street_postfix", ""),
            "street_suffix": loc_dict.get("street_postfix_direction", ""),
            "apartment":     loc_dict.get("unit_value", ""),
            "city":          loc_dict.get("incorporated_municipality", ""),
            "state":         loc_dict.get("state", ""),
            "zip_code":      loc_dict.get("postal_code", ""),
            "county":        loc_dict.get("county", ""),
            "latitude":      lat if lat is not None else "",
            "longitude":     lon if lon is not None else "",
            "census_tract":  "",
            "census_block":  "",
            "parcel_id":     "",
        }

    ILLEGAL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
    EXCEL_CELL_LIMIT = 32767

    def sanitize(val):
            # Lists / tuples: empty -> blank, simple values -> "a||b", nested -> JSON
            if isinstance(val, (list, tuple)):
                if not val:
                    return ""
                if all(not isinstance(x, (dict, list, tuple)) for x in val):
                    val = "||".join(str(x) for x in val if x not in (None, ""))
                else:
                    val = json.dumps(val, default=str)
            # Dicts: empty -> blank, otherwise JSON
            elif isinstance(val, dict):
                if not val:
                    return ""
                val = json.dumps(val, default=str)
            # NaN / None -> blank
            elif val is None or (isinstance(val, float) and math.isnan(val)):
                return ""

            if isinstance(val, str):
                val = ILLEGAL_CHARS_RE.sub("", val)
                if len(val) > EXCEL_CELL_LIMIT:
                    val = val[:EXCEL_CELL_LIMIT - 3] + "..."
            return val

    overview_rows = []
    for inc in incidents:
        base       = inc.get("base", {}) or {}
        dispatch   = inc.get("dispatch", {}) or {}
        status_obj = inc.get("incident_status", {}) or {}

        inc_types = inc.get("incident_types", []) or []
        type_list = [
            it.get("type", "")
            for it in inc_types
            if isinstance(it, dict) and it.get("type")
        ]

        overview_rows.append({
            "Incident NERIS ID":    inc.get("neris_id", ""),
            "Department/Entity ID": base.get("department_neris_id", ""),
            "Department Name":      name_for(base.get("department_neris_id", "")),
            "Incident Number":      base.get("incident_number", ""),
            "Call Date":            dispatch.get("call_create", ""),
            "Last Modified":        inc.get("last_modified", ""),
            "Incident Status":      status_obj.get("status", ""),
            "First Incident Type":  type_list[0] if len(type_list) > 0 else "",
            "Second Incident Type": type_list[1] if len(type_list) > 1 else "",
            "Third Incident Type":  type_list[2] if len(type_list) > 2 else "",
            "People Present":       base.get("people_present", ""),
            "Animals Rescued":      base.get("animals_rescued", ""),
            "Outcome Narrative":    base.get("outcome_narrative", ""),
            "Displacement Count":   base.get("displacement_count", ""),
            "Submitter Type":       inc.get("submitter_account_type", ""),
        })

    casualty_detail_rows = []
    processed = []

    for inc in copy.deepcopy(incidents):
        base     = inc.get("base", {}) or {}
        dispatch = inc.get("dispatch", {}) or {}
        dept_id  = base.get("department_neris_id", "")
        dept_name = name_for(dept_id)

        inc["department_name"]      = dept_name
        inc["department_neris_id"]  = dept_id
        inc["incident_number"]      = base.get("incident_number", "")
        inc["department_time_zone"] = (inc.get("department", {}) or {}).get("time_zone", "")

        # incident_types
        inc_types = inc.get("incident_types", []) or []
        inc["primary_incident_types"] = "||".join(
            it.get("type", "") for it in inc_types
            if isinstance(it, dict) and it.get("primary")
        )
        inc["other_incident_types"] = "||".join(
            it.get("type", "") for it in inc_types
            if isinstance(it, dict) and not it.get("primary")
        )
        inc.pop("incident_types", None)

        # special_modifiers
        inc["special_modifiers"] = extract_list_field(inc.get("special_modifiers", []), "type")

        # aids
        aids = inc.get("aids", []) or []
        inc["aid_types"]          = extract_list_field(aids, "aid_type")
        inc["aid_directions"]     = extract_list_field(aids, "aid_direction")
        inc["aid_department_ids"] = extract_list_field(aids, "department_neris_id")
        inc.pop("aids", None)

        # nonfd_aids
        inc["nonfd_aid_types"] = extract_list_field(inc.get("nonfd_aids", []), "type")
        inc.pop("nonfd_aids", None)

        # unit_responses
        units = inc.get("unit_responses", []) or []
        inc["unit_ids"]            = extract_list_field(units, "reported_unit_id")
        inc["unit_neris_ids"]      = extract_list_field(units, "unit_neris_id")
        inc["total_units"]         = len(units)
        inc["total_staffing"]      = sum(
            u.get("staffing", 0) or 0 for u in units if isinstance(u, dict)
        )
        inc["unit_response_modes"] = extract_list_field(units, "response_mode")
        inc.pop("unit_responses", None)

        # dispatch unit_responses & comments
        disp_units = dispatch.get("unit_responses", []) or []
        dispatch["disp_unit_ids"]       = extract_list_field(disp_units, "reported_unit_id")
        dispatch["disp_total_units"]    = len(disp_units)
        dispatch["disp_total_staffing"] = sum(
            u.get("staffing", 0) or 0 for u in disp_units if isinstance(u, dict)
        )
        dispatch.pop("unit_responses", None)

        comments = dispatch.get("comments", []) or []
        dispatch["comments_text"] = extract_list_field(comments, "comment")
        dispatch.pop("comments", None)

        # displacement_causes
        base["displacement_causes"] = join_list(base.get("displacement_causes", []))

        # Priority: base_geocoded → base → dispatch_geocoded → dispatch
        base_loc       = base.get("location", {}) or {}
        base_geo       = base_loc.get("geocoded_location", {}) or {}
        base_geo_point = base_geo.get("point", {}) if base_geo else {}

        disp_loc       = dispatch.get("location", {}) or {}
        disp_geo       = disp_loc.get("geocoded_location", {}) or {}
        disp_geo_point = disp_geo.get("point", {}) if disp_geo else {}

        location_source = ""
        final_location  = {}

        if base_geo and any(base_geo.values()):
            final_location  = get_location_data(base_geo, base_geo_point)
            location_source = "base_location_geocoded"
        elif base_loc and any(base_loc.values()):
            final_location  = get_location_data(base_loc)
            location_source = "base_location"
        elif disp_geo and any(disp_geo.values()):
            final_location  = get_location_data(disp_geo, disp_geo_point)
            location_source = "dispatch_location_geocoded"
        elif disp_loc and any(disp_loc.values()):
            final_location  = get_location_data(disp_loc)
            location_source = "dispatch_location"

        inc["location_source"] = location_source
        for field, value in final_location.items():
            inc[f"location_{field}"] = value

        # Remove original nested location objects to keep json_normalize clean
        base.pop("location", None)
        dispatch.pop("location", None)

        #parcel data
        parcel = inc.get('parcel', {}) or {}
        parcel_assessment = (parcel.get('summary', {}) or {}).get('assessment', {}) or {}
        inc['parcel_primary_year_built'] = parcel_assessment.get('primary_year_built', '')
        inc['parcel_primary_zoning'] = parcel_assessment.get('primary_zoning', '')
        inc['parcel_primary_use'] = parcel_assessment.get('primary_use', '')
        inc['parcel_primary_owner_occupied'] = parcel_assessment.get('primary_owner_occupied', '')
        inc['parcel_primary_assessment_land'] = parcel_assessment.get('primary_assessment_land', '')
        inc['parcel_computed_loss'] = parcel_assessment.get('computed_loss', '')
        inc.pop('parcel', None)
        
        # exposures
        exposures = inc.get("exposures", []) or []
        inc["exposure_count"]        = len(exposures)
        inc["exposure_damage_types"] = extract_list_field(exposures, "damage_type")
        inc.pop("exposures", None)

        # casualty_rescues
        casualties = inc.get("casualty_rescues", []) or []
        inc["casualty_count"]   = len(casualties)
        inc["casualty_types"]   = extract_list_field(casualties, "type")
        inc["casualty_ranks"]   = extract_list_field(casualties, "rank")
        inc["casualty_genders"] = extract_list_field(casualties, "gender")

        neris_id = inc.get("neris_id", "")
        for cas in casualties:
            if not isinstance(cas, dict):
                continue
            casualty_obj   = cas.get("casualty", {}) or {}
            injury         = casualty_obj.get("injury_or_noninjury", {}) or {}
            ff_details     = injury.get("ff_injury_details", {}) or {}
            rescue_obj     = cas.get("rescue", {}) or {}
            ffrescue       = rescue_obj.get("ffrescue_or_nonffrescue", {}) or {}
            removal        = ffrescue.get("removal_or_nonremoval", {}) or {}
            fire_removal   = removal.get("fire_removal", {}) or {}
            presence_known = rescue_obj.get("presence_known", {}) or {}
            mayday_obj     = rescue_obj.get("mayday", {}) or {}

            casualty_detail_rows.append({
                "Incident NERIS ID":    neris_id,
                "Department/Entity ID": dept_id,
                "Department Name":      dept_name,
                "Call Date":            dispatch.get("call_create", ""),
                "Type":                 cas.get("type", ""),
                "Rank":                 cas.get("rank", ""),
                "Years of Service":     cas.get("years_of_service", ""),
                "Birth Month Year":     cas.get("birth_month_year", ""),
                "Gender":               cas.get("gender", ""),
                "Race":                 cas.get("race", ""),
                "Injury Type":          injury.get("type", ""),
                "Injury Cause":         injury.get("cause", ""),
                "FF Unit NERIS ID":     ff_details.get("unit_neris_id", ""),
                "FF Reported Unit ID":  ff_details.get("reported_unit_id", ""),
                "FF Unit Continuity":   ff_details.get("unit_continuity", ""),
                "FF Incident Command":  ff_details.get("incident_command", ""),
                "FF Job Classification":ff_details.get("job_classification", ""),
                "FF Duty Type":         ff_details.get("duty_type", ""),
                "FF Action Type":       ff_details.get("action_type", ""),
                "FF Incident Stage":    ff_details.get("incident_stage", ""),
                "FF PPE Items":         join_list(ff_details.get("ppe_items", [])),
                "Rescue Type":          ffrescue.get("type", ""),
                "Rescue Actions":       join_list(ffrescue.get("actions", [])),
                "Rescue Impediments":   join_list(ffrescue.get("impediments", [])),
                "Removal Type":         removal.get("type", ""),
                "Removal Room Type":    removal.get("room_type", ""),
                "Removal Elevation Type": removal.get("elevation_type", ""),
                "Rescue Path Type":     removal.get("rescue_path_type", ""),
                "Gas Isolation":        removal.get("gas_isolation", ""),
                "Fire Removal Relative Suppression Time": fire_removal.get("relative_suppression_time", ""),
                "Presence Known Type":  presence_known.get("presence_known_type", ""),
                "Mayday":               mayday_obj.get("mayday", ""),
                "RIT Activated":        mayday_obj.get("rit_activated", ""),
                "Mayday Relative Suppression Time": mayday_obj.get("relative_suppression_time", ""),
            })

        inc.pop("casualty_rescues", None)

        # medical_details
        med = inc.get("medical_details", []) or []
        inc["med_report_ids"]             = extract_list_field(med, "patient_care_report_id")
        inc["med_evaluations"]            = extract_list_field(med, "patient_care_evaluation")
        inc["med_patient_statuses"]       = extract_list_field(med, "patient_status")
        inc["med_transport_dispositions"] = extract_list_field(med, "transport_disposition")
        inc.pop("medical_details", None)

        # electric_hazards
        elec = inc.get("electric_hazards", []) or []
        inc["electric_hazard_types"]         = extract_list_field(elec, "type")
        inc["electric_hazard_source_target"] = extract_list_field(elec, "source_or_target")
        inc.pop("electric_hazards", None)

        # powergen_hazards
        pgen = inc.get("powergen_hazards", []) or []
        inc["powergen_hazard_count"] = len(pgen)
        inc.pop("powergen_hazards", None)

        # fire_detail
        fire = inc.get("fire_detail", {}) or {}
        fire["investigation_types"]    = join_list(fire.get("investigation_types", []))
        fire["suppression_appliances"] = join_list(fire.get("suppression_appliances", []))

        # hazsit_detail chemicals
        hazsit = inc.get("hazsit_detail", {}) or {}
        chems  = hazsit.get("chemicals", []) or []
        hazsit["chemical_names"]       = extract_list_field(chems, "name")
        hazsit["chemical_dot_classes"] = extract_list_field(chems, "dot_class")
        hazsit.pop("chemicals", None)

        # alarm types
        sa_presence = (inc.get("smoke_alarm", {}) or {}).get("presence", {}) or {}
        sa_presence["alarm_types"] = join_list(sa_presence.get("alarm_types", []))

        fa_presence = (inc.get("fire_alarm", {}) or {}).get("presence", {}) or {}
        fa_presence["alarm_types"] = join_list(fa_presence.get("alarm_types", []))

        oa_presence = (inc.get("other_alarm", {}) or {}).get("presence", {}) or {}
        oa_presence["alarm_types"] = join_list(oa_presence.get("alarm_types", []))

        # fire_suppression suppression_types
        fs_presence = (inc.get("fire_suppression", {}) or {}).get("presence", {}) or {}
        supp_types  = fs_presence.get("suppression_types", []) or []
        fs_presence["suppression_types"] = (
            extract_list_field(supp_types, "type")
            if supp_types and isinstance(supp_types[0], dict)
            else join_list(supp_types)
        )

        # cooking_fire_suppression
        cfs_presence = (inc.get("cooking_fire_suppression", {}) or {}).get("presence", {}) or {}
        cfs_presence["suppression_types"] = join_list(cfs_presence.get("suppression_types", []))

        # actions_tactics
        at = inc.get("actions_tactics", {}) or {}
        an = at.get("action_noaction", {}) or {}
        an["actions"] = join_list(an.get("actions", []))

        processed.append(inc)

    df_raw = pd.json_normalize(processed, sep="_")

    exclude_cols = {
        "actions_tactics_last_modified", "actions_tactics_neris_uid",
        "base_location_geocoded_location_neris_uid", "base_location_neris_uid",
        "base_location_use_in_use_last_modified", "base_location_use_in_use_neris_uid",
        "base_location_use_neris_uid",
        "census_tract_incident_neris_id", "census_tract_last_modified", "census_tract_neris_uid",
        "cooking_fire_suppression_last_modified", "cooking_fire_suppression_neris_uid",
        "cooking_fire_suppression_presence_last_modified", "cooking_fire_suppression_presence_neris_uid",
        "csst_hazard_last_modified", "csst_hazard_neris_uid",
        "dispatch_last_modified", "dispatch_location_geocoded_location_neris_uid", "dispatch_neris_uid",
        "dispatch_tactic_timestamps_last_modified", "dispatch_tactic_timestamps_neris_uid",
        "fire_alarm_last_modified", "fire_alarm_neris_uid",
        "fire_alarm_presence_last_modified", "fire_alarm_presence_neris_uid",
        "fire_detail_last_modified", "fire_detail_neris_uid",
        "fire_suppression_last_modified", "fire_suppression_neris_uid",
        "fire_suppression_presence_last_modified", "fire_suppression_presence_neris_uid",
        "fire_suppression_presence_operation_type_effectiveness_last_modified",
        "fire_suppression_presence_operation_type_effectiveness_neris_uid",
        "fire_suppression_presence_operation_type_last_modified",
        "fire_suppression_presence_operation_type_neris_uid",
        "hazsit_detail_last_modified", "hazsit_detail_neris_uid",
        "incident_status_last_modified",
        "other_alarm_last_modified", "other_alarm_neris_uid",
        "other_alarm_presence_last_modified", "other_alarm_presence_neris_uid",
        "smoke_alarm_last_modified", "smoke_alarm_neris_uid",
        "smoke_alarm_presence_operation_alerted_failed_other_last_modified",
        "smoke_alarm_presence_operation_alerted_failed_other_neris_uid",
        "smoke_alarm_presence_operation_last_modified", "smoke_alarm_presence_operation_neris_uid",
        "tactic_timestamps_last_modified", "tactic_timestamps_neris_uid",
        "weather_last_modified", "weather_neris_uid",
        # Additional exclusions
        "department_time_zone",
        "base_neris_uid",
        "base_last_modified",
        "base_department_neris_id",
        "incident_status_created_by",
        "dispatch_location_neris_uid",
        "tactic_timestamps_command_established",
        "tactic_timestamps_completed_sizeup",
        "tactic_timestamps_suppression_complete",
        "tactic_timestamps_primary_search_begin",
        "tactic_timestamps_primary_search_complete",
        "tactic_timestamps_water_on_fire",
        "tactic_timestamps_fire_under_control",
        "tactic_timestamps_fire_knocked_down",
        "weather_incident_neris_id",
        "dispatch_tactic_timestamps_command_established",
        "dispatch_tactic_timestamps_completed_sizeup",
        "dispatch_tactic_timestamps_suppression_complete",
        "dispatch_tactic_timestamps_fire_under_control",
    }
    df_raw = df_raw.drop(columns=[c for c in exclude_cols if c in df_raw.columns])

    def reorder_columns(df):
        first_cols = [
            "department_neris_id",
            "department_name",
            "neris_id",
            "neris_uid",
            "incident_status_status",
        ]
        location_cols = [
            "location_source",
            "location_street_number",
            "location_street_prefix",
            "location_street_name",
            "location_street_type",
            "location_street_suffix",
            "location_apartment",
            "location_city",
            "location_state",
            "location_zip_code",
            "location_county",
            "location_latitude",
            "location_longitude",
            "location_census_tract",
            "location_census_block",
            "location_parcel_id",
        ]
        hazard_cols = [
            "electric_hazard_types",
            "electric_hazard_source_target",
            "powergen_hazard_count",
        ]

        existing_first    = [c for c in first_cols    if c in df.columns]
        existing_location = [c for c in location_cols if c in df.columns]
        existing_hazard   = [c for c in hazard_cols   if c in df.columns]
        pinned            = set(existing_first + existing_location + existing_hazard + ["last_modified"])
        middle_cols       = [c for c in df.columns if c not in pinned]

        final_order = existing_first + existing_location + middle_cols + existing_hazard
        if "last_modified" in df.columns:
            final_order.append("last_modified")

        return df[final_order]

    df_raw = reorder_columns(df_raw)

    def clean_df(df):
        drop = [
            col for col in df.columns
            if df[col].dropna().pipe(
                lambda s: s.empty or s.apply(
                    lambda x: x == "" or x == [] or str(x) == "[]"
                ).all()
            )
        ]
        return df.drop(columns=drop)

    # ── Incident Analyses: one row per analysis ──────────────────
    IA_SKIP_KEYS = {"neris_uid", "last_modified", "point", "polygons", "ignition_point"}

    def ia_flat(d, prefix):
        """Flatten a nested dict into prefix_key columns. Simple lists are
        joined with '||'; lists of objects are handled explicitly below."""
        out = {}
        if not isinstance(d, dict):
            return out
        for k, v in d.items():
            if k in IA_SKIP_KEYS:
                continue
            key = f"{prefix}_{k}" if prefix else k
            if isinstance(v, dict):
                out.update(ia_flat(v, key))
            elif isinstance(v, list):
                if all(not isinstance(x, (dict, list)) for x in v):
                    out[key] = join_list(v)
            else:
                out[key] = v
        return out

    def each(items, fn):
        """Apply fn to every object in a list and join with '||', keeping
        positions aligned across columns (blank slots stay blank)."""
        if not items or not isinstance(items, list):
            return ""
        vals = ["" if v is None else str(v)
                for v in (fn(x) for x in items if isinstance(x, dict))]
        return "||".join(vals) if any(vals) else ""

    def ia_address(loc):
        """Readable one-line address from a NERIS location object."""
        if not isinstance(loc, dict):
            return ""
        src = loc.get("geocoded_location") or {}
        if not any(src.get(k) for k in ("street", "number", "incorporated_municipality")):
            src = loc
        street = " ".join(str(src.get(k)) for k in (
            "number", "street_prefix_direction", "street_prefix", "street",
            "street_postfix", "street_postfix_direction") if src.get(k))
        unit = " ".join(str(src.get(k)) for k in ("unit_prefix", "unit_value") if src.get(k))
        city = src.get("incorporated_municipality") or src.get("postal_community") or ""
        state_zip = " ".join(str(src.get(k)) for k in ("state", "postal_code") if src.get(k))
        return ", ".join(p for p in (street, unit, city, state_zip) if p)

    def ia_sum(items, key):
        nums = [x.get(key) for x in items if isinstance(x.get(key), (int, float))
                and not isinstance(x.get(key), bool)]
        return sum(nums) if nums else ""

    analysis_rows = []
    for ia in analyses:
        ia_id    = ia.get("neris_id", "") or ""
        parts    = ia_id.split("|")
        ia_dept  = parts[1] if len(parts) > 1 else ""
        base     = ia.get("base") or {}
        status   = ia.get("incident_analysis_status") or {}

        row = {
            "Analysis NERIS ID":    ia_id,
            "Incident NERIS ID":    base.get("neris_id_incident", ""),
            "Department/Entity ID": ia_dept,
            "Department Name":      name_for(ia_dept),
            "Incident Number":      base.get("incident_number", ""),
            "Analysis Status":      status.get("status", ""),
            "Last Modified":        ia.get("last_modified", ""),
        }
        row.update(ia_flat({k: v for k, v in base.items()
                            if k not in ("neris_id_incident", "incident_number")}, "base"))

        # Hazardous situation + chemicals
        hazsit = ia.get("hazsit") or {}
        row.update(ia_flat(hazsit, "hazsit"))
        chems = hazsit.get("chemicals") or []
        row["hazsit_chemical_names"]        = each(chems, lambda c: c.get("name"))
        row["hazsit_chemical_dot_classes"]  = each(chems, lambda c: c.get("dot_class"))
        row["hazsit_chemical_types"]        = each(chems, lambda c: ", ".join(c.get("type") or []))
        row["hazsit_chemical_released"]     = each(chems, lambda c: c.get("release_occurred"))
        row["hazsit_release_amounts"]       = each(chems, lambda c: " ".join(
            str(x) for x in ((c.get("release") or {}).get("estimated_amount"),
                             (c.get("release") or {}).get("unit_of_measurement")) if x not in (None, "")))
        row["hazsit_release_physical_states"] = each(chems, lambda c: (c.get("release") or {}).get("physical_state"))
        row["hazsit_released_into"]         = each(chems, lambda c: (c.get("release") or {}).get("released_into"))
        row["hazsit_release_causes"]        = each(chems, lambda c: (c.get("release") or {}).get("cause"))
        row["hazsit_release_factors"]       = each(chems, lambda c: ", ".join((c.get("release") or {}).get("release_factors") or []))

        # Products
        products = ia.get("products") or []
        row["products_count"]              = len(products)
        row["products_involved"]           = each(products, lambda x: x.get("product_involved"))
        row["products_description"]        = each(products, lambda x: x.get("description"))
        row["products_manufacturer"]       = each(products, lambda x: x.get("manufacturer"))
        row["products_model_number"]       = each(products, lambda x: x.get("model_number"))
        row["products_contribution"]       = each(products, lambda x: x.get("contribution"))
        row["products_item_first_ignited"] = each(products, lambda x: x.get("item_first_ignited"))

        # Batteries
        batteries = ia.get("batteries") or []
        row["batteries_count"] = len(batteries)
        for key in ("product_type", "chemistry", "cell", "voltage", "watt_hour", "amp_hour",
                    "original_battery", "safety_listed", "charging", "installed",
                    "direct_sunlight", "impacted_by_source", "thermal_runaway",
                    "storage", "indoor_or_outdoor"):
            row[f"battery_{key}"] = each(batteries, lambda x, k=key: x.get(k))
        row["battery_suppression_efforts"] = each(batteries, lambda x: ", ".join(x.get("suppression_efforts") or []))

        # Outside fire
        row.update(ia_flat(ia.get("outside_fire") or {}, "outside_fire"))

        # Structure fire origin (alarms, suppression, cause)
        origin = copy.deepcopy(ia.get("structure_fire_origin") or {})
        fs_presence = ((origin.get("fire_suppression") or {}).get("presence") or {})
        supp = fs_presence.get("suppression_types")
        if isinstance(supp, list) and supp and isinstance(supp[0], dict):
            fs_presence["suppression_types"] = [
                f"{x.get('type', '')} ({x.get('full_partial')})" if x.get("full_partial")
                else x.get("type", "") for x in supp if isinstance(x, dict)
            ]
        row.update(ia_flat(origin, "origin"))

        # Properties and structures
        props      = ia.get("properties") or []
        structures = [st for p in props if isinstance(p, dict)
                      for st in (p.get("structures") or []) if isinstance(st, dict)]
        row["properties_count"]          = len(props)
        row["property_parcel_ids"]       = each(props, lambda x: x.get("parcel_id"))
        row["property_addresses"]        = each(props, lambda x: ia_address(x.get("location")))
        row["structures_count"]          = len(structures)
        row["structure_addresses"]       = each(structures, lambda x: ia_address(x.get("location")))
        row["structure_use_types"]       = each(structures, lambda x: (x.get("location_use") or {}).get("use_type"))
        row["structure_construction_types"] = each(structures, lambda x: x.get("construction_type"))
        row["structure_year_built"]      = each(structures, lambda x: x.get("year_built"))
        row["structure_damage_assessments"] = each(structures, lambda x: x.get("damage_assessment"))
        row["structure_ignition_source"] = each(structures, lambda x: x.get("ignition_source"))
        row["structure_unstable"]        = each(structures, lambda x: x.get("structure_unstable"))
        row["structure_occupants_displaced"] = each(structures, lambda x: x.get("occupants_displaced"))
        row["structure_displacement_causes"] = each(structures, lambda x: ", ".join(x.get("displacement_causes") or []))
        row["structure_exterior_ignition_location"] = each(structures, lambda x: x.get("exterior_ignition_location"))
        row["structure_exterior_ignition_causes"]   = each(structures, lambda x: ", ".join(x.get("exterior_ignition_causes") or []))
        row["structure_attachment_types"] = each(structures, lambda x: ", ".join(
            str(a.get("type")) for a in (x.get("attachments") or []) if isinstance(a, dict) and a.get("type")))
        row["structures_total_occupants"] = ia_sum(structures, "occupant_count")
        row["structures_total_units"]     = ia_sum(structures, "unit_count")
        for key in ("estimated_property_value", "estimated_contents_value",
                    "estimated_property_loss_value", "estimated_contents_loss_value"):
            row[f"structures_total_{key}"] = ia_sum(structures, key)

        # Vehicles (top-level fields plus a few decoded VIN details)
        vehicles = ia.get("vehicles") or []
        vinfo = lambda v: v.get("vehicle_info") or {}
        row["vehicles_count"]        = len(vehicles)
        row["vehicle_types"]         = each(vehicles, lambda v: v.get("type"))
        row["vehicle_years"]         = each(vehicles, lambda v: v.get("manufacture_year") or vinfo(v).get("model_year"))
        row["vehicle_makes"]         = each(vehicles, lambda v: v.get("make") or vinfo(v).get("make"))
        row["vehicle_models"]        = each(vehicles, lambda v: v.get("model") or vinfo(v).get("model"))
        row["vehicle_body_styles"]   = each(vehicles, lambda v: v.get("auto_body_style") or vinfo(v).get("body_class"))
        row["vehicle_states"]        = each(vehicles, lambda v: v.get("state"))
        row["vehicle_ids"]           = each(vehicles, lambda v: v.get("identification_num"))
        row["vehicle_powertrains"]   = each(vehicles, lambda v: v.get("powertrain"))
        row["vehicle_damage"]        = each(vehicles, lambda v: v.get("damage"))
        row["vehicle_fuel_types"]    = each(vehicles, lambda v: vinfo(v).get("fuel_type_primary"))
        row["vehicle_electrification"] = each(vehicles, lambda v: vinfo(v).get("electrification_level"))
        row["vehicle_battery_types"] = each(vehicles, lambda v: vinfo(v).get("battery_type"))

        analysis_rows.append(row)

    df_analyses = (
        clean_df(pd.DataFrame(analysis_rows).astype(object).fillna(""))
        if analysis_rows else pd.DataFrame()
    )

    df_overview   = clean_df(pd.DataFrame(overview_rows).astype(object).fillna(""))
    df_raw        = clean_df(df_raw)
    df_casualties = (
        clean_df(pd.DataFrame(casualty_detail_rows).astype(object).fillna(""))
        if casualty_detail_rows else pd.DataFrame()
    )

    print(f"  Overview:          {len(df_overview.columns)} columns")
    print(f"  Raw Data:          {len(df_raw.columns)} columns")
    print(f"  Casualty & Rescue: {len(df_casualties)} rows")
    print(f"  Incident Analyses: {len(df_analyses)} rows")

    def write_sheet(wb, df, name):
        ws      = wb.create_sheet(name)
        headers = list(df.columns)
        eastern_col_idx = None
        if "Call Date" in headers:
            utc_col_idx = headers.index("Call Date") + 1
            eastern_col_idx = utc_col_idx + 1
            headers[utc_col_idx:utc_col_idx] = [
                "Call Date (Eastern Time Zone)",
                "Call Date (Eastern Time Zone) Date",
                "Call Date (Eastern Time Zone) Time",
                "Call Date (Eastern Time Zone) Month",
                "Call Date (Eastern Time Zone) Year",
                "Call Date (Eastern Time Zone) Hour",
            ]
        ws.append(headers)
        for _, row in df.iterrows():
            ws.append([sanitize(row[h]) if h in row else "" for h in headers])
            if eastern_col_idx is not None:
                row_num = ws.max_row
                utc_cell = f"{get_column_letter(utc_col_idx)}{row_num}"
                eastern_cell = f"{get_column_letter(eastern_col_idx)}{row_num}"
                utc_value = (
                    f"DATE(VALUE(LEFT({utc_cell},4)),VALUE(MID({utc_cell},6,2)),"
                    f"VALUE(MID({utc_cell},9,2)))+"
                    f"TIME(VALUE(MID({utc_cell},12,2)),VALUE(MID({utc_cell},15,2)),"
                    f"VALUE(MID({utc_cell},18,2)))"
                )
                year = f"VALUE(LEFT({utc_cell},4))"
                dst_start = (
                    f"DATE({year},3,1)+MOD(8-WEEKDAY(DATE({year},3,1)),7)+7+TIME(7,0,0)"
                )
                dst_end = (
                    f"DATE({year},11,1)+MOD(8-WEEKDAY(DATE({year},11,1)),7)+TIME(6,0,0)"
                )
                ws.cell(row_num, eastern_col_idx).value = (
                    f'=IF({utc_cell}="","",{utc_value}-'
                    f'IF(AND({utc_value}>={dst_start},{utc_value}<{dst_end}),'
                    f'TIME(4,0,0),TIME(5,0,0)))'
                )
                ws.cell(row_num, eastern_col_idx + 1).value = f'=IF({eastern_cell}="","",INT({eastern_cell}))'
                ws.cell(row_num, eastern_col_idx + 2).value = f'=IF({eastern_cell}="","",MOD({eastern_cell},1))'
                ws.cell(row_num, eastern_col_idx + 3).value = (
                    f'=IF({eastern_cell}="","",CHOOSE(MONTH({eastern_cell}),'
                    f'"Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"))'
                )
                ws.cell(row_num, eastern_col_idx + 4).value = f'=IF({eastern_cell}="","",YEAR({eastern_cell}))'
                ws.cell(row_num, eastern_col_idx + 5).value = f'=IF({eastern_cell}="","",HOUR({eastern_cell}))'
                ws.cell(row_num, eastern_col_idx).number_format = "mm/dd/yy hh:mm"
                ws.cell(row_num, eastern_col_idx + 1).number_format = "mm/dd/yy"
                ws.cell(row_num, eastern_col_idx + 2).number_format = "hh:mm"

        fill  = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        font  = Font(color="FFFFFF", bold=True, size=11)
        align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for cell in ws[1]:
            cell.fill      = fill
            cell.font      = font
            cell.alignment = align

        for col_idx, header in enumerate(headers, 1):
            col_letter = get_column_letter(col_idx)
            max_len    = len(str(header))
            for row_num in range(2, min(ws.max_row + 1, 52)):
                val = ws.cell(row_num, col_idx).value
                if val:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 60)

        ws.freeze_panes = "A2"

    wb = Workbook()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.remove(wb.active)
    sheet_names = []
    if incidents:
        write_sheet(wb, df_overview, "Overview")
        write_sheet(wb, df_raw,      "Raw Data")
        sheet_names += ["Overview", "Raw Data"]
    if not df_casualties.empty:
        write_sheet(wb, df_casualties, "Casualty & Rescue")
        sheet_names.append("Casualty & Rescue")
    if not df_analyses.empty:
        write_sheet(wb, df_analyses, "Incident Analyses")
        sheet_names.append("Incident Analyses")

    try:
        wb.save(filename)
    except OSError as e:
        fallback = os.path.join(os.path.expanduser("~"), os.path.basename(filename))
        print(f"⚠ Couldn't save to {filename} ({e}); saving to {fallback} instead")
        wb.save(fallback)
        filename = fallback

    sheets = ", ".join(sheet_names)
    print(f"\n✓ Exported: {filename}")
    print(f"  Incidents : {len(incidents)}")
    print(f"  Analyses  : {len(analyses)}")
    print(f"  Sheets    : {sheets}")
    return filename

def main():
    ensure_dependencies()

    cfg = prompt_config()
    entity_id        = cfg["entity_id"]
    state_code       = cfg["state_code"]
    range_type       = cfg["range_type"]
    start_date       = cfg["start_date"]
    end_date         = cfg["end_date"]
    last_modified    = cfg["last_modified"]
    include_analyses = cfg["include_analyses"]
    export_dir       = cfg["export_dir"]

    client = authenticate()

    start_filter, end_filter = calculate_date_range(range_type, start_date, end_date)

    # Captured before fetching, so the next update can start from here without missing anything changed while this run was in progress.
    run_started = datetime.now().astimezone().replace(microsecond=0).isoformat()

    all_entities = fetch_state_entities(client, state_code)
    try:
        entities = select_entities(
            all_entities, cfg["entity_scope"], entity_id,
            cfg["entity_prefix"], cfg["entity_names"],
        )
    except ValueError as exc:
        sys.exit(str(exc))

    failures = []
    if cfg["entity_scope"] != "entity":
        incidents, analyses, failures = get_state_incidents(
            client,
            entities,
            call_create_start=start_filter,
            call_create_end=end_filter,
            last_modified=last_modified,
            include_analyses=include_analyses,
        )
    else:
        entity_id = next(iter(entities))
        incidents = get_department_incidents(
            client,
            entity_id,
            call_create_start=start_filter,
            call_create_end=end_filter,
            last_modified=last_modified,
        )
        analyses = []
        if include_analyses:
            print("\nFetching incident analyses...")
            try:
                analyses = get_department_analyses(client, entity_id,
                                                   last_modified=last_modified)
                print(f"  {len(analyses)} incident analyses retrieved")
            except Exception as e:
                print(f"  ⚠ Could not fetch incident analyses: {e}")
                failures.append((entity_id, str(e)))

    # The analysis endpoint has no call date filter, so for "Occurred..." /custom ranges keep only analyses whose incident is in this export.
    if analyses and (start_filter or end_filter):
        incident_ids = {inc.get("neris_id") for inc in incidents}
        before   = len(analyses)
        analyses = [a for a in analyses
                    if (a.get("base") or {}).get("neris_id_incident") in incident_ids]
        print(f"  {len(analyses)} of {before} analyses match incidents in the date range")

    if not incidents and not analyses:
        print("⚠ No incidents or incident analyses found for the given parameters.")
    elif cfg["entity_scope"] != "entity":
        export_to_excel(incidents, client, state_code=state_code,
                        dept_names=entities, analyses=analyses,
                        output_dir=export_dir)
    else:
        export_to_excel(incidents, client, department_id=entity_id,
                        dept_names=entities, analyses=analyses, output_dir=export_dir)

    print("\nTo pull only incidents created or changed after this run, next time choose")
    print(f'"{MODIFIED_SINCE_OPTION}" and enter:')
    print(f"  {run_started}")
    if failures:
        print(f"  ⚠ {len(failures)} department(s) failed this run. Starting the next "
              "update from this timestamp would skip their earlier changes, so "
              "re-pull them separately or reuse this run's starting point.")

    print("\n" + "=" * 60)
    print("  PROCESS COMPLETE")
    print("=" * 60)


if __name__ == "__main__":
    main()
