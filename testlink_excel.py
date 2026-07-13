"""
Unified TestLink ↔ Excel tool.

Subcommands
-----------
  import        Import test cases from Excel into TestLink via XML-RPC.
  reconcile     Match already-imported rows by name and back-fill the
                "Imported" column so import can skip them next time.
  list-projects List all TestLink projects with their IDs.

Excel hierarchy created by import
----------------------------------
  Test Project
    └── Section  (top-level suite)
          └── Sub-section  (child suite, optional)
                └── Test Case

Expected columns (sheet may contain others and they are ignored):
  Id, Test, Setup, Step, Expected, Section, Sub-section,
  Est, Priority, Bug?, WI Ref, Comments

WI references from "Bug?" and "WI Ref" are merged and stored in the
custom field specified by --custom-field (default: "Reference").
"Comments" is appended to the test case summary.
"""

import argparse
import os
import re
import sys
import xmlrpc.client

import openpyxl

# ---------------------------------------------------------------------------
# .env loader  (no external dependency)
# ---------------------------------------------------------------------------
ENV_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "testlink.env")

def _load_env(path=ENV_FILE):
    """
    Parse a KEY=VALUE file into os.environ so argparse defaults can read it.
    Lines starting with # and blank lines are ignored.
    Values may be optionally quoted with single or double quotes.
    """
    if not os.path.exists(path):
        return
    with open(path) as fh:
        for line in fh:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            if "=" not in line:
                continue
            key, _, value = line.partition("=")
            key   = key.strip()
            value = value.strip().strip("'\"")
            os.environ.setdefault(key, value)

# ---------------------------------------------------------------------------
# Priority mapping: Excel value -> TestLink importance (1=Low,2=Medium,3=High)
# ---------------------------------------------------------------------------
# Maps Excel priority strings to TestLink importance (3=High, 2=Medium, 1=Low).
# "D - Don't Test" has no TestLink equivalent — it is imported at Low importance.
# Lookup is case-insensitive.
_PRIORITY_MAP_RAW = {
    "a - test always":      3,
    "b - test every other": 2,
    "c - test once":        1,
    "d - don't test":       1,
}

def _importance(priority_value):
    """Return TestLink importance int for a priority cell value (default: Medium)."""
    if priority_value is None:
        return 2
    return _PRIORITY_MAP_RAW.get(str(priority_value).strip().lower(), 2)


def _is_dont_test(priority_value):
    """Return True when the priority value is the 'D - Don't Test' tier."""
    if priority_value is None:
        return False
    return str(priority_value).strip().lower().startswith("d -")

IMPORTED_COL_HEADER = "Imported"

# ---------------------------------------------------------------------------
# XML-RPC helpers
# ---------------------------------------------------------------------------
_server = None


def _get_server(url):
    global _server
    if _server is None:
        _server = xmlrpc.client.ServerProxy(url)
    return _server


def call(cfg, method, params: dict):
    params["devKey"] = cfg.api_key
    return getattr(_get_server(cfg.server).tl, method)(params)


def _iter_suites(result):
    """
    Yield suite dicts from a TestLink API response.

    TestLink returns three shapes depending on child count:
      0 children / error : list  [{'code': ..., 'message': ...}]
      1 child            : dict  {'id': '123', 'name': '...', ...}   ← unwrapped by PHP
      N children         : dict  {'123': {'id': '123', ...}, '456': {...}}
    """
    if isinstance(result, dict):
        # Single-child response: the dict IS the suite (has 'id' and 'name' at top level)
        if "id" in result and "name" in result:
            yield result
        else:
            yield from result.values()
    elif isinstance(result, list):
        yield from result


def list_projects(cfg):
    projects = call(cfg, "getProjects", {})
    print("Available test projects:")
    for p in projects:
        print(f"  id={p['id']:>6}  prefix={p['prefix']:<10}  name={p['name']}")


# ---------------------------------------------------------------------------
# Sheet helpers
# ---------------------------------------------------------------------------
def open_sheet(cfg):
    """
    Open the workbook and return (workbook, worksheet).
    If cfg.sheet is None, use the first sheet and print its name.
    """
    wb = openpyxl.load_workbook(cfg.file)
    if cfg.sheet:
        if cfg.sheet not in wb.sheetnames:
            print(f"ERROR: sheet '{cfg.sheet}' not found in '{cfg.file}'.")
            print(f"  Available sheets: {', '.join(wb.sheetnames)}")
            sys.exit(1)
        ws = wb[cfg.sheet]
    else:
        ws = wb.active
        print(f"No sheet specified — using first sheet: '{ws.title}'")
    return wb, ws


def confirm_sheet(ws, cfg):
    """
    Print a summary of the sheet and ask for confirmation unless --yes was given.
    Returns False if the user declines.
    """
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    data_rows = ws.max_row - 1
    print(f"\nSheet   : {ws.title}")
    print(f"File    : {cfg.file}")
    print(f"Columns : {', '.join(str(h) for h in headers if h)}")
    print(f"Rows    : {data_rows} (excluding header)")
    if cfg.dry_run:
        print("Mode    : DRY RUN — no data will be written\n")
    else:
        print()

    if cfg.yes:
        return True

    answer = input("Proceed? [y/N] ").strip().lower()
    return answer in ("y", "yes")


# ---------------------------------------------------------------------------
# WI reference extraction  (import only)
# ---------------------------------------------------------------------------
def extract_wi_refs(bug_val, wi_ref_val):
    refs = []
    for val in (bug_val, wi_ref_val):
        if not val:
            continue
        text = str(val).strip()
        for part in re.split(r"[,;\n\r]+", text):
            part = part.strip()
            if part:
                refs.append(part)
    seen = set()
    return [r for r in refs if not (r in seen or seen.add(r))]


# ---------------------------------------------------------------------------
# Suite helpers  (shared)
# ---------------------------------------------------------------------------
def _find_suite_by_name(cfg, project_id, suite_name, parent_id=None):
    if parent_id is None:
        result = call(cfg, "getFirstLevelTestSuitesForTestProject",
                      {"testprojectid": project_id})
    else:
        result = call(cfg, "getTestSuitesForTestSuite",
                      {"testsuiteid": parent_id})

    needle = suite_name.lower()
    return [s for s in _iter_suites(result)
            if isinstance(s, dict) and s.get("name", "").lower() == needle]


def get_suite_id(cfg, project_id, suite_name, parent_id=None, parent_name=None):
    """Return the ID of an existing suite by name, or None if not found."""
    matches = _find_suite_by_name(cfg, project_id, suite_name, parent_id)
    return int(matches[0]["id"]) if matches else None


def _resolve_suite(cfg, project_id, suite_name, parent_id=None):
    """Return (suite_id, actual_name_in_testlink) or (None, None) if not found."""
    matches = _find_suite_by_name(cfg, project_id, suite_name, parent_id)
    if not matches:
        return None, None
    s = matches[0]
    return int(s["id"]), s["name"]




def _suite_path(suite_name, parent_name=None):
    return f"'{parent_name}' > '{suite_name}'" if parent_name else f"'{suite_name}'"


def get_or_create_suite(cfg, project_id, suite_name, parent_id=None, parent_name=None):
    """
    In normal mode: create the suite (falling back to lookup on duplicate).
    In dry-run mode: only look up; print what would be created.
    Returns suite_id or None on error.
    """
    suite_name = suite_name.strip() if suite_name else ""
    path = _suite_path(suite_name, parent_name)

    if cfg.dry_run:
        existing = get_suite_id(cfg, project_id, suite_name, parent_id)
        if existing:
            return existing
        location = f"under '{parent_name}'" if parent_name else "at top level"
        print(f"  [dry-run] Would create suite {path} ({location})")
        # Return a sentinel so callers can continue traversing
        return -1

    params = {
        "testprojectid":          project_id,
        "testsuitename":          suite_name,
        "actiononduplicatedname": "block",
    }
    if parent_id is not None:
        params["parentid"] = parent_id

    result = call(cfg, "createTestSuite", params)
    if isinstance(result, list):
        result = result[0]

    if isinstance(result, dict) and result.get("id"):
        return int(result["id"])

    # Duplicate-blocked response: {'status_ok': 0, 'id': 0, 'msg': '...'}
    # IXR error response:         {'code': ..., 'message': '...'}
    # Both have no positive 'id' — fall back to lookup in both cases.
    if isinstance(result, dict):
        suites = _find_suite_by_name(cfg, project_id, suite_name, parent_id)
        if suites:
            return int(suites[0]["id"])
        detail = result.get('msg') or result.get('message') or result
        print(f"  ERROR: could not find suite {path}: {detail}")
        return None

    print(f"  Unexpected response creating suite '{suite_name}': {result}")
    return None


# ---------------------------------------------------------------------------
# Test case helpers  (import only)
# ---------------------------------------------------------------------------
def build_steps(step_text, expected_text):
    actions  = str(step_text).strip()  if step_text  else ""
    expected = str(expected_text).strip() if expected_text else ""
    if not actions and not expected:
        return []
    return [{
        "step_number":     1,
        "actions":         actions,
        "expectedresults": expected,
        "executiontype":   1,
    }]


def create_test_case(cfg, project_id, suite_id, row_data):
    """Create a test case and return its internal ID, or None on failure."""
    name     = row_data["name"]
    summary  = name
    comments = str(row_data["comments"]).strip() if row_data["comments"] else ""
    if comments:
        summary = f"{summary}\n\n{comments}"

    importance   = _importance(row_data["priority"])
    is_dont_test = _is_dont_test(row_data["priority"])

    if cfg.dry_run:
        kw_note = f" +keyword '{cfg.dont_test_keyword}'" if is_dont_test and cfg.dont_test_keyword else ""
        print(f"  [dry-run] Would create test case '{name}' in suite id={suite_id}{kw_note}")
        return -1

    params = {
        "testprojectid":          project_id,
        "testsuiteid":            suite_id,
        "testcasename":           name,
        "authorlogin":            cfg.author,
        "summary":                summary,
        "preconditions":          str(row_data["setup"]).strip() if row_data["setup"] else "",
        "steps":                  build_steps(row_data["step"], row_data["expected"]),
        "importance":             importance,
        "executiontype":          1,
        "checkduplicatedname":    1,
        "actiononduplicatedname": "generate_new",
    }

    if is_dont_test and cfg.dont_test_keyword:
        params["keywords"] = [cfg.dont_test_keyword]

    if row_data["est"] is not None:
        try:
            params["estimatedexecduration"] = float(row_data["est"])
        except (ValueError, TypeError):
            pass

    result = call(cfg, "createTestCase", params)
    if isinstance(result, list) and result:
        item = result[0]
        if not item.get("code"):
            return int(item["id"])
        print(f"  ERROR createTestCase '{name}': [{item['code']}] {item.get('message', '')}")
    return None


def _parse_est(value):
    """Return float estimate or None if the value is absent or unparseable."""
    if value is None:
        return None
    try:
        return float(value)
    except (ValueError, TypeError):
        return None


def update_test_case_fields(cfg, tc_id, importance=None, est=None):
    """Update importance and/or estimatedexecduration on an existing test case."""
    params = {"testcaseid": tc_id}
    parts  = []
    if importance is not None:
        params["importance"] = importance
        parts.append(f"importance={importance}")
    if est is not None:
        params["estimatedexecduration"] = est
        parts.append(f"est={est}")
    if not parts:
        return True
    if cfg.dry_run:
        print(f"  [dry-run] Would update tc_id={tc_id}: {', '.join(parts)}")
        return True
    result = call(cfg, "updateTestCase", params)
    if result is not None:
        if isinstance(result, list):
            result = result[0]
        if isinstance(result, dict) and result.get("code"):
            print(f"  ERROR updating tc_id={tc_id}: [{result['code']}] {result.get('message', '')}")
            return False
    return True


def _get_full_external_id(cfg, tc_id):
    """Return the 'PREFIX-N' external ID for an internal test case ID, or None."""
    result = call(cfg, "getTestCase", {"testcaseid": tc_id})
    if isinstance(result, list) and result:
        return result[0].get("full_tc_external_id")
    return None


def add_dont_test_keyword(cfg, tc_id, keyword_name):
    """Attach keyword_name to an existing test case via its external ID."""
    if cfg.dry_run:
        print(f"  [dry-run] Would add keyword '{keyword_name}' to tc_id={tc_id}")
        return True
    ext_id = _get_full_external_id(cfg, tc_id)
    if not ext_id:
        print(f"  WARNING: could not resolve external ID for tc_id={tc_id} — keyword not added")
        return False
    result = call(cfg, "addTestCaseKeywords", {
        "keywords":   {ext_id: [keyword_name]},
        "testcaseid": [tc_id],
    })
    if result is not None:
        if isinstance(result, list):
            result = result[0]
        if isinstance(result, dict) and result.get("code"):
            print(f"  ERROR adding keyword to tc_id={tc_id}: [{result['code']}] {result.get('message', '')}")
            return False
    return True


def set_reference_field(cfg, project_id, tc_id, reference_value):
    if cfg.dry_run:
        return True
    result = call(cfg, "updateTestCaseCustomFieldDesignValue", {
        "testprojectid": project_id,
        "testcaseid":    tc_id,
        "version":       1,
        "customfields":  {cfg.custom_field: reference_value},
    })
    if result is not None:
        if isinstance(result, list):
            result = result[0]
        if isinstance(result, dict) and result.get("code"):
            print(f"  ERROR setReference tc_id={tc_id}: [{result['code']}] {result.get('message', '')}")
            return False
    return True


# ---------------------------------------------------------------------------
# Column validation and mapping
# ---------------------------------------------------------------------------

# (column_name, required)
IMPORT_COLS = [
    ("Test",        True),
    ("Section",     False),
    ("Sub-section", False),
    ("Setup",       False),
    ("Step",        False),
    ("Expected",    False),
    ("Est",         False),
    ("Priority",    False),
    ("Bug?",        False),
    ("WI Ref",      False),
    ("Comments",    False),
]

RECONCILE_COLS = [
    ("Test",        True),
    ("Section",     False),
    ("Sub-section", False),
    ("Est",         False),
]


def check_and_map_columns(col, expected_cols, yes=False):
    """
    Verify expected columns exist in `col`, prompting for manual mappings when missing.

    `col` is updated in-place: missing columns the user maps get an entry pointing
    to the same 0-based index as the column they chose.

    Returns False if a required column could not be resolved (abort the run).
    """
    lower_to_actual = {k.lower(): k for k in col}
    missing_required = []
    any_missing = False

    for name, required in expected_cols:
        if name in col:
            continue

        # Case-insensitive auto-match (e.g. sheet has "est" for "Est")
        if name.lower() in lower_to_actual:
            actual = lower_to_actual[name.lower()]
            col[name] = col[actual]
            print(f"  Auto-mapped  '{name}' → '{actual}'")
            continue

        any_missing = True
        label = "REQUIRED" if required else "optional"
        print(f"  Missing {label}: '{name}'")

        if yes:
            # Non-interactive: warn and move on; required ones flagged below
            if required:
                missing_required.append(name)
            continue

        available = sorted(k for k in col if k != IMPORTED_COL_HEADER)
        print(f"    Available columns: {', '.join(available)}")
        answer = input(f"    Map '{name}' to (Enter to skip): ").strip()
        if answer:
            if answer in col:
                col[name] = col[answer]
                print(f"    Mapped '{name}' → '{answer}'")
            else:
                print(f"    '{answer}' not found — skipping '{name}'")
                if required:
                    missing_required.append(name)
        elif required:
            missing_required.append(name)

    if not any_missing:
        print("  All expected columns present.")

    if missing_required:
        print(f"\nERROR: Required column(s) unresolved: {', '.join(missing_required)}")
        return False
    return True


# ---------------------------------------------------------------------------
# Import
# ---------------------------------------------------------------------------
def _ensure_imported_column(ws, col):
    """Add the Imported column header if absent; return its 1-based column index."""
    if IMPORTED_COL_HEADER in col:
        return col[IMPORTED_COL_HEADER] + 1   # col dict is 0-based; openpyxl is 1-based
    next_col_idx = ws.max_column + 1
    ws.cell(row=1, column=next_col_idx, value=IMPORTED_COL_HEADER)
    col[IMPORTED_COL_HEADER] = next_col_idx - 1
    return next_col_idx


def run_import(cfg):
    wb, ws = open_sheet(cfg)
    if not confirm_sheet(ws, cfg):
        print("Aborted.")
        return

    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    col     = {name: idx for idx, name in enumerate(headers) if name}

    print("\nColumn check:")
    if not check_and_map_columns(col, IMPORT_COLS, yes=cfg.yes):
        return

    imported_col_idx = _ensure_imported_column(ws, col)

    suite_cache = {}
    failed_rows = []
    total = created = skipped = est_updated = errors = 0

    try:
        for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            name = row[col["Test"]]
            if not name:
                continue

            if col.get(IMPORTED_COL_HEADER) is not None:
                imported_val = row[col[IMPORTED_COL_HEADER]]
                if imported_val:
                    tc_id_existing = int(imported_val)
                    priority_val   = row[col["Priority"]] if "Priority" in col else None
                    est            = _parse_est(row[col["Est"]] if "Est" in col else None)
                    if update_test_case_fields(cfg, tc_id_existing,
                                               importance=_importance(priority_val), est=est):
                        est_updated += 1
                    if _is_dont_test(priority_val) and cfg.dont_test_keyword:
                        add_dont_test_keyword(cfg, tc_id_existing, cfg.dont_test_keyword)
                    skipped += 1
                    continue

            total += 1
            section    = row[col["Section"]]     if col.get("Section")     and row[col["Section"]]     else None
            subsection = row[col["Sub-section"]] if col.get("Sub-section") and row[col["Sub-section"]] else None

            if not section:
                section = cfg.default_suite
            section = str(section).strip()
            if subsection:
                subsection = str(subsection).strip()

            section_key = section.lower()

            # --- Suites ---
            if section_key not in suite_cache:
                sid = get_or_create_suite(cfg, cfg.project, section)
                if sid is None:
                    errors += 1
                    failed_rows.append((row_num, name, f"could not get/create suite '{section}'"))
                    continue
                suite_cache[section_key] = sid
                if sid != -1:
                    print(f"Suite: {section} (id={sid})")

            if subsection is not None:
                cache_key = (section_key, subsection.lower())
                if cache_key not in suite_cache:
                    sid = get_or_create_suite(cfg, cfg.project, subsection,
                                              parent_id=suite_cache[section_key],
                                              parent_name=section)
                    if sid is None:
                        errors += 1
                        failed_rows.append((row_num, name, f"could not get/create suite '{section}' > '{subsection}'"))
                        continue
                    suite_cache[cache_key] = sid
                    if sid != -1:
                        print(f"  Suite: {section} > {subsection} (id={sid})")
                cache_key_used = cache_key
            else:
                cache_key_used = section_key

            # --- WI references ---
            bug_val    = row[col["Bug?"]]   if "Bug?"   in col else None
            wi_ref_val = row[col["WI Ref"]] if "WI Ref" in col else None
            wi_refs    = extract_wi_refs(bug_val, wi_ref_val)

            # --- Test case ---
            tc_id = create_test_case(cfg, cfg.project, suite_cache[cache_key_used], {
                "name":     str(name).strip(),
                "setup":    row[col["Setup"]]    if "Setup"    in col else None,
                "step":     row[col["Step"]]     if "Step"     in col else None,
                "expected": row[col["Expected"]] if "Expected" in col else None,
                "est":      row[col["Est"]]      if "Est"      in col else None,
                "priority": row[col["Priority"]] if "Priority" in col else None,
                "comments": row[col["Comments"]] if "Comments" in col else None,
            })

            if tc_id is None:
                errors += 1
                failed_rows.append((row_num, name, "createTestCase failed"))
                continue

            if wi_refs:
                set_reference_field(cfg, cfg.project, tc_id, ", ".join(wi_refs))

            if not cfg.dry_run:
                ws.cell(row=row_num, column=imported_col_idx, value=tc_id)

            created += 1
            ref_label = f" [Ref: {', '.join(wi_refs)}]" if wi_refs else ""
            print(f"    + [{section} > {subsection}] {name}{ref_label}")

    finally:
        if not cfg.dry_run:
            wb.save(cfg.file)
            print(f"Excel saved: {cfg.file}")

    print(f"\nDone. {total} attempted, {created} created, "
          f"{skipped} skipped (already imported, {est_updated} estimates updated), {errors} errors.")
    if failed_rows:
        print("\nFailed rows:")
        for row_num, name, reason in failed_rows:
            print(f"  Row {row_num:>4}: {name!r} — {reason}")


# ---------------------------------------------------------------------------
# Reconcile
# ---------------------------------------------------------------------------
def fetch_testcases_for_suite(cfg, suite_id):
    result = call(cfg, "getTestCasesForTestSuite", {
        "testsuiteid": suite_id,
        "deep":        False,
        "details":     "simple",
    })
    items = (result if isinstance(result, list)
             else list(result.values()) if isinstance(result, dict) else [])
    return {tc["name"].strip().lower(): int(tc["id"])
            for tc in items if isinstance(tc, dict) and tc.get("name")}


def run_reconcile(cfg):
    wb, ws = open_sheet(cfg)
    if not confirm_sheet(ws, cfg):
        print("Aborted.")
        return

    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    col     = {name: idx for idx, name in enumerate(headers) if name}

    print("\nColumn check:")
    if not check_and_map_columns(col, RECONCILE_COLS, yes=cfg.yes):
        return

    if IMPORTED_COL_HEADER not in col:
        next_col_idx = ws.max_column + 1
        ws.cell(row=1, column=next_col_idx, value=IMPORTED_COL_HEADER)
        col[IMPORTED_COL_HEADER] = next_col_idx - 1
        print(f"Added '{IMPORTED_COL_HEADER}' column.")

    imported_col_idx = col[IMPORTED_COL_HEADER] + 1

    suite_cache = {}
    tc_cache    = {}
    matched = already_marked = not_found = skipped = est_updated = 0

    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        name = row[col["Test"]]
        if not name:
            continue

        if col.get(IMPORTED_COL_HEADER) is not None:
            if row[col[IMPORTED_COL_HEADER]]:
                already_marked += 1
                continue

        name = str(name).strip()

        section    = row[col["Section"]]     if col.get("Section")     and row[col["Section"]]     else None
        subsection = row[col["Sub-section"]] if col.get("Sub-section") and row[col["Sub-section"]] else None

        if not section:
            section = cfg.default_suite
        section = str(section).strip()
        if subsection:
            subsection = str(subsection).strip()

        section_key = section.lower()

        if section_key not in suite_cache:
            sid, _ = _resolve_suite(cfg, cfg.project, section)
            if sid is None:
                print(f"  Row {row_num}: suite '{section}' not found in TestLink — skipping")
            suite_cache[section_key] = sid
        section_id = suite_cache[section_key]
        if section_id is None:
            skipped += 1
            continue

        if subsection is not None:
            cache_key = (section_key, subsection.lower())
            if cache_key not in suite_cache:
                sid, _ = _resolve_suite(cfg, cfg.project, subsection,
                                        parent_id=section_id)
                if sid is None:
                    print(f"  Row {row_num}: suite '{section}' > '{subsection}' not found in TestLink — skipping")
                suite_cache[cache_key] = sid
            target_suite_id = suite_cache[cache_key]
        else:
            target_suite_id = section_id

        if target_suite_id is None:
            skipped += 1
            continue

        if target_suite_id not in tc_cache:
            tc_cache[target_suite_id] = fetch_testcases_for_suite(cfg, target_suite_id)
            print(f"  Fetched {len(tc_cache[target_suite_id])} test case(s) from suite id={target_suite_id}")

        tc_id = tc_cache[target_suite_id].get(name.lower())

        if tc_id is not None:
            if not cfg.dry_run:
                ws.cell(row=row_num, column=imported_col_idx, value=tc_id)
            priority_val = row[col["Priority"]] if "Priority" in col else None
            est          = _parse_est(row[col["Est"]] if "Est" in col else None)
            if update_test_case_fields(cfg, tc_id,
                                       importance=_importance(priority_val), est=est):
                est_updated += 1
            if _is_dont_test(priority_val) and cfg.dont_test_keyword:
                add_dont_test_keyword(cfg, tc_id, cfg.dont_test_keyword)
            matched += 1
            print(f"  Row {row_num}: matched '{name}' -> tc_id={tc_id}")
        else:
            not_found += 1
            print(f"  Row {row_num}: NOT FOUND in TestLink — '{name}'")

    if not cfg.dry_run:
        wb.save(cfg.file)
        print(f"Excel saved: {cfg.file}")

    print(f"\nDone. {matched} matched ({est_updated} estimates updated), "
          f"{already_marked} already marked, {not_found} not found, {skipped} skipped (suite missing).")
    if not_found:
        print(f"\n{not_found} row(s) not found in TestLink — run 'import' to create them.")


# ---------------------------------------------------------------------------
# Sync (reconcile then import)
# ---------------------------------------------------------------------------
def _count_pending_rows(cfg, sheet_title):
    """Return the number of rows that have no Imported value."""
    wb = openpyxl.load_workbook(cfg.file)
    ws = wb[sheet_title]
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    col = {name: idx for idx, name in enumerate(headers) if name}
    imported_idx = col.get(IMPORTED_COL_HEADER)
    return sum(
        1 for row in ws.iter_rows(min_row=2, values_only=True)
        if row[col["Test"]] and not (imported_idx is not None and row[imported_idx])
    )


def run_sync(cfg):
    # Open sheet and confirm once for both steps.
    wb, ws = open_sheet(cfg)
    if not confirm_sheet(ws, cfg):
        print("Aborted.")
        return

    # Pin the resolved sheet name and suppress per-step confirmations.
    saved_sheet = cfg.sheet
    saved_yes   = cfg.yes
    cfg.sheet   = ws.title
    cfg.yes     = True

    try:
        print("\n--- Step 1: Reconcile ---")
        run_reconcile(cfg)

        pending = _count_pending_rows(cfg, cfg.sheet)
        if pending == 0:
            print("\nAll rows already in TestLink — nothing to import.")
            return

        print(f"\n{pending} row(s) pending import.")
        if not cfg.dry_run:
            cfg.yes = saved_yes   # restore so this prompt is shown normally
            answer = input("Proceed with import? [y/N] ").strip().lower()
            if answer not in ("y", "yes"):
                print("Import skipped.")
                return
            cfg.yes = True

        print("\n--- Step 2: Import ---")
        run_import(cfg)
    finally:
        cfg.sheet = saved_sheet
        cfg.yes   = saved_yes


# ---------------------------------------------------------------------------
# List suites
# ---------------------------------------------------------------------------
def _print_suites_recursive(cfg, project_id, parent_id, indent=0):
    result = call(cfg, "getTestSuitesForTestSuite", {"testsuiteid": parent_id})
    for s in _iter_suites(result):
        if not isinstance(s, dict) or not s.get("name"):
            continue
        print("  " * indent + s["name"])
        _print_suites_recursive(cfg, project_id, int(s["id"]), indent + 1)


def run_list_suites(cfg):
    result = call(cfg, "getFirstLevelTestSuitesForTestProject",
                  {"testprojectid": cfg.project})
    top = [s for s in _iter_suites(result) if isinstance(s, dict) and s.get("name")]
    if not top:
        print("No suites found for this project.")
        return
    for s in top:
        print(s["name"])
        _print_suites_recursive(cfg, cfg.project, int(s["id"]), indent=1)


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------
def build_parser():
    # Env file is loaded before parsing so os.environ.get() picks up its values.
    parent = argparse.ArgumentParser(add_help=False)
    parent.add_argument(
        "--server",
        default=os.environ.get("TESTLINK_SERVER"),
        help="TestLink XML-RPC endpoint URL  [env: TESTLINK_SERVER]",
    )
    parent.add_argument(
        "--api-key",
        default=os.environ.get("TESTLINK_API_KEY"),
        metavar="KEY", dest="api_key",
        help="TestLink API key (devKey)  [env: TESTLINK_API_KEY]",
    )
    parent.add_argument(
        "--file",
        default=os.environ.get("TESTLINK_FILE"),
        metavar="XLSX",
        help="Excel workbook path  [env: TESTLINK_FILE]",
    )
    parent.add_argument(
        "--sheet",
        default=os.environ.get("TESTLINK_SHEET"),
        help="Sheet name (default: first sheet)  [env: TESTLINK_SHEET]",
    )
    parent.add_argument(
        "--project",
        default=os.environ.get("TESTLINK_PROJECT"),
        type=int, metavar="ID",
        help="TestLink project ID  [env: TESTLINK_PROJECT]",
    )
    parent.add_argument(
        "--default-suite",
        default=os.environ.get("TESTLINK_DEFAULT_SUITE", "General"),
        dest="default_suite", metavar="NAME",
        help="Suite for rows with no Section  [env: TESTLINK_DEFAULT_SUITE]",
    )
    parent.add_argument("--dry-run", action="store_true", dest="dry_run",
                        help="Preview actions without writing to TestLink or Excel")
    parent.add_argument("--yes", "-y", action="store_true",
                        help="Skip the sheet confirmation prompt")

    parser = argparse.ArgumentParser(
        description="Import/reconcile test cases between Excel and TestLink.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_import = sub.add_parser("import", parents=[parent],
                              help="Import test cases from Excel into TestLink")
    p_import.add_argument(
        "--author",
        default=os.environ.get("TESTLINK_AUTHOR", "admin"),
        help="TestLink login used as test case author  [env: TESTLINK_AUTHOR]",
    )
    p_import.add_argument(
        "--custom-field",
        default=os.environ.get("TESTLINK_CUSTOM_FIELD", "Reference"),
        dest="custom_field", metavar="NAME",
        help="Custom field name for WI references  [env: TESTLINK_CUSTOM_FIELD]",
    )
    p_import.add_argument(
        "--dont-test-keyword",
        default=os.environ.get("TESTLINK_DONT_TEST_KEYWORD", "Don't Test"),
        dest="dont_test_keyword", metavar="KEYWORD",
        help="Keyword applied to 'D - Don't Test' cases (empty string to disable)  [env: TESTLINK_DONT_TEST_KEYWORD]",
    )

    p_reconcile = sub.add_parser("reconcile", parents=[parent],
                                 help="Back-fill the Imported column by matching test case names")
    p_reconcile.add_argument(
        "--dont-test-keyword",
        default=os.environ.get("TESTLINK_DONT_TEST_KEYWORD", "Don't Test"),
        dest="dont_test_keyword", metavar="KEYWORD",
        help="Keyword applied to matched 'D - Don't Test' cases  [env: TESTLINK_DONT_TEST_KEYWORD]",
    )

    p_sync = sub.add_parser("sync", parents=[parent],
                            help="Reconcile then import: mark existing rows, then import the rest")
    p_sync.add_argument(
        "--author",
        default=os.environ.get("TESTLINK_AUTHOR", "admin"),
        help="TestLink login used as test case author  [env: TESTLINK_AUTHOR]",
    )
    p_sync.add_argument(
        "--custom-field",
        default=os.environ.get("TESTLINK_CUSTOM_FIELD", "Reference"),
        dest="custom_field", metavar="NAME",
        help="Custom field name for WI references  [env: TESTLINK_CUSTOM_FIELD]",
    )
    p_sync.add_argument(
        "--dont-test-keyword",
        default=os.environ.get("TESTLINK_DONT_TEST_KEYWORD", "Don't Test"),
        dest="dont_test_keyword", metavar="KEYWORD",
        help="Keyword applied to 'D - Don't Test' cases  [env: TESTLINK_DONT_TEST_KEYWORD]",
    )

    sub.add_parser("list-projects", parents=[parent],
                   help="List available TestLink projects and their IDs")

    sub.add_parser("list-suites", parents=[parent],
                   help="Print all suite names in the project as an indented tree")

    return parser


def _require(cfg, *attrs):
    """Exit with a helpful message if required config values are missing."""
    missing = [a for a in attrs if not getattr(cfg, a, None)]
    if missing:
        labels = {
            "server":  "TESTLINK_SERVER  / --server",
            "api_key": "TESTLINK_API_KEY / --api-key",
            "project": "TESTLINK_PROJECT / --project",
            "file":    "TESTLINK_FILE    / --file",
        }
        for attr in missing:
            print(f"ERROR: {labels.get(attr, attr)} is required but not set.")
        print(f"\nSet these in {ENV_FILE} or pass them as CLI flags.")
        sys.exit(1)


def main():
    _load_env()
    parser = build_parser()
    cfg = parser.parse_args()

    if not hasattr(cfg, "dry_run"):
        cfg.dry_run = False
    if not hasattr(cfg, "yes"):
        cfg.yes = False
    if not hasattr(cfg, "dont_test_keyword"):
        cfg.dont_test_keyword = ""

    if cfg.command == "list-projects":
        _require(cfg, "server", "api_key")
        list_projects(cfg)
    elif cfg.command == "list-suites":
        _require(cfg, "server", "api_key", "project")
        run_list_suites(cfg)
    elif cfg.command == "import":
        _require(cfg, "server", "api_key", "project", "file")
        run_import(cfg)
    elif cfg.command == "reconcile":
        _require(cfg, "server", "api_key", "project", "file")
        run_reconcile(cfg)
    elif cfg.command == "sync":
        _require(cfg, "server", "api_key", "project", "file")
        run_sync(cfg)


if __name__ == "__main__":
    main()
