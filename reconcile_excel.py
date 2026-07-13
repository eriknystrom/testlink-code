"""
Reconcile an already-imported Excel sheet against TestLink.

For each row in the sheet, looks up the test case by name in the expected
suite in TestLink and writes its internal ID into the "Imported" column.
Rows that cannot be matched are left blank so import_excel.py will pick
them up on the next run.

Usage:
    .venv/Scripts/python reconcile_excel.py
    .venv/Scripts/python reconcile_excel.py --list-projects
"""

import sys
import xmlrpc.client

import openpyxl

# ---------------------------------------------------------------------------
# Configuration  (keep in sync with import_excel.py)
# ---------------------------------------------------------------------------
SERVER_URL   = "http://192.168.2.7:8090/lib/api/xmlrpc/v1/xmlrpc.php"
API_KEY      = "27479d7742721d5729386212d5c902ca"
EXCEL_FILE   = "Personnel Folders_Permissions Regression_for_import.xlsx"
SHEET_NAME   = "Personnel Permission Regression"

TEST_PROJECT_ID = 1

DEFAULT_SUITE        = "General"
IMPORTED_COL_HEADER  = "Imported"

# ---------------------------------------------------------------------------
# XML-RPC helpers
# ---------------------------------------------------------------------------
server = xmlrpc.client.ServerProxy(SERVER_URL)


def call(method, params: dict):
    params["devKey"] = API_KEY
    return getattr(server.tl, method)(params)


def list_projects():
    projects = call("getProjects", {})
    print("Available test projects:")
    for p in projects:
        print(f"  id={p['id']:>6}  prefix={p['prefix']:<10}  name={p['name']}")


# ---------------------------------------------------------------------------
# TestLink suite/test-case fetching
# ---------------------------------------------------------------------------
def _iter_suites(result):
    """Yield suite dicts from either a list or id-keyed dict response."""
    if isinstance(result, dict):
        yield from result.values()
    elif isinstance(result, list):
        yield from result


def get_suite_id(project_id, suite_name, parent_id=None):
    """Return the ID of an existing suite by name, or None if not found."""
    if parent_id is None:
        result = call("getFirstLevelTestSuitesForTestProject",
                      {"testprojectid": project_id})
    else:
        result = call("getTestSuitesForTestSuite",
                      {"testsuiteid": parent_id})

    for s in _iter_suites(result):
        if isinstance(s, dict) and s.get("name") == suite_name:
            return int(s["id"])
    return None


def fetch_testcases_for_suite(suite_id):
    """
    Return a dict of {tc_name: tc_id} for all test cases directly in suite_id.
    Uses deep=False — we match at the level we expect from the Excel hierarchy.
    """
    result = call("getTestCasesForTestSuite", {
        "testsuiteid": suite_id,
        "deep":        False,
        "details":     "simple",
    })

    tc_map = {}
    items = result if isinstance(result, list) else list(result.values()) if isinstance(result, dict) else []
    for tc in items:
        if isinstance(tc, dict) and tc.get("name"):
            tc_map[tc["name"].strip()] = int(tc["id"])
    return tc_map


# ---------------------------------------------------------------------------
# Main reconcile
# ---------------------------------------------------------------------------
def run_reconcile(project_id):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    col     = {name: idx for idx, name in enumerate(headers) if name}

    # Ensure Imported column exists
    if IMPORTED_COL_HEADER not in col:
        next_col_idx = ws.max_column + 1
        ws.cell(row=1, column=next_col_idx, value=IMPORTED_COL_HEADER)
        col[IMPORTED_COL_HEADER] = next_col_idx - 1
        print(f"Added '{IMPORTED_COL_HEADER}' column.")

    imported_col_idx = col[IMPORTED_COL_HEADER] + 1   # openpyxl is 1-based

    # Cache: suite_cache maps section/subsection keys -> suite_id (None = not found)
    suite_cache = {}
    # Cache: tc_cache maps suite_id -> {tc_name: tc_id}
    tc_cache    = {}

    matched = already_marked = not_found = skipped = 0

    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        name = row[col["Test"]]
        if not name:
            continue

        # Skip rows already marked
        if col.get(IMPORTED_COL_HEADER) is not None:
            imported_val = row[col[IMPORTED_COL_HEADER]]
            if imported_val:
                already_marked += 1
                continue

        name = str(name).strip()

        section    = row[col["Section"]]     if col.get("Section")     and row[col["Section"]]     else None
        subsection = row[col["Sub-section"]] if col.get("Sub-section") and row[col["Sub-section"]] else None

        if not section and not subsection:
            section, subsection = DEFAULT_SUITE, None
        elif not section:
            section = DEFAULT_SUITE
        # subsection may still be None — test case lives directly in section suite

        # --- Resolve section suite ---
        if section not in suite_cache:
            suite_cache[section] = get_suite_id(project_id, section)
            if suite_cache[section] is None:
                print(f"  Row {row_num}: suite '{section}' not found in TestLink — skipping")
        section_id = suite_cache[section]

        if section_id is None:
            skipped += 1
            continue

        # --- Resolve subsection suite ---
        if subsection is not None:
            cache_key = (section, subsection)
            if cache_key not in suite_cache:
                suite_cache[cache_key] = get_suite_id(project_id, subsection,
                                                      parent_id=section_id)
                if suite_cache[cache_key] is None:
                    print(f"  Row {row_num}: suite '{subsection}' not found under '{section}' — skipping")
            target_suite_id = suite_cache[cache_key]
        else:
            target_suite_id = section_id

        if target_suite_id is None:
            skipped += 1
            continue

        # --- Fetch test cases for this suite (cached) ---
        if target_suite_id not in tc_cache:
            tc_cache[target_suite_id] = fetch_testcases_for_suite(target_suite_id)
            print(f"  Fetched {len(tc_cache[target_suite_id])} test case(s) from suite id={target_suite_id}")

        tc_id = tc_cache[target_suite_id].get(name)

        if tc_id is not None:
            ws.cell(row=row_num, column=imported_col_idx, value=tc_id)
            matched += 1
            print(f"  Row {row_num}: matched '{name}' -> tc_id={tc_id}")
        else:
            not_found += 1
            print(f"  Row {row_num}: NOT FOUND in TestLink — '{name}'")

    wb.save(EXCEL_FILE)
    print(f"\nExcel saved: {EXCEL_FILE}")
    print(f"\nDone. {matched} matched, {already_marked} already marked, "
          f"{not_found} not found, {skipped} skipped (suite missing).")

    if not_found:
        print(f"\n{not_found} row(s) were not found in TestLink and remain blank "
              f"— run import_excel.py to import them.")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    if "--list-projects" in sys.argv:
        list_projects()
        sys.exit(0)

    if TEST_PROJECT_ID is None:
        print("TEST_PROJECT_ID is not set.")
        print("Run with --list-projects to find your project ID.")
        sys.exit(1)

    run_reconcile(TEST_PROJECT_ID)
