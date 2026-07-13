"""
Import test cases from Excel into TestLink via XML-RPC.

Excel columns expected (sheet: "Personnel Permission Regression"):
  Id, Test, Setup, Step, Expected, Section, Sub-section, Est, Priority,
  Bug?, WI Ref, Comments

Hierarchy created:
  Test Project
    └── Section  (top-level suite)
          └── Sub-section  (child suite)
                └── Test Case

WI references from "Bug?" and "WI Ref" are merged and stored in the
custom field "Reference" on each test case.
"Comments" is appended to the test case summary.
"""

import re
import sys
import xmlrpc.client

import openpyxl

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
SERVER_URL   = "http://192.168.2.7:8090/lib/api/xmlrpc/v1/xmlrpc.php"
API_KEY      = "27479d7742721d5729386212d5c902ca"
EXCEL_FILE   = "Personnel Folders_Permissions Regression_for_import.xlsx"
SHEET_NAME   = "Personnel Permission Regression"
AUTHOR_LOGIN = "admin"          # must be a valid TestLink login

# Set this to your TestLink project ID.
# Run with --list-projects to discover it.
TEST_PROJECT_ID = 1

# Name of the custom field in TestLink that holds WI references.
REFERENCE_CUSTOM_FIELD = "Reference"

# Suite name used when a row has no Section or Sub-section value.
DEFAULT_SUITE = "General"

# ---------------------------------------------------------------------------
# Priority mapping: Excel value -> TestLink importance (1=Low,2=Medium,3=High)
# ---------------------------------------------------------------------------
PRIORITY_MAP = {
    "A - Test Always":      3,
    "B - Test every other": 2,
    "C - Test once":        1,
    "D - Don't test":       1,
}

# ---------------------------------------------------------------------------
# XML-RPC helpers
# ---------------------------------------------------------------------------
server = xmlrpc.client.ServerProxy(SERVER_URL)


def call(method, params: dict):
    """Call a tl.* XML-RPC method, injecting the dev key automatically."""
    params["devKey"] = API_KEY
    return getattr(server.tl, method)(params)


def check_ok(result, context=""):
    """Return True when the result is not an error struct."""
    if isinstance(result, list):
        result = result[0]
    if isinstance(result, dict) and result.get("code"):
        print(f"  ERROR {context}: [{result['code']}] {result.get('message', '')}")
        return False
    return True


def list_projects():
    projects = call("getProjects", {})
    print("Available test projects:")
    for p in projects:
        print(f"  id={p['id']:>6}  prefix={p['prefix']:<10}  name={p['name']}")


# ---------------------------------------------------------------------------
# WI reference extraction
# ---------------------------------------------------------------------------
def extract_wi_refs(bug_val, wi_ref_val):
    """
    Merge Bug? and WI Ref cells into a deduplicated list of reference strings.
    Splits on commas, semicolons, and newlines; skips blank tokens.
    """
    refs = []
    for val in (bug_val, wi_ref_val):
        if not val:
            continue
        text = str(val).strip()
        if not text:
            continue
        for part in re.split(r"[,;\n\r]+", text):
            part = part.strip()
            if part:
                refs.append(part)
    seen = set()
    return [r for r in refs if not (r in seen or seen.add(r))]


# ---------------------------------------------------------------------------
# Suite helpers
# ---------------------------------------------------------------------------
def get_or_create_suite(project_id, suite_name, parent_id=None):
    """
    Create a test suite; if a duplicate is blocked, look up the existing one.
    Returns suite_id or None on error.
    """

    # Strip suite name of whitespace as that is likely user entry error
    suite_name = suite_name.strip() if suite_name else ""
    params = {
        "testprojectid":          project_id,
        "testsuitename":          suite_name,
        "actiononduplicatedname": "block",
    }
    if parent_id is not None:
        params["parentid"] = parent_id

    result = call("createTestSuite", params)
    if isinstance(result, list):
        result = result[0]

    if isinstance(result, dict) and result.get("id"):
        return int(result["id"])

    # Duplicate-blocked response: {'status_ok': 0, 'id': 0, 'msg': '...'}  (no 'code' key)
    # IXR error response:         {'code': ..., 'message': '...'}
    # Both have no positive 'id' — fall back to lookup in both cases.
    if isinstance(result, dict):
        suites = _find_suite_by_name(project_id, suite_name, parent_id)
        if suites:
            return int(suites[0]["id"])
        print(f"  ERROR: could not find existing suite '{suite_name}': {result.get('msg') or result.get('message') or result}")
        return None

    print(f"  Unexpected response creating suite '{suite_name}': {result}")
    return None


def _find_suite_by_name(project_id, suite_name, parent_id=None):
    if parent_id is None:
        result = call("getFirstLevelTestSuitesForTestProject",
                      {"testprojectid": project_id})
    else:
        result = call("getTestSuitesForTestSuite",
                      {"testsuiteid": parent_id})

    # API returns a dict keyed by node ID or a list depending on version/context
    if isinstance(result, dict):
        suites = result.values()
    elif isinstance(result, list):
        suites = result
    else:
        return []

    return [s for s in suites if isinstance(s, dict) and s.get("name") == suite_name]


# ---------------------------------------------------------------------------
# Test case helpers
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


def create_test_case(project_id, suite_id, row_data):
    """Create a test case and return its internal ID, or None on failure."""
    name     = row_data["name"]
    summary  = name
    comments = str(row_data["comments"]).strip() if row_data["comments"] else ""
    if comments:
        summary = f"{summary}\n\n{comments}"

    params = {
        "testprojectid":          project_id,
        "testsuiteid":            suite_id,
        "testcasename":           name,
        "authorlogin":            AUTHOR_LOGIN,
        "summary":                summary,
        "preconditions":          str(row_data["setup"]).strip() if row_data["setup"] else "",
        "steps":                  build_steps(row_data["step"], row_data["expected"]),
        "importance":             PRIORITY_MAP.get(row_data["priority"], 2),
        "executiontype":          1,
        "checkduplicatedname":    1,
        "actiononduplicatedname": "generate_new",
    }

    if row_data["est"] is not None:
        try:
            params["estimatedexecduration"] = float(row_data["est"])
        except (ValueError, TypeError):
            pass

    result = call("createTestCase", params)
    if isinstance(result, list) and result:
        item = result[0]
        if not item.get("code"):
            return int(item["id"])
        print(f"  ERROR createTestCase '{name}': [{item['code']}] {item.get('message', '')}")
    return None


def set_reference_field(project_id, tc_id, reference_value):
    """Write the Reference custom field on a test case (version 1)."""
    result = call("updateTestCaseCustomFieldDesignValue", {
        "testprojectid":    project_id,
        "testcaseid":       tc_id,
        "version":          1,
        "customfields":     {REFERENCE_CUSTOM_FIELD: reference_value},
    })
    if result is not None and not check_ok(result, context=f"setReference tc_id={tc_id}"):
        return False
    return True


# ---------------------------------------------------------------------------
# Main import
# ---------------------------------------------------------------------------
IMPORTED_COL_HEADER = "Imported"


def _ensure_imported_column(ws, col):
    """Add the Imported column header if absent; return its 1-based column index."""
    if IMPORTED_COL_HEADER in col:
        return col[IMPORTED_COL_HEADER] + 1   # col dict is 0-based; openpyxl is 1-based

    next_col_idx = ws.max_column + 1
    ws.cell(row=1, column=next_col_idx, value=IMPORTED_COL_HEADER)
    col[IMPORTED_COL_HEADER] = next_col_idx - 1   # keep col dict 0-based
    return next_col_idx


def run_import(project_id):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    col     = {name: idx for idx, name in enumerate(headers) if name}

    imported_col_idx = _ensure_imported_column(ws, col)

    suite_cache = {}
    failed_rows = []   # list of (row_num, name, reason)
    total = created = skipped = errors = 0

    try:
        for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            name = row[col["Test"]]
            if not name:
                continue

            # --- Skip already-imported rows ---
            if col.get(IMPORTED_COL_HEADER) is not None:
                imported_val = row[col[IMPORTED_COL_HEADER]]
                if imported_val:
                    skipped += 1
                    continue

            total += 1
            section    = row[col["Section"]]     if col.get("Section")     and row[col["Section"]]     else None
            subsection = row[col["Sub-section"]] if col.get("Sub-section") and row[col["Sub-section"]] else None

            if not section and not subsection:
                section    = DEFAULT_SUITE
                subsection = None
            elif not section:
                section    = DEFAULT_SUITE
            elif not subsection:
                pass

            # --- Suites ---
            if section not in suite_cache:
                sid = get_or_create_suite(project_id, section)
                if sid is None:
                    errors += 1
                    failed_rows.append((row_num, name, f"could not create suite '{section}'"))
                    continue
                suite_cache[section] = sid
                print(f"Suite: {section} (id={sid})")

            if subsection is not None:
                cache_key = (section, subsection)
                if cache_key not in suite_cache:
                    sid = get_or_create_suite(project_id, subsection,
                                              parent_id=suite_cache[section])
                    if sid is None:
                        errors += 1
                        failed_rows.append((row_num, name, f"could not create suite '{subsection}'"))
                        continue
                    suite_cache[cache_key] = sid
                    print(f"  Suite: {subsection} (id={sid})")
            else:
                cache_key = section

            # --- WI references ---
            bug_val    = row[col["Bug?"]]   if "Bug?"   in col else None
            wi_ref_val = row[col["WI Ref"]] if "WI Ref" in col else None
            wi_refs    = extract_wi_refs(bug_val, wi_ref_val)

            # --- Test case ---
            tc_id = create_test_case(project_id, suite_cache[cache_key], {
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
                failed_rows.append((row_num, name, "createTestCase failed (see error above)"))
                continue

            # --- Reference custom field ---
            if wi_refs:
                set_reference_field(project_id, tc_id, ", ".join(wi_refs))

            # --- Mark row as imported ---
            ws.cell(row=row_num, column=imported_col_idx, value=tc_id)

            created += 1
            ref_label = f" [Ref: {', '.join(wi_refs)}]" if wi_refs else ""
            print(f"    + [{section} > {subsection}] {name}{ref_label}")

    finally:
        wb.save(EXCEL_FILE)
        print(f"Excel saved: {EXCEL_FILE}")

    print(f"\nDone. {total} attempted, {created} created, {skipped} skipped (already imported), {errors} errors.")
    if failed_rows:
        print("\nFailed rows:")
        for row_num, name, reason in failed_rows:
            print(f"  Row {row_num:>4}: {name!r} — {reason}")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    if "--list-projects" in sys.argv:
        list_projects()
        sys.exit(0)

    if TEST_PROJECT_ID is None:
        print("TEST_PROJECT_ID is not set.")
        print("Run with --list-projects to find your project ID, "
              "then set it at the top of this script.")
        sys.exit(1)

    run_import(TEST_PROJECT_ID)
