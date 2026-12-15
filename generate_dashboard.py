"""
Generate the country dashboard (e.g. IT.html) from country_dashboard.html.

The country is read from metadata/download_state.json, written by
0_download_csw_iso19139.py. A copy of the template country_dashboard.html is
created with the name <COUNTRY>.html (for example IT.html after the harvest
of Italy) and its placeholders are replaced with the values computed by the
other scripts:

    #COUNTRY_NAME#          country of the harvest (code of countries_config.csv)
    #COUNTRY_ENDPOINT#      endpoint URL                      (summary.xlsx B1)
    #COUNTRY_DATE_HARVEST#  date/time of the harvest          (summary.xlsx B2)
    #NUM_DATASET#           records with scope code "dataset" (counted in metadata/)
    #NUM_SERIES#            records with scope code "series"  (counted in metadata/)
    #NUM_SERVICES#          records with scope code "service" (counted in metadata/)
    #DSi_1_1# ... #DSi_1_5# indicators DSi1.1 - DSi1.5        (summary.xlsx B7 - B11)

The template is never modified. Only the Python standard library is used.

It has to run after the indicator scripts (1_ ... 5_), because the DSi values
are read from summary.xlsx. The copy is made only when the metadata download
is complete: with an interrupted download the figures would be partial.

Usage:
    python generate_dashboard.py
"""

import html
import json
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

from display_results import read_cells


# ============================================================
# CONFIGURATION
# ============================================================

TEMPLATE_FILE = Path("country_dashboard.html")

SUMMARY_FILE = Path("summary.xlsx")

# Records harvested by 0_download_csw_iso19139.py.
INPUT_DIR = Path("metadata")

# Progress file of 0_download_csw_iso19139.py (holds the country).
STATE_FILE = INPUT_DIR / "download_state.json"

# Cells of summary.xlsx (first sheet).
ENDPOINT_CELL = "B1"
DATE_CELL = "B2"
DSI_CELLS = {
    "#DSi_1_1#": "B7",
    "#DSi_1_2#": "B8",
    "#DSi_1_3#": "B9",
    "#DSi_1_4#": "B10",
    "#DSi_1_5#": "B11",
}

# Text written when a value is not available.
NOT_AVAILABLE = "n/a"

GMD_NAMESPACE = "http://www.isotc211.org/2005/gmd"
NS = {"gmd": GMD_NAMESPACE}

# Characters that cannot be used in a file name.
UNSAFE_CHARACTERS = re.compile(r'[<>:"/\\|?*\s]')


# ============================================================
# READ THE VALUES
# ============================================================

def read_state():

    try:

        state = json.loads(STATE_FILE.read_text(encoding="utf-8"))

    except (OSError, ValueError):

        return None

    return state if isinstance(state, dict) else None


def get_scope_code(xml_file):
    """Resource type of a record (same rule as 1_calculate_DSi1.1.py)."""

    try:

        root = ET.parse(xml_file).getroot()

    except (ET.ParseError, OSError) as error:

        print(f"  WARNING: cannot parse {xml_file.name}: {error}")

        return None

    scope_code = root.find(".//gmd:hierarchyLevel/gmd:MD_ScopeCode", NS)

    if scope_code is None:
        return None

    value = scope_code.attrib.get("codeListValue")

    return value.strip() if value else None


def count_resource_types(input_dir):
    """Return {"dataset": n, "series": n, "service": n} for the records."""

    counts = {"dataset": 0, "series": 0, "service": 0}

    for xml_file in sorted(input_dir.rglob("*.xml")):

        # The capabilities document is not a record.
        if xml_file.name == "GetCapabilities.xml":
            continue

        scope = get_scope_code(xml_file)

        if scope in counts:
            counts[scope] += 1

    return counts


def cell_text(cells, cell):
    """Text of a cell of summary.xlsx, or None when it is empty."""

    value = cells.get(cell)

    # read_cells returns strings or numbers, empty cells as "".
    if value is None:
        return None

    if isinstance(value, float) and value.is_integer():
        value = int(value)

    value = str(value).strip()

    return value or None


# ============================================================
# MAIN
# ============================================================

def main():

    if not TEMPLATE_FILE.exists():

        print(f"WARNING: template {TEMPLATE_FILE} not found. Dashboard not created.")

        return 1

    if not SUMMARY_FILE.exists():

        print(f"WARNING: {SUMMARY_FILE} not found. Dashboard not created.")

        return 1

    state = read_state()

    if state is None:

        print(
            f"WARNING: {STATE_FILE} not found or unreadable, the harvested "
            "country is unknown. Dashboard not created."
        )

        return 1

    country = str(state.get("country") or "").strip()

    if not country:

        print("WARNING: no country in the download state. Dashboard not created.")

        return 1

    if not state.get("completed"):

        print(
            f"WARNING: the metadata download of {country} is not complete, "
            "the figures are partial. Dashboard not created."
        )

        return 1

    # --------------------------------------------------------
    # Values
    # --------------------------------------------------------

    try:

        cells = read_cells(str(SUMMARY_FILE))

    except Exception as error:  # damaged or locked workbook

        print(f"WARNING: cannot read {SUMMARY_FILE}: {error}. Dashboard not created.")

        return 1

    counts = count_resource_types(INPUT_DIR)

    values = {
        "#COUNTRY_NAME#": country,
        "#COUNTRY_ENDPOINT#": cell_text(cells, ENDPOINT_CELL) or state.get("service_url"),
        "#COUNTRY_DATE_HARVEST#": cell_text(cells, DATE_CELL),
        "#NUM_DATASET#": counts["dataset"],
        "#NUM_SERIES#": counts["series"],
        "#NUM_SERVICES#": counts["service"],
    }

    for placeholder, cell in DSI_CELLS.items():
        values[placeholder] = cell_text(cells, cell)

    # The workbook must belong to the same harvest as the metadata folder.
    summary_endpoint = cell_text(cells, ENDPOINT_CELL)

    if summary_endpoint and state.get("service_url") and summary_endpoint != state["service_url"]:

        print(
            f"WARNING: the endpoint in {SUMMARY_FILE} ({ENDPOINT_CELL}) differs "
            "from the one of the last harvest. Were the indicator scripts run?"
        )

    # --------------------------------------------------------
    # Fill the template
    # --------------------------------------------------------

    # Read and write bytes: line endings and encoding of the template
    # are kept as they are.
    content = TEMPLATE_FILE.read_bytes().decode("utf-8")

    missing_values = []

    for placeholder, value in values.items():

        if placeholder not in content:

            print(f"WARNING: {placeholder} not found in {TEMPLATE_FILE}.")

            continue

        if value is None or str(value) == "":

            missing_values.append(placeholder)

            value = NOT_AVAILABLE

        # Values are text inside HTML: escape &, < and >.
        content = content.replace(placeholder, html.escape(str(value), quote=False))

    leftovers = sorted(set(re.findall(r"#[A-Za-z_0-9]+#", content)) & set(values))

    if leftovers:

        print(f"WARNING: placeholders still present: {', '.join(leftovers)}")

    target = TEMPLATE_FILE.with_name(
        UNSAFE_CHARACTERS.sub("_", country) + ".html"
    )

    try:

        target.write_bytes(content.encode("utf-8"))

    except OSError as error:

        print(f"WARNING: cannot write {target}: {error}")

        return 1

    # --------------------------------------------------------
    # Report
    # --------------------------------------------------------

    print(f"Dashboard of {country} saved to: {target}")

    for placeholder, value in values.items():

        print(f"  {placeholder:<24} = {value if value not in (None, '') else NOT_AVAILABLE}")

    if missing_values:

        print(
            f"WARNING: no value for {', '.join(missing_values)}: "
            f"'{NOT_AVAILABLE}' written."
        )

    return 0


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == "__main__":
    sys.exit(main())
