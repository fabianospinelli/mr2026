import xml.etree.ElementTree as ET
from pathlib import Path

from xlsx_summary import update_cells


# ============================================================
# CONFIGURATION
# ============================================================
#
# NSi2 (v2) - accessibility of spatial data sets through view
# and/or download services.
#
# Numerator  : number of records whose SpatialDataServiceType
#              value is "view" or "download".
# Denominator: total number of spatial data sets with
#              hierarchyLevel = dataset (series excluded).
#
#   NSi2 = records with SpatialDataServiceType in {view, download}
#          / dataset records * 100

# Root folder where 0_download_csw_iso19139.py stored the
# metadata (including the part_XXXX subfolders).
INPUT_DIR = Path("metadata")

# Summary workbook and the cell holding the NSi2 value.
SUMMARY_FILE = Path("summary.xlsx")
NSI2_CELL = "B24"

GMD_NAMESPACE = "http://www.isotc211.org/2005/gmd"
GCO_NAMESPACE = "http://www.isotc211.org/2005/gco"
GMX_NAMESPACE = "http://www.isotc211.org/2005/gmx"
XLINK_NAMESPACE = "http://www.w3.org/1999/xlink"

NS = {
    "gmd": GMD_NAMESPACE,
    "gco": GCO_NAMESPACE,
    "gmx": GMX_NAMESPACE,
    "xlink": XLINK_NAMESPACE,
}

# Only dataset counts for the denominator (series excluded).
DATASET_SCOPE_CODE = "dataset"

# INSPIRE SpatialDataServiceType code list (code space of the
# LocalName element that carries the service type value).
SPATIAL_DATA_SERVICE_TYPE_CODELIST = (
    "inspire.ec.europa.eu/metadata-codelist/spatialdataservicetype"
)

# SpatialDataServiceType values that count for NSi2.
SERVICE_TYPE_VALUES = {
    "view",
    "download",
}


# ============================================================
# HELPERS
# ============================================================

def _normalise(text):

    return " ".join(text.split()).lower()


def get_scope_code(root):

    scope_code = root.find(
        ".//gmd:hierarchyLevel/gmd:MD_ScopeCode",
        NS
    )

    if scope_code is None:
        return None

    value = scope_code.attrib.get("codeListValue")

    if value:
        return value.strip()

    return None


# ============================================================
# SPATIAL DATA SERVICE TYPE
# ============================================================

def has_view_or_download(root):
    """
    Return True if the record carries a SpatialDataServiceType
    whose value is "view" or "download".

    The value is expressed as a LocalName element whose codeSpace
    is the INSPIRE SpatialDataServiceType code list and whose text
    is the service type, e.g.:

        <gco:LocalName
            codeSpace="http://inspire.ec.europa.eu/
                       metadata-codelist/SpatialDataServiceType">
            download
        </gco:LocalName>

    The namespace prefix of LocalName varies between records, so it
    is matched by local name, ignoring the namespace.
    """

    for element in root.iter():

        tag = element.tag
        if not isinstance(tag, str):
            continue

        if tag.rsplit("}", 1)[-1] != "LocalName":
            continue

        code_space = _normalise(element.attrib.get("codeSpace", ""))
        if SPATIAL_DATA_SERVICE_TYPE_CODELIST not in code_space:
            continue

        value = _normalise(element.text or "")
        if value in SERVICE_TYPE_VALUES:
            return True

    return False


# ============================================================
# SCAN ALL METADATA FILES
# ============================================================

def scan_metadata(input_dir):

    xml_files = sorted(input_dir.rglob("*.xml"))

    dataset_total = 0
    service_type_total = 0

    for xml_file in xml_files:

        # Skip the capabilities document, it is not a record.
        if xml_file.name == "GetCapabilities.xml":
            continue

        try:
            root = ET.parse(xml_file).getroot()
        except ET.ParseError as error:
            print(f"  WARNING: cannot parse {xml_file.name}: {error}")
            continue

        scope = get_scope_code(root)

        # Only "dataset" counts for the denominator.
        if scope == DATASET_SCOPE_CODE:
            dataset_total += 1

        # Count any record carrying a view/download
        # SpatialDataServiceType.
        if has_view_or_download(root):
            service_type_total += 1

    return dataset_total, service_type_total


# ============================================================
# MAIN
# ============================================================

def main():

    if not INPUT_DIR.exists():
        print(
            f"Input directory not found: {INPUT_DIR}"
        )
        print(
            "Run 0_download_csw_iso19139.py first."
        )
        return

    print(f"Scanning metadata in: {INPUT_DIR}")
    print()

    dataset_total, service_type_total = scan_metadata(
        INPUT_DIR
    )

    # Percentage relative to the total number of datasets,
    # rounded to the nearest integer.
    if dataset_total > 0:
        percentage = round(
            service_type_total / dataset_total * 100
        )
    else:
        percentage = 0

    # --------------------------------------------------------
    # REPORT
    # --------------------------------------------------------

    print("=" * 60)
    print("NSi2 (v2) - ACCESSIBILITY OF SPATIAL DATA SETS (INSPIRE)")
    print("SpatialDataServiceType = view or download")
    print("Denominator = dataset only (series excluded)")
    print("=" * 60)
    print(f"Spatial data sets (dataset only)      : {dataset_total}")
    print(f"Records with view/download type       : {service_type_total}")
    print("-" * 60)
    print(f"NSi2 (%)                              : {percentage}")
    print("=" * 60)

    # --------------------------------------------------------
    # UPDATE SUMMARY WORKBOOK
    # --------------------------------------------------------

    if SUMMARY_FILE.exists():

        update_cells(
            SUMMARY_FILE,
            {NSI2_CELL: percentage},
        )

        print()
        print(
            f"Updated {SUMMARY_FILE} "
            f"cell {NSI2_CELL} = {percentage}"
        )

    else:

        print()
        print(
            f"WARNING: {SUMMARY_FILE} not found, "
            "NSi2 value was not written."
        )


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == "__main__":
    main()

