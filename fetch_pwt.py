"""
Fetch PWT 11.0 and calculate Spain/Portugal Cobb–Douglas growth accounting.

Requirements:
    Python 3.10 or later. No additional packages required.

Examples:
    python3 fetch_pwt.py
    python3 fetch_pwt.py --start 1950 --end 2000
    python3 fetch_pwt.py --labor hours
    python3 fetch_pwt.py --input pwt110.xlsx
"""

import argparse
import csv
import hashlib
import io
import json
import math
import posixpath
import sys
import urllib.error
import urllib.request
import zipfile

from datetime import datetime, timezone
from pathlib import Path
from xml.etree import ElementTree as ET


# ==================================================
# Constants
# ==================================================

DOWNLOAD_URL = "https://dataverse.nl/api/access/datafile/554105"

COUNTRY_CODES = ("ESP", "PRT")

TRANSITION_YEARS = {
    "ESP": 1975,
    "PRT": 1974,
}

VARIABLES = [
    "rgdpna",  # Real GDP
    "rnna",    # Real capital stock
    "emp",     # Employment, in millions of persons
    "avh",     # Average annual hours worked
    "hc",      # Human capital index
    "labsh",   # Labor income share
]

GROWTH_COLUMNS = (
    "output_growth",
    "capital_contribution",
    "labor_contribution",
    "tfp_growth",
)

PERIODS = (
    "authoritarian",
    "transition_year",
    "post_regime",
)

# Namespaces used inside Excel's XML files.
XML_NAMESPACE = {
    "s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
}

RELATIONSHIP_NAMESPACE = (
    "http://schemas.openxmlformats.org/"
    "officeDocument/2006/relationships"
)


# ==================================================
# Download the workbook
# ==================================================

def fetch(path, refresh=False):
    """Download the workbook, or reuse an existing cached copy."""
    if path.exists() and not refresh:
        return path.read_bytes()

    request = urllib.request.Request(
        DOWNLOAD_URL,
        headers={"User-Agent": "ECON351-research/1.0"},
    )

    with urllib.request.urlopen(request, timeout=120) as response:
        workbook_bytes = response.read()

    # Excel XLSX files are ZIP archives containing XML files.
    if not zipfile.is_zipfile(io.BytesIO(workbook_bytes)):
        raise ValueError(
            "The server did not return an XLSX workbook. "
            "The existing cache was not replaced."
        )

    temporary_path = path.with_suffix(".tmp")
    temporary_path.write_bytes(workbook_bytes)
    temporary_path.replace(path)

    return workbook_bytes


# ==================================================
# Read the Excel workbook
# ==================================================

def read_shared_strings(archive):
    """Read Excel's shared text values, if present."""
    strings_path = "xl/sharedStrings.xml"

    if strings_path not in archive.namelist():
        return []

    root = ET.fromstring(archive.read(strings_path))
    string_elements = root.findall("s:si", XML_NAMESPACE)

    return [
        "".join(element.itertext())
        for element in string_elements
    ]


def find_data_worksheet(archive):
    """Find the XML file corresponding to the Data worksheet."""
    workbook_root = ET.fromstring(
        archive.read("xl/workbook.xml")
    )

    worksheets = workbook_root.findall(
        "s:sheets/s:sheet",
        XML_NAMESPACE,
    )

    data_worksheet = None

    for worksheet in worksheets:
        worksheet_name = worksheet.get("name", "").lower()

        if worksheet_name == "data":
            data_worksheet = worksheet
            break

    if data_worksheet is None:
        raise ValueError("The PWT workbook has no Data worksheet.")

    relationship_id = data_worksheet.get(
        f"{{{RELATIONSHIP_NAMESPACE}}}id"
    )

    relationships_root = ET.fromstring(
        archive.read("xl/_rels/workbook.xml.rels")
    )

    worksheet_target = None

    for relationship in relationships_root:
        if relationship.get("Id") == relationship_id:
            worksheet_target = relationship.get("Target")
            break

    if not worksheet_target:
        raise ValueError(
            "Could not locate the Data worksheet's XML file."
        )

    if worksheet_target.startswith("/"):
        return worksheet_target.lstrip("/")

    return posixpath.normpath("xl/" + worksheet_target)


def read_cell_value(cell, shared_strings):
    """Extract a cell's text or numeric value."""
    cell_type = cell.get("t")

    value = cell.findtext(
        "s:v",
        default="",
        namespaces=XML_NAMESPACE,
    )

    if cell_type == "s":
        # The value is an index into Excel's shared-string table.
        if value:
            return shared_strings[int(value)]

        return ""

    if cell_type == "inlineStr":
        inline_text = cell.find("s:is", XML_NAMESPACE)

        if inline_text is not None:
            return "".join(inline_text.itertext())

        return ""

    return value


def read_row_values(row_element, shared_strings):
    """Map Excel column letters to values, preserving blank cells."""
    values = {}

    for cell in row_element.findall("s:c", XML_NAMESPACE):
        cell_reference = cell.get("r", "")

        # For example, convert "AB25" into "AB".
        column_letters = "".join(
            character
            for character in cell_reference
            if character.isalpha()
        )

        values[column_letters] = read_cell_value(
            cell,
            shared_strings,
        )

    return values


def read_xlsx(workbook_bytes):
    """Extract Spain and Portugal records from the Data worksheet."""
    records = []
    header = None

    with zipfile.ZipFile(io.BytesIO(workbook_bytes)) as archive:
        shared_strings = read_shared_strings(archive)
        worksheet_path = find_data_worksheet(archive)

        worksheet_bytes = archive.read(worksheet_path)
        row_tag = f"{{{XML_NAMESPACE['s']}}}row"

        xml_events = ET.iterparse(
            io.BytesIO(worksheet_bytes),
            events=("end",),
        )

        for _, element in xml_events:
            if element.tag != row_tag:
                continue

            row_values = read_row_values(
                element,
                shared_strings,
            )

            if header is None:
                is_header = (
                    "countrycode" in row_values.values()
                    and "year" in row_values.values()
                )

                if is_header:
                    header = row_values

            else:
                record = {
                    variable_name: row_values.get(column, "")
                    for column, variable_name in header.items()
                }

                if record.get("countrycode") in COUNTRY_CODES:
                    records.append(record)

            element.clear()

    if not records:
        raise ValueError(
            "No Spain or Portugal records were found."
        )

    missing_variables = [
        variable
        for variable in VARIABLES
        if variable not in records[0]
    ]

    if missing_variables:
        raise ValueError(
            f"Missing expected PWT variables: {missing_variables}"
        )

    return records


# ==================================================
# Prepare and validate observations
# ==================================================

def number(value):
    """Convert a value to a finite float; otherwise return None."""
    try:
        numeric_value = float(value)

    except (ValueError, TypeError):
        return None

    if not math.isfinite(numeric_value):
        return None

    return numeric_value


def get_required_variables(labor_measure):
    """Identify the inputs needed for the chosen labor measure."""
    required_variables = ["rgdpna", "rnna", "emp"]

    if labor_measure in ("hours", "effective-hours"):
        required_variables.append("avh")

    if labor_measure == "effective-hours":
        required_variables.append("hc")

    return required_variables


def prepare_observation(record, labor_measure):
    """Convert source values to numbers and validate required inputs."""
    observation = {
        "countrycode": record["countrycode"],
        "country": record["country"],
        "year": int(record["year"]),
    }

    for variable in VARIABLES:
        observation[variable] = number(record.get(variable))

    required_variables = get_required_variables(labor_measure)

    for variable in required_variables:
        value = observation[variable]

        if value is None or value <= 0:
            country_code = observation["countrycode"]
            year = observation["year"]

            raise ValueError(
                f"{country_code} {year}: {variable} is missing "
                f"or nonpositive for labor='{labor_measure}'. "
                "Choose persons or a complete date range. "
                "No values are imputed."
            )

    return observation


def calculate_labor_input(observation, labor_measure):
    """Construct employment, hours, or human-capital-adjusted hours."""
    # PWT employment is reported in millions of persons.
    labor_input = observation["emp"] * 1_000_000

    if labor_measure in ("hours", "effective-hours"):
        labor_input *= observation["avh"]

    if labor_measure == "effective-hours":
        labor_input *= observation["hc"]

    return labor_input


def get_period(country_code, year):
    """Assign the observation to a descriptive historical period."""
    transition_year = TRANSITION_YEARS[country_code]

    if year < transition_year:
        return "authoritarian"

    if year == transition_year:
        return "transition_year"

    return "post_regime"


def calculate_coverage(country_records, country_code, start, end):
    """Report availability for each variable."""
    coverage = []

    sample_records = [
        record
        for record in country_records
        if start <= int(record["year"]) <= end
    ]

    for variable in VARIABLES:
        available_years = [
            int(record["year"])
            for record in country_records
            if number(record.get(variable)) is not None
        ]

        missing_count = sum(
            number(record.get(variable)) is None
            for record in sample_records
        )

        coverage.append({
            "countrycode": country_code,
            "variable": variable,
            "first_year": (
                min(available_years) if available_years else ""
            ),
            "last_year": (
                max(available_years) if available_years else ""
            ),
            "n_available": len(available_years),
            "missing_in_requested_sample": missing_count,
        })

    return coverage


def validate_sample(rows, start, end):
    """Require one observation for every requested country-year."""
    actual_keys = [
        (row["countrycode"], row["year"])
        for row in rows
    ]

    expected_keys = {
        (country_code, year)
        for country_code in COUNTRY_CODES
        for year in range(start, end + 1)
    }

    has_duplicates = len(actual_keys) != len(set(actual_keys))
    has_incomplete_coverage = set(actual_keys) != expected_keys

    if has_duplicates or has_incomplete_coverage:
        raise ValueError(
            "Duplicate country-years or incomplete "
            "requested annual coverage."
        )


# ==================================================
# Calculate Cobb–Douglas growth accounting
# ==================================================

def calculate_log_tfp(output, capital, labor_input, alpha):
    """
    Calculate log total factor productivity.

    Starting from:
        Y = A * K^alpha * L^(1-alpha)

    Rearranging:
        log(A) = log(Y) - alpha*log(K) - (1-alpha)*log(L)
    """
    return (
        math.log(output)
        - alpha * math.log(capital)
        - (1 - alpha) * math.log(labor_input)
    )


def calculate_growth(current, previous, alpha):
    """Calculate annual growth and capital, labor, and TFP contributions."""
    growth = {
        column: None
        for column in GROWTH_COLUMNS
    }

    # The first sample year has no preceding observation.
    if previous is None:
        return growth

    # Only calculate growth between consecutive years.
    if current["year"] != previous["year"] + 1:
        return growth

    output_growth = 100 * math.log(
        current["rgdpna"] / previous["rgdpna"]
    )

    capital_contribution = 100 * alpha * math.log(
        current["rnna"] / previous["rnna"]
    )

    labor_contribution = 100 * (1 - alpha) * math.log(
        current["labor_input"] / previous["labor_input"]
    )

    tfp_growth = (
        output_growth
        - capital_contribution
        - labor_contribution
    )

    return {
        "output_growth": output_growth,
        "capital_contribution": capital_contribution,
        "labor_contribution": labor_contribution,
        "tfp_growth": tfp_growth,
    }


def build(records, start, end, alpha, labor):
    """Build the annual dataset and variable-coverage report."""
    rows = []
    coverage = []

    for country_code in COUNTRY_CODES:
        country_records = [
            record
            for record in records
            if record["countrycode"] == country_code
        ]

        country_records.sort(
            key=lambda record: int(record["year"])
        )

        coverage.extend(
            calculate_coverage(
                country_records,
                country_code,
                start,
                end,
            )
        )

        previous_observation = None
        initial_log_tfp = None

        for record in country_records:
            year = int(record["year"])

            if not start <= year <= end:
                continue

            observation = prepare_observation(record, labor)

            labor_input = calculate_labor_input(
                observation,
                labor,
            )

            log_tfp = calculate_log_tfp(
                output=observation["rgdpna"],
                capital=observation["rnna"],
                labor_input=labor_input,
                alpha=alpha,
            )

            if initial_log_tfp is None:
                initial_log_tfp = log_tfp

            # Set each country's first sample year equal to 100.
            tfp_index = 100 * math.exp(
                log_tfp - initial_log_tfp
            )

            observation.update({
                "labor_input": labor_input,
                "alpha": alpha,
                "labor_measure": labor,
                "tfp_index": tfp_index,
                "period": get_period(country_code, year),
            })

            growth = calculate_growth(
                current=observation,
                previous=previous_observation,
                alpha=alpha,
            )

            observation.update(growth)

            rows.append(observation)
            previous_observation = observation

    validate_sample(rows, start, end)

    return rows, coverage


def summarize_periods(rows):
    """Calculate average annual growth contributions by period."""
    summary = []

    for country_code in COUNTRY_CODES:
        for period in PERIODS:
            period_rows = [
                row
                for row in rows
                if row["countrycode"] == country_code
                and row["period"] == period
                and row["output_growth"] is not None
            ]

            if not period_rows:
                continue

            number_of_changes = len(period_rows)

            result = {
                "countrycode": country_code,
                "period": period,
                "first_growth_year": period_rows[0]["year"],
                "last_growth_year": period_rows[-1]["year"],
                "n_changes": number_of_changes,
            }

            for column in GROWTH_COLUMNS:
                total = sum(
                    row[column]
                    for row in period_rows
                )

                result[column] = total / number_of_changes

            summary.append(result)

    return summary


# ==================================================
# Save outputs
# ==================================================

def write_csv(path, rows):
    """Save a list of dictionaries as a CSV file."""
    with path.open("w", newline="", encoding="utf-8") as file:
        writer = csv.DictWriter(
            file,
            fieldnames=list(rows[0]),
        )

        writer.writeheader()
        writer.writerows(rows)


def save_manifest(args, workbook_bytes):
    """Save source information and analysis settings."""
    manifest = {
        "source": "Penn World Table 11.0",
        "source_url": DOWNLOAD_URL,
        "doi": "10.34894/FABVLR",
        "sha256": hashlib.sha256(workbook_bytes).hexdigest(),
        "processed_at_utc": datetime.now(timezone.utc).isoformat(),
        "start": args.start,
        "end": args.end,
        "alpha": args.alpha,
        "labor": args.labor,
        "input_mode": (
            "local" if args.input else "download_or_cache"
        ),
        "growth_units": (
            "100 times annual log changes; "
            "contributions sum to output growth"
        ),
        "tfp_index": (
            "100 in each country's first sample year; "
            "not comparable TFP levels"
        ),
    }

    manifest_path = args.out / "manifest.json"

    manifest_path.write_text(
        json.dumps(manifest, indent=2) + "\n",
        encoding="utf-8",
    )


# ==================================================
# Command-line settings
# ==================================================

def parse_arguments():
    """Read and validate command-line arguments."""
    parser = argparse.ArgumentParser(description=__doc__)

    parser.add_argument(
        "--start",
        type=int,
        default=1950,
    )

    parser.add_argument(
        "--end",
        type=int,
        default=2000,
    )

    parser.add_argument(
        "--alpha",
        type=float,
        default=1 / 3,
        help="Assumed capital elasticity; default: 1/3",
    )

    parser.add_argument(
        "--labor",
        choices=["persons", "hours", "effective-hours"],
        default="persons",
    )

    parser.add_argument(
        "--out",
        type=Path,
        default=Path("data"),
    )

    parser.add_argument(
        "--input",
        type=Path,
        help="Read a manually downloaded PWT 11.0 Excel file",
    )

    parser.add_argument(
        "--refresh",
        action="store_true",
        help="Download again instead of using the cached workbook",
    )

    args = parser.parse_args()

    valid_years = 1950 <= args.start <= args.end <= 2023
    valid_alpha = 0 < args.alpha < 1

    if not valid_years or not valid_alpha:
        parser.error(
            "Require 1950 <= start <= end <= 2023 "
            "and 0 < alpha < 1."
        )

    return args


# ==================================================
# Run the workflow
# ==================================================

def main():
    """Load data, calculate growth accounting, and save results."""
    args = parse_arguments()

    args.out.mkdir(parents=True, exist_ok=True)

    # 1. Load the workbook.
    if args.input:
        workbook_bytes = args.input.read_bytes()

    else:
        workbook_bytes = fetch(
            path=args.out / "pwt110.xlsx",
            refresh=args.refresh,
        )

    # 2. Read Spain and Portugal observations.
    records = read_xlsx(workbook_bytes)

    # 3. Calculate annual results and data coverage.
    rows, coverage = build(
        records=records,
        start=args.start,
        end=args.end,
        alpha=args.alpha,
        labor=args.labor,
    )

    # 4. Calculate period averages.
    summary = summarize_periods(rows)

    # 5. Save results.
    write_csv(args.out / "spain_portugal.csv", rows)
    write_csv(args.out / "coverage.csv", coverage)

    if summary:
        write_csv(args.out / "period_summary.csv", summary)

    save_manifest(args, workbook_bytes)

    print(
        f"Saved {len(rows)} country-year rows "
        f"to {args.out.resolve()}"
    )


if __name__ == "__main__":
    try:
        main()

    except (
        OSError,
        ValueError,
        urllib.error.URLError,
        zipfile.BadZipFile,
    ) as error:
        print(
            f"Error: {error}\n"
            "If downloading fails, download PWT 11.0 Excel from:\n"
            "https://www.rug.nl/ggdc/productivity/pwt/\n"
            "Then run with: --input pwt110.xlsx",
            file=sys.stderr,
        )

        sys.exit(1)