#!/usr/bin/env python3
"""Process RTWP antenna measurements from a sectioned CSV report.

Only the ``RTWP (dBm)`` section is read. Rows belonging to PHYANT-only RX
carriers and all other report sections (VSWR, RSSI, ETP, etc.) are excluded.

Usage:
    python rtwp_antenna_processor.py "sample input file.csv" "rtwp_output.xlsx"

Dependencies:
    pandas, numpy, openpyxl

Output columns deliberately preserve the supplied reference workbook's exact
labels, including its ``RWTP`` spelling:
    Period start time, LNCEL Name, RWTP Rx ant 1..4, Rx diversity
"""

from __future__ import annotations

import argparse
import csv
import io
import math
import re
from collections import OrderedDict
from pathlib import Path
from typing import Any, BinaryIO, Dict, List, Mapping, Optional, Sequence, Tuple, Union

import numpy as np
import pandas as pd


OUTPUT_COLUMNS = [
    "Period start time",
    "LNCEL Name",
    "RWTP Rx ant 1",
    "RWTP Rx ant 2",
    "RWTP Rx ant 3",
    "RWTP Rx ant 4",
    "Rx diversity",
]

VALID_ANTENNAS = {"ANT1", "ANT2", "ANT3", "ANT4"}
RTWP_SECTION_PATTERN = re.compile(r"^RTWP\s*(?:\(\s*)?DBM\s*\)?$", re.IGNORECASE)


def _text(value: Any) -> str:
    """Convert a cell value to stripped text without turning NaN into 'nan'."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def _normalise_header(value: Any) -> str:
    """Normalise a header so case and harmless punctuation differences work."""
    return re.sub(r"[^a-z0-9]+", "", _text(value).lower())


def validate_float(value: Any) -> Optional[float]:
    """Return a finite float, or None for blank, invalid, NaN, or infinite data."""
    raw = _text(value)
    if not raw:
        return None
    try:
        number = float(raw)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if math.isfinite(number) else None


def read_input_csv(source: Union[str, Path, BinaryIO]) -> pd.DataFrame:
    """Read a sectioned CSV, padding shorter section rows to the widest row."""
    raw_data = (
        Path(source).read_bytes()
        if isinstance(source, (str, Path))
        else source.read()
    )
    if isinstance(raw_data, bytes):
        try:
            text = raw_data.decode("utf-8-sig")
        except UnicodeDecodeError:
            # Some network-element exports are encoded as Windows-1252.
            text = raw_data.decode("cp1252")
    else:
        text = raw_data

    rows = list(csv.reader(io.StringIO(text, newline="")))
    column_count = max((len(row) for row in rows), default=0)
    padded_rows = [
        row + [""] * (column_count - len(row))
        for row in rows
    ]
    return pd.DataFrame(padded_rows, dtype=str)


def _is_rtwp_section_title(row: Sequence[Any]) -> bool:
    """Check for the RTWP section marker, e.g. 'RTWP (dBm)' or 'RTWP dBm'."""
    nonempty = [_text(value) for value in row if _text(value)]
    return len(nonempty) == 1 and bool(RTWP_SECTION_PATTERN.fullmatch(nonempty[0]))


def _is_single_cell_section_title(row: Sequence[Any]) -> bool:
    """Identify the next section boundary (a single non-empty title cell)."""
    nonempty = [_text(value) for value in row if _text(value)]
    if len(nonempty) != 1:
        return False
    title = nonempty[0]
    # A malformed/incomplete data row may contain only a radio-module name.
    # Do not mistake that identifier for the start of another report section.
    upper_title = title.upper()
    if upper_title.startswith(("RMOD", "RADIO MODULE", "ANT", "LNCEL", "NRCELL")):
        return False
    # The report uses titles such as RSSI (dBm) and ETP (mW). Other single-cell
    # metric headings are also valid section boundaries.
    return True


def extract_rtwp_section(input_df: pd.DataFrame) -> Tuple[pd.DataFrame, List[str], int]:
    """Extract only RTWP rows and return data, timestamps, and header row index.

    The returned DataFrame has normalised required columns plus timestamp
    columns. The header row is detected within the RTWP section; rows from all
    other report sections are never passed to the transformation stage.
    """
    if input_df is None or input_df.empty:
        raise ValueError("The input CSV is empty.")

    marker_indices = [
        row_idx
        for row_idx in range(len(input_df))
        if _is_rtwp_section_title(input_df.iloc[row_idx].tolist())
    ]
    if not marker_indices:
        raise ValueError(
            "Could not find the 'RTWP (dBm)' section. Check the source report."
        )
    if len(marker_indices) > 1:
        raise ValueError(
            "More than one 'RTWP (dBm)' section was found; the input is ambiguous."
        )

    section_title_idx = marker_indices[0]
    header_idx: Optional[int] = None
    for row_idx in range(section_title_idx + 1, len(input_df)):
        row = input_df.iloc[row_idx].tolist()
        headers = {_normalise_header(value) for value in row}
        if {"radiomodule", "antennaport", "rxcarrier"}.issubset(headers):
            header_idx = row_idx
            break
        if _is_single_cell_section_title(row):
            break

    if header_idx is None:
        raise ValueError(
            "The RTWP section was found, but its header row is missing one or more "
            "required columns: Radio module, Antenna/Port, RX carrier."
        )

    raw_headers = [_text(value) for value in input_df.iloc[header_idx].tolist()]
    header_lookup = {_normalise_header(value): idx for idx, value in enumerate(raw_headers) if _text(value)}
    required_indices = {
        "Radio module": header_lookup["radiomodule"],
        "Antenna/Port": header_lookup["antennaport"],
        "RX carrier": header_lookup["rxcarrier"],
    }

    last_required_idx = max(required_indices.values())
    timestamp_indices = [
        idx for idx in range(last_required_idx + 1, len(raw_headers))
        if _text(raw_headers[idx])
    ]
    if not timestamp_indices:
        raise ValueError("No timestamp columns were found in the RTWP section.")

    section_end = len(input_df)
    for row_idx in range(header_idx + 1, len(input_df)):
        row = input_df.iloc[row_idx].tolist()
        if _is_single_cell_section_title(row):
            section_end = row_idx
            break

    records: List[Dict[str, Any]] = []
    for row_idx in range(header_idx + 1, section_end):
        row = input_df.iloc[row_idx].tolist()
        if not any(_text(value) for value in row):
            continue

        module = _text(row[required_indices["Radio module"]]) if required_indices["Radio module"] < len(row) else ""
        antenna = _text(row[required_indices["Antenna/Port"]]).upper() if required_indices["Antenna/Port"] < len(row) else ""
        carrier = _text(row[required_indices["RX carrier"]]) if required_indices["RX carrier"] < len(row) else ""

        # Ignore non-data rows with no carrier. A partly populated measurement
        # row is not safe to map and should be reported clearly.
        if not carrier:
            raise ValueError(
                f"Malformed non-empty row {row_idx + 1} in RTWP section: RX carrier is blank."
            )
        if not module:
            raise ValueError(
                f"Malformed RTWP row {row_idx + 1}: Radio module is blank for {carrier!r}."
            )

        measurement_values = [
            _text(row[idx]) if idx < len(row) else ""
            for idx in timestamp_indices
        ]
        records.append(
            {
                "_source_row": row_idx + 1,
                "Radio module": module,
                "Antenna/Port": antenna,
                "RX carrier": carrier,
                **{
                    raw_headers[idx]: measurement_values[pos]
                    for pos, idx in enumerate(timestamp_indices)
                },
            }
        )

    if not records:
        raise ValueError("No data rows were found under the RTWP (dBm) section.")

    column_order = [
        "Radio module",
        "Antenna/Port",
        "RX carrier",
        *[raw_headers[idx] for idx in timestamp_indices],
        "_source_row",
    ]
    section_df = pd.DataFrame(records, columns=column_order)
    timestamp_columns = [raw_headers[idx] for idx in timestamp_indices]
    return section_df, timestamp_columns, header_idx + 1


def map_antenna_ports(carrier_rows: pd.DataFrame) -> Dict[Tuple[str, str], int]:
    """Map source (radio module, antenna) pairs to zero-based Rx branch indexes.

    Rules:
      * One module: ANT1..ANT4 map to Rx ant1..4.
      * One module with exactly ANT1 + ANT2 or ANT1 + ANT3: the present
        secondary port maps to Rx ant2 (ANT3 is intentionally compacted).
      * Two modules: first module ANT1/ANT3 -> Rx ant1/ant2; second module
        ANT1/ANT3 -> Rx ant3/ant4.
    """
    module_order = list(OrderedDict.fromkeys(carrier_rows["Radio module"].tolist()))
    module_ports: Dict[str, set] = {
        module: set(
            carrier_rows.loc[carrier_rows["Radio module"] == module, "Antenna/Port"].tolist()
        )
        for module in module_order
    }

    if len(module_order) == 1:
        module = module_order[0]
        antenna_set = module_ports[module]
        if (
            len(antenna_set) == 2
            and "ANT1" in antenna_set
            and ("ANT2" in antenna_set or "ANT3" in antenna_set)
        ):
            second_antenna = "ANT2" if "ANT2" in antenna_set else "ANT3"
            return {(module, "ANT1"): 0, (module, second_antenna): 1}

        return {
            (module, "ANT1"): 0,
            (module, "ANT2"): 1,
            (module, "ANT3"): 2,
            (module, "ANT4"): 3,
        }

    if len(module_order) == 2:
        first_module, second_module = module_order
        return {
            (first_module, "ANT1"): 0,
            (first_module, "ANT3"): 1,
            (second_module, "ANT1"): 2,
            (second_module, "ANT3"): 3,
        }

    carrier = carrier_rows["RX carrier"].iloc[0]
    raise ValueError(
        f"RX carrier {carrier!r} has {len(module_order)} ANT-configured radio modules. "
        "The supplied rules define only one- and two-module configurations."
    )


def calculate_rx_diversity(antenna_values: Sequence[Any]) -> float:
    """Return max(valid branches) - min(valid branches), excluding invalid data.

    If all four branches are blank/invalid, return 0.0 to match the supplied
    output workbook's convention. One valid branch also yields 0.0.
    """
    valid_values = [
        value for value in (validate_float(item) for item in antenna_values)
        if value is not None
    ]
    if not valid_values:
        return 0.0
    return round(max(valid_values) - min(valid_values), 10)


def process_rtwp_data(input_df: pd.DataFrame) -> pd.DataFrame:
    """Transform a full sectioned CSV DataFrame into the requested output table."""
    section_df, timestamp_columns, _header_row_1based = extract_rtwp_section(input_df)

    # Identify PHYANT-only carriers before mapping. If a carrier has at least
    # one valid ANT1..ANT4 row, the ANT rows are used and PHYANT rows ignored.
    carrier_order = list(OrderedDict.fromkeys(section_df["RX carrier"].tolist()))
    ports_by_carrier = {
        carrier: set(section_df.loc[section_df["RX carrier"] == carrier, "Antenna/Port"].tolist())
        for carrier in carrier_order
    }
    excluded_phyant_carriers = [
        carrier
        for carrier in carrier_order
        if "PHYANT" in ports_by_carrier[carrier]
        and not (ports_by_carrier[carrier] & VALID_ANTENNAS)
    ]

    eligible_rows = section_df[
        section_df["Antenna/Port"].isin(VALID_ANTENNAS)
    ].copy()

    if eligible_rows.empty:
        raise ValueError(
            "No ANT1..ANT4 records were found in the RTWP section. "
            "PHYANT-only carriers are intentionally excluded."
        )

    # Reject duplicate source keys: choosing one record would require an
    # assumption not specified by the mapping rules.
    duplicate_mask = eligible_rows.duplicated(
        subset=["RX carrier", "Radio module", "Antenna/Port"], keep=False
    )
    if duplicate_mask.any():
        duplicates = eligible_rows.loc[
            duplicate_mask,
            ["RX carrier", "Radio module", "Antenna/Port", "_source_row"],
        ].to_dict("records")
        raise ValueError(
            "Duplicate antenna records found in the RTWP section for the same "
            f"carrier/module/port. Resolve these rows before processing: {duplicates[:10]}"
        )

    # Validate and convert all measurement cells once. Invalid readings become
    # None and therefore appear as blank cells in Excel.
    for timestamp in timestamp_columns:
        eligible_rows[timestamp] = eligible_rows[timestamp].map(validate_float)

    output_rows: List[List[Any]] = []
    processed_carriers: List[str] = []

    for carrier in carrier_order:
        if carrier in excluded_phyant_carriers:
            continue

        carrier_rows = eligible_rows[eligible_rows["RX carrier"] == carrier].copy()
        if carrier_rows.empty:
            # There may be a row on a non-ANT, non-PHYANT port. It is not a
            # configured ANT carrier and is not mapped.
            continue

        port_map = map_antenna_ports(carrier_rows)
        processed_carriers.append(carrier)

        # Each source row is one branch over all timestamps. Materialise one
        # compact timestamp x 4-branch matrix for this carrier.
        mapped_values: List[List[Optional[float]]] = [
            [None, None, None, None] for _ in timestamp_columns
        ]

        for _, source_row in carrier_rows.iterrows():
            source_key = (source_row["Radio module"], source_row["Antenna/Port"])
            output_branch = port_map.get(source_key)
            if output_branch is None:
                # For two-module configurations, only ANT1 and ANT3 are
                # specified by the rules. Other ports remain unmapped.
                continue
            for time_idx, timestamp in enumerate(timestamp_columns):
                value = source_row[timestamp]
                if value is not None and not pd.isna(value):
                    mapped_values[time_idx][output_branch] = float(value)

        for time_idx, timestamp in enumerate(timestamp_columns):
            branches = mapped_values[time_idx]
            output_rows.append(
                [
                    timestamp,
                    carrier,
                    *branches,
                    calculate_rx_diversity(branches),
                ]
            )

    if not output_rows:
        raise ValueError("No ANT-configured RX carriers could be processed.")

    output_df = pd.DataFrame(output_rows, columns=OUTPUT_COLUMNS)
    # Attributes are used by the Streamlit UI for a clear processing summary.
    output_df.attrs["excluded_phyant_carriers"] = excluded_phyant_carriers
    output_df.attrs["processed_carriers"] = processed_carriers
    output_df.attrs["timestamp_columns"] = timestamp_columns
    output_df.attrs["rtwp_source_rows"] = int(len(section_df))
    return output_df


def output_workbook_bytes(output_df: pd.DataFrame) -> bytes:
    """Build a formatted XLSX workbook in memory for the CLI or Streamlit UI."""
    from io import BytesIO
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        output_df.to_excel(writer, index=False, sheet_name="Sheet1")
        ws = writer.sheets["Sheet1"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(bold=True, color="FFFFFF")
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        widths = {1: 22, 2: 54, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16}
        for col_idx, width in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        for row in ws.iter_rows(min_row=2, min_col=3, max_col=7):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    cell.number_format = "0.0#"

        ws.row_dimensions[1].height = 24
    return buffer.getvalue()


def write_output_file(output_df: pd.DataFrame, output_path: Union[str, Path]) -> None:
    """Write output_df to an Excel file, preserving the supplied seven-column layout."""
    output_path = Path(output_path)
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError("Output path must end with .xlsx.")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_bytes(output_workbook_bytes(output_df))


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Extract RTWP (dBm) only, exclude PHYANT-only RX carriers, map antenna "
            "branches, and calculate Rx diversity."
        )
    )
    parser.add_argument("input_file", help="Path to the source sectioned .csv file")
    parser.add_argument("output_file", help="Path for the processed .xlsx file")
    args = parser.parse_args()

    try:
        raw_df = read_input_csv(args.input_file)
        output_df = process_rtwp_data(raw_df)
        write_output_file(output_df, args.output_file)

        excluded = output_df.attrs.get("excluded_phyant_carriers", [])
        processed = output_df.attrs.get("processed_carriers", [])
        timestamps = output_df.attrs.get("timestamp_columns", [])
        print(f"Completed: {len(output_df):,} output records written to {args.output_file}")
        print(f"Processed RX carriers: {len(processed):,}")
        print(f"Timestamps per carrier: {len(timestamps):,}")
        print(f"PHYANT-only carriers excluded: {len(excluded):,}")
        if excluded:
            print("Excluded carriers: " + ", ".join(excluded))
    except (FileNotFoundError, PermissionError, ValueError, OSError) as error:
        parser.exit(status=1, message=f"Error: {error}\n")


if __name__ == "__main__":
    main()
