#!/usr/bin/env python3
"""
Process RTWP antenna measurements from a wide-format Excel workbook.

Expected input layout:
  - The source header row contains: Radio module, Antenna/Port, RX carrier,
    followed by one column per measurement timestamp.
  - The sample workbook has a title in row 1 and headers in row 2.

Output layout:
  Period start time | LNCEL Name | RWTP Rx ant 1..4 | Rx diversity

The output header spelling "RWTP" is intentionally retained because it is
the spelling used in the supplied sample output workbook.
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Dict, List, Tuple, Union

import numpy as np
import pandas as pd


KEY_COLUMNS = ["Radio module", "Antenna/Port", "RX carrier"]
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


def validate_input_data(
    input_df: pd.DataFrame,
) -> Tuple[pd.DataFrame, List[str]]:
    """
    Validate the input structure and normalize the three key columns.

    Timestamp columns are all columns other than the three required key
    columns. Completely empty rows are discarded. Non-empty rows with a
    missing key, unknown antenna label, or duplicate (carrier, module,
    antenna) key are rejected because they cannot be mapped unambiguously.
    """
    if input_df is None or input_df.empty:
        raise ValueError("The input worksheet is empty.")

    missing_columns = [c for c in KEY_COLUMNS if c not in input_df.columns]
    if missing_columns:
        raise ValueError(
            "Missing required input column(s): " + ", ".join(missing_columns)
        )

    timestamp_columns = [c for c in input_df.columns if c not in KEY_COLUMNS]
    if not timestamp_columns:
        raise ValueError("No timestamp/measurement columns were found.")

    data = input_df.dropna(how="all").copy()
    if data.empty:
        raise ValueError("No antenna measurement rows were found.")

    # Normalize key fields while retaining the original RX carrier text
    # for the output's LNCEL Name field.
    for column in KEY_COLUMNS:
        data[column] = data[column].map(
            lambda value: "" if pd.isna(value) else str(value).strip()
        )

    empty_key_rows = data[
        (data["Radio module"] == "")
        | (data["Antenna/Port"] == "")
        | (data["RX carrier"] == "")
    ]
    if not empty_key_rows.empty:
        source_rows = [int(i) + 1 for i in empty_key_rows.index[:10]]
        raise ValueError(
            "Non-empty input row(s) have a missing Radio module, "
            f"Antenna/Port, or RX carrier. DataFrame row index(es): {source_rows}"
        )

    data["_radio_module"] = data["Radio module"]
    data["_rx_carrier"] = data["RX carrier"]
    data["_antenna"] = data["Antenna/Port"].str.upper()

    unknown_antennas = sorted(set(data["_antenna"]) - VALID_ANTENNAS)
    if unknown_antennas:
        raise ValueError(
            "Unsupported antenna label(s): "
            + ", ".join(unknown_antennas)
            + ". Expected ANT1, ANT2, ANT3, or ANT4."
        )

    duplicate_mask = data.duplicated(
        subset=["_rx_carrier", "_radio_module", "_antenna"], keep=False
    )
    if duplicate_mask.any():
        duplicate_keys = (
            data.loc[
                duplicate_mask,
                ["_rx_carrier", "_radio_module", "_antenna"],
            ]
            .drop_duplicates()
            .head(10)
            .to_dict("records")
        )
        raise ValueError(
            "Duplicate rows found for the same RX carrier, radio module, "
            f"and antenna port: {duplicate_keys}"
        )

    return data, timestamp_columns


def map_antenna_ports(carrier_rows: pd.DataFrame) -> Dict[Tuple[str, str], int]:
    """
    Return a mapping from (radio module, antenna label) to output port index.

    One radio module:
      - Normally ANT1..ANT4 map to output ports 1..4.
      - For exactly two reported ports consisting of ANT1 plus ANT2 or ANT3,
        the second reported port fills output Rx ant 2 and Rx ant 3/4 remain
        blank. This handles the specified partial-port configuration.

    Two radio modules:
      - First module ANT1 -> Rx ant 1; ANT3 -> Rx ant 2.
      - Second module ANT1 -> Rx ant 3; ANT3 -> Rx ant 4.

    Module order is the first-appearance order in the source workbook.
    Configurations with more than two modules are rejected because no
    mapping rule for them was supplied.
    """
    module_order = list(pd.unique(carrier_rows["_radio_module"]))

    if len(module_order) == 1:
        module = module_order[0]
        antenna_set = set(carrier_rows["_antenna"])

        if (
            len(antenna_set) == 2
            and "ANT1" in antenna_set
            and ("ANT2" in antenna_set or "ANT3" in antenna_set)
        ):
            second_antenna = "ANT2" if "ANT2" in antenna_set else "ANT3"
            return {
                (module, "ANT1"): 0,
                (module, second_antenna): 1,
            }

        # Normal single-radio-module mapping.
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

    raise ValueError(
        f"RX carrier {carrier_rows['_rx_carrier'].iloc[0]!r} has "
        f"{len(module_order)} radio modules. The supplied rules define "
        "only one- and two-radio-module configurations."
    )


def calculate_rx_diversity(antenna_values: List[Union[float, None]]) -> float:
    """
    Calculate max(valid antenna values) - min(valid antenna values).

    Blank, non-numeric, NaN, and infinite values are excluded. When a
    timestamp has no valid antenna measurements, return 0.0 to match the
    convention used in the supplied sample output.
    """
    valid_values = []
    for value in antenna_values:
        if value is None:
            continue
        try:
            numeric_value = float(value)
        except (TypeError, ValueError, OverflowError):
            continue
        if np.isfinite(numeric_value):
            valid_values.append(numeric_value)

    if not valid_values:
        return 0.0
    return round(max(valid_values) - min(valid_values), 10)


def process_rtwp_data(input_df: pd.DataFrame) -> pd.DataFrame:
    """Transform the source rows into one output row per carrier/timestamp."""
    data, timestamp_columns = validate_input_data(input_df)

    # Convert every measurement column once. Invalid strings and missing
    # cells become NaN; infinities are also treated as invalid.
    numeric_measurements = data[timestamp_columns].apply(
        pd.to_numeric, errors="coerce"
    )
    numeric_measurements = numeric_measurements.replace(
        [np.inf, -np.inf], np.nan
    )

    output_rows = []

    # sort=False preserves the order in which carriers first appear in input.
    for carrier, carrier_rows in data.groupby("_rx_carrier", sort=False):
        port_mapping = map_antenna_ports(carrier_rows)

        # Four values per timestamp. None is written as an empty Excel cell.
        mapped_by_timestamp: List[List[Union[float, None]]] = [
            [None, None, None, None] for _ in timestamp_columns
        ]

        carrier_measurements = numeric_measurements.loc[
            carrier_rows.index, timestamp_columns
        ].to_numpy(dtype=float, na_value=np.nan)

        for local_row_index, source_index in enumerate(carrier_rows.index):
            radio_module = data.at[source_index, "_radio_module"]
            antenna = data.at[source_index, "_antenna"]
            output_port = port_mapping.get((radio_module, antenna))

            # ANT2/ANT4 from a two-module configuration are not part of the
            # specified two-module mapping, so unmapped ports are ignored.
            if output_port is None:
                continue

            for time_index, value in enumerate(carrier_measurements[local_row_index]):
                if np.isfinite(value):
                    mapped_by_timestamp[time_index][output_port] = float(value)

        for time_index, timestamp in enumerate(timestamp_columns):
            antenna_values = mapped_by_timestamp[time_index]
            output_rows.append(
                [
                    timestamp,
                    carrier,
                    *antenna_values,
                    calculate_rx_diversity(antenna_values),
                ]
            )

    return pd.DataFrame(output_rows, columns=OUTPUT_COLUMNS)


def write_output_file(output_df: pd.DataFrame, output_path: Union[str, Path]) -> None:
    """Write the processed table to an Excel workbook in sample format."""
    output_path = Path(output_path)
    if output_path.suffix.lower() != ".xlsx":
        raise ValueError("Output path must end with .xlsx.")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_df.to_excel(
        output_path,
        index=False,
        sheet_name="Sheet1",
        engine="openpyxl",
    )


def parse_sheet_argument(value: str):
    """Accept either a zero-based sheet index or a worksheet name."""
    return int(value) if value.isdigit() else value


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Map RTWP antenna measurements and calculate Rx diversity."
    )
    parser.add_argument("input_file", help="Path to the source .xlsx file")
    parser.add_argument("output_file", help="Path for the processed .xlsx file")
    parser.add_argument(
        "--sheet",
        default="0",
        type=parse_sheet_argument,
        help="Input worksheet name or zero-based index (default: 0)",
    )
    parser.add_argument(
        "--header-row",
        type=int,
        default=2,
        help="1-based row containing input column headers (default: 2)",
    )
    args = parser.parse_args()

    if args.header_row < 1:
        parser.error("--header-row must be 1 or greater")

    try:
        # The supplied input workbook has its column headings in Excel row 2.
        input_df = pd.read_excel(
            args.input_file,
            sheet_name=args.sheet,
            header=args.header_row - 1,
            dtype=object,
            engine="openpyxl",
        )
        output_df = process_rtwp_data(input_df)
        write_output_file(output_df, args.output_file)

        print(
            f"Completed: {len(output_df)} output rows written to "
            f"{args.output_file}"
        )
        print(
            f"Processed {output_df['LNCEL Name'].nunique()} RX carrier(s)."
        )
    except (FileNotFoundError, PermissionError, ValueError, OSError) as error:
        parser.exit(status=1, message=f"Error: {error}\n")


if __name__ == "__main__":
    main()
