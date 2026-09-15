#!/usr/bin/env python3
"""Build matrix workbook with shipment rows and transport cost columns."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from project_paths import OUTPUT_DIR, PROCESSING_DIR, ensure_workspace_dirs

CURRENCY = "EUR"
SERVICE_DROP_OFF = "Drop off & TS"
SERVICE_RETURNS_EMPTY = "Returns Empty"

COST_NAME_ROW = 1
APPLY_IF_ROW = 2
RATE_BY_ROW = 3
BRACKET_ROW = 4
COLUMN_HEADER_ROW = 5
DATA_START_ROW = 6

HEADER_FILL = PatternFill("solid", fgColor="D9D9D9")
BOLD = Font(bold=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

SHIPMENT_HEADERS = [
    "File name",
    "Tab",
    "Origin Country",
    "Origin Postal Code",
    "Destination Country",
    "Destination Postal Code",
    "Destination City",
]

METADATA_COLUMNS = {
    "Fuel Surcharge Note",
    "Activity",
    "Validity Date",
    "Location",
    "Source File",
    "Source Sheet",
    "Is Additional Tab",
    "Transfer Service Tax",
    "Extracharge High Mountain",
}

COUNTRY_TO_CODE = {
    "FRA": "FR",
    "FR": "FR",
    "FRANCE": "FR",
    "GERMANY": "DE",
    "DE": "DE",
    "SPAIN": "ES",
    "ES": "ES",
    "BELGIUM": "BE",
    "BE": "BE",
    "SWITZERLAND": "CH",
    "CH": "CH",
}

HUB_CITIES = {
    "CELRA": ("Celra", "ES"),
    "BIEBESHEIM": ("Biebesheim", "DE"),
}

BIDONS_EGARA_CITY = "Bidons Egara"
BIDONS_EGARA_POSTAL = "08232"
CELRA_CITY_ALIASES = frozenset({"celra", "cerla"})

ACCESSORIAL_COST_COLUMNS = (
    "Transfer Service Tax",
    "Extracharge High Mountain",
)

ACCESSORIAL_RA_NAMES = {
    "Transfer Service Tax": "Transfer Service",
    "Extracharge High Mountain": "Extracharge High Mountain",
}

DESTINATION_CITY_CONDITIONS = (
    {
        "name": "Celra",
        "operator": "equals",
        "values": "Celra; Barcelona",
        "scope": "all items",
    },
    {
        "name": "Biebesheim",
        "operator": "equals",
        "values": "Biebesheim; Biebesheim am Rhein; Bickenbach",
        "scope": "all items",
    },
    {
        "name": "Bidons Egara",
        "operator": "equals",
        "values": "Bidons; Bidons Egara",
        "scope": "all items",
    },
)

DROP_OFF_COST = {
    "title": "Transport cost (DO & TS + Customer Return)",
    "apply_if": "Apply if: Service does not equal 'Returns Empty'",
    "rate_by": "Rate by: Weight/kg",
}

RETURN_COST = {
    "title": "Transport cost (Return empty)",
    "apply_if": "Apply if: Service equals 'Returns Empty'",
    "rate_by": "Rate by: Per shipment",
}


@dataclass
class CostColumnSpec:
    bracket_label: str
    rate_unit: str
    source_column: str | None = None
    weight_bracket_label: str | None = None


@dataclass
class DestinationRateColumn:
    column_name: str
    dest_code: str
    dest_postal: str
    rate_kind: str


@dataclass
class CostBlock:
    title: str
    apply_if: str
    rate_by: str
    columns: list[CostColumnSpec] = field(default_factory=list)


@dataclass
class MatrixRow:
    shipment: dict[str, Any]
    costs: dict[tuple[str, str, str, str | None], float | None] = field(default_factory=dict)
    is_return: bool = False


def list_cleaned_workbooks() -> list[Path]:
    ensure_workspace_dirs()
    files = sorted(PROCESSING_DIR.glob("cleaned_*.xlsx"), reverse=True)
    return [path for path in files if not path.name.startswith("~$")]


def prompt_cleaned_workbook() -> Path:
    files = list_cleaned_workbooks()
    if not files:
        raise FileNotFoundError(
            f"No cleaned workbooks found in {PROCESSING_DIR}. "
            "Run the extraction step first."
        )

    print("\nCleaned workbooks in processing/:")
    for index, path in enumerate(files, start=1):
        marker = " (latest)" if index == 1 else ""
        print(f"  {index}. {path.name}{marker}")
    print("\nPress Enter for latest, or enter file number:")

    while True:
        raw = input("> ").strip()
        if not raw:
            return files[0]
        if raw.isdigit():
            index = int(raw) - 1
            if 0 <= index < len(files):
                return files[index]
        print("Invalid selection. Try again.")


def _cell_text(value: Any) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


RATE_DECIMAL_PLACES = 2


def _rate_value(value: Any) -> float:
    if pd.isna(value):
        return 0.0
    text = _cell_text(value)
    if not text or text.lower() == "on request":
        return 0.0
    try:
        return round(float(str(value).replace(",", ".")), RATE_DECIMAL_PLACES)
    except (TypeError, ValueError):
        return 0.0


def _has_cost(value: Any) -> bool:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return False
    try:
        return float(value) != 0.0
    except (TypeError, ValueError):
        return bool(_cell_text(value))


def _block_has_any_cost(matrix_row: MatrixRow, block: CostBlock) -> bool:
    for spec in block.columns:
        value = matrix_row.costs.get(cost_key(block, spec))
        if _has_cost(value):
            return True
    return False


def to_country_code(code_or_name: str) -> str:
    key = code_or_name.strip().upper()
    if key in COUNTRY_TO_CODE:
        return COUNTRY_TO_CODE[key]
    if len(key) == 2:
        return key
    return key[:2]


def is_locality_column(column_name: str) -> bool:
    return _cell_text(column_name).lower().startswith("localit")


def is_country_location(location: str) -> bool:
    return location.upper() in COUNTRY_TO_CODE


def is_messengerie_sheet(df: pd.DataFrame) -> bool:
    if df.empty:
        return False
    return any(is_locality_column(column) for column in df.columns)


def is_pickup_mess_sheet(df: pd.DataFrame) -> bool:
    if df.empty or is_messengerie_sheet(df):
        return False
    activity = _cell_text(df.iloc[0].get("Activity", "")).lower()
    sheet = _cell_text(df.iloc[0].get("Source Sheet", "")).lower()
    return any(
        token in text
        for token in ("pick up mess", "pick up messengerie")
        for text in (activity, sheet)
    )


def parse_dept_dest(value: Any) -> tuple[str | None, str | None]:
    text = _cell_text(value)
    match = re.match(r"^([A-Z]{2,3})\s+(\S+)$", text)
    if not match:
        return None, None
    return to_country_code(match.group(1)), match.group(2)


def parse_destination_column(column_name: str) -> tuple[str | None, str | None]:
    match = re.match(r"^([A-Z]{2})\s*-\s*(\d+)", _cell_text(column_name))
    if not match:
        return None, None
    return to_country_code(match.group(1)), match.group(2)


def parse_rate_kind(column_name: str) -> str:
    lowered = _cell_text(column_name).lower()
    if "fixed rate" in lowered:
        return "fixed"
    if "eur/100" in lowered or "100 kg" in lowered:
        return "per100"
    return "default"


def parse_destination_rate_column(column_name: str) -> DestinationRateColumn | None:
    dest_code, dest_postal = parse_destination_column(column_name)
    if dest_code is None or dest_postal is None:
        return None
    return DestinationRateColumn(
        column_name=column_name,
        dest_code=dest_code,
        dest_postal=dest_postal,
        rate_kind=parse_rate_kind(column_name),
    )


def origin_code_from_location(location: str) -> str | None:
    if not location:
        return None
    if is_country_location(location):
        return to_country_code(location)
    return None


def combined_transport_cost_title(
    dest_codes: set[str],
    origin_code: str | None,
    rate_kinds: set[str],
) -> str:
    dest_part = " + ".join(sorted(dest_codes))
    if "per100" in rate_kinds and origin_code:
        return f"Transport cost ({dest_part} ex {origin_code})"
    return f"Transport cost ({dest_part})"


def rate_kind_for_unit(rate_unit: str) -> str:
    if rate_unit == "Flat":
        return "fixed"
    if rate_unit == "p/100 units":
        return "per100"
    return "default"


def bracket_has_rate_kind_value(
    df: pd.DataFrame,
    *,
    weight_bracket_label: str,
    source_columns: list[str],
) -> bool:
    for source_column in source_columns:
        if _has_cost(
            lookup_weight_bracket_value(
                df,
                weight_bracket_label=weight_bracket_label,
                source_column=source_column,
            )
        ):
            return True
    return False


def build_combined_weight_bracket_specs(
    bracket_labels: list[str],
    rate_kinds: set[str],
    *,
    df: pd.DataFrame | None = None,
    rate_columns_list: list[DestinationRateColumn] | None = None,
) -> list[CostColumnSpec]:
    """Build one weight-bracket ladder.

    When both fixed and per-100 rates exist, pick Flat or p/100 per bracket
    from which source columns actually have rates — not two parallel ladders
    and not a blind first/last heuristic.
    """
    valid_labels = [label for label in bracket_labels if parse_range_upper(label) is not None]
    if not valid_labels:
        return []

    has_fixed = "fixed" in rate_kinds
    has_per100 = "per100" in rate_kinds

    if has_fixed and has_per100 and df is not None and rate_columns_list is not None:
        fixed_columns = [
            column.column_name
            for column in rate_columns_list
            if column.rate_kind == "fixed"
        ]
        per100_columns = [
            column.column_name
            for column in rate_columns_list
            if column.rate_kind == "per100"
        ]
        specs: list[CostColumnSpec] = []
        for label in valid_labels:
            upper = parse_range_upper(label)
            if upper is None:
                continue
            has_fixed_value = bracket_has_rate_kind_value(
                df,
                weight_bracket_label=label,
                source_columns=fixed_columns,
            )
            has_per100_value = bracket_has_rate_kind_value(
                df,
                weight_bracket_label=label,
                source_columns=per100_columns,
            )
            if has_fixed_value:
                rate_unit = "Flat"
            elif has_per100_value:
                rate_unit = "p/100 units"
            else:
                # No rate in either source — skip empty brackets.
                continue
            specs.append(
                CostColumnSpec(
                    f"<={upper}",
                    rate_unit,
                    weight_bracket_label=label,
                )
            )
        return specs

    if has_fixed:
        return build_weight_bracket_specs(valid_labels, rate_kind="fixed")
    if has_per100:
        return build_weight_bracket_specs(valid_labels, rate_kind="per100")
    return build_weight_bracket_specs(valid_labels, rate_kind="default")


def source_column_for_row(
    rate_columns_group: list[DestinationRateColumn],
    rate_unit: str,
) -> str | None:
    rate_kind = rate_kind_for_unit(rate_unit)
    for column in rate_columns_group:
        if column.rate_kind == rate_kind:
            return column.column_name
    return None


def rate_unit_for_kind(rate_kind: str, *, is_last_bracket: bool = False) -> str:
    if rate_kind == "fixed":
        return "Flat"
    if rate_kind == "per100":
        return "p/100 units"
    if is_last_bracket:
        return "Flat"
    return "p/unit"


def is_returns_sheet(df: pd.DataFrame) -> bool:
    if df.empty:
        return False
    activity = _cell_text(df.iloc[0].get("Activity", "")).lower()
    sheet = _cell_text(df.iloc[0].get("Source Sheet", "")).lower()
    file_name = _cell_text(df.iloc[0].get("Source File", "")).lower()
    return any("return" in text for text in (activity, sheet, file_name))


def is_additional_tab(df: pd.DataFrame) -> bool:
    if df.empty or "Is Additional Tab" not in df.columns:
        return False
    value = df.iloc[0].get("Is Additional Tab")
    if pd.isna(value):
        return False
    if isinstance(value, bool):
        return value
    return str(value).strip().lower() in {"1", "true", "yes"}


def additional_transport_cost_title(df: pd.DataFrame) -> str:
    tab_name = _cell_text(df.iloc[0].get("Source Sheet", ""))
    return f"Transport cost ({tab_name})"


def pickup_mess_transport_cost_title(df: pd.DataFrame) -> str:
    location = _cell_text(df.iloc[0].get("Location", ""))
    origin_code = origin_code_from_location(location) or (
        to_country_code(location) if location else None
    )
    origin_part = origin_code or location or "?"
    return f"Transport cost (Customer Returns, ex {origin_part})"


def transport_cost_config_for_pickup_mess(df: pd.DataFrame) -> dict[str, str]:
    if is_additional_tab(df):
        return {
            "title": additional_transport_cost_title(df),
            "apply_if": DROP_OFF_COST["apply_if"],
            "rate_by": DROP_OFF_COST["rate_by"],
        }
    return {
        "title": pickup_mess_transport_cost_title(df),
        "apply_if": DROP_OFF_COST["apply_if"],
        "rate_by": DROP_OFF_COST["rate_by"],
    }


def transport_cost_config(df: pd.DataFrame, *, returns: bool) -> dict[str, str]:
    base = RETURN_COST if returns else DROP_OFF_COST
    if is_additional_tab(df):
        return {
            "title": additional_transport_cost_title(df),
            "apply_if": base["apply_if"],
            "rate_by": base["rate_by"],
        }
    return dict(base)


def is_return_cost_block(block: CostBlock) -> bool:
    return block.apply_if == RETURN_COST["apply_if"]


def rate_columns(df: pd.DataFrame) -> list[str]:
    return [
        column
        for column in df.columns
        if column not in METADATA_COLUMNS
        and column not in {"Dept dest", "Weight Bracket"}
        and not is_locality_column(column)
    ]


def parse_range_upper(label: str) -> int | None:
    numbers = [int(number) for number in re.findall(r"\d+", label)]
    if not numbers:
        return None
    return numbers[-1]


def build_messengerie_bracket_specs(columns: list[str]) -> list[CostColumnSpec]:
    specs: list[CostColumnSpec] = []
    for column in columns:
        text = _cell_text(column)
        lowered = text.lower()
        bracket_part = text.split("(", 1)[0].strip()
        numbers = [int(number) for number in re.findall(r"\d+", bracket_part)]
        upper = numbers[-1] if numbers else None
        if "fixed rate" in lowered:
            rate_unit = "Flat"
        elif "eur/100" in lowered or "euros/100" in lowered:
            rate_unit = "p/100 units"
        else:
            rate_unit = "p/unit"
        bracket_label = f"<={upper}" if upper is not None else text
        specs.append(CostColumnSpec(bracket_label, rate_unit, source_column=column))
    return specs


def build_dropoff_bracket_specs(columns: list[str]) -> list[CostColumnSpec]:
    bracket_columns: list[str] = []
    ftl_column: str | None = None

    for column in columns:
        if _cell_text(column).upper() == "FTL":
            ftl_column = column
        else:
            bracket_columns.append(column)

    specs: list[CostColumnSpec] = []
    max_upper = 0
    for column in bracket_columns:
        upper = parse_range_upper(column)
        if upper is None:
            continue
        max_upper = max(max_upper, upper)
        specs.append(CostColumnSpec(f"<={upper}", "p/unit", source_column=column))

    if ftl_column:
        specs.append(CostColumnSpec(f">{max_upper}" if max_upper else "Flat", "Flat", source_column=ftl_column))
    elif specs:
        last = specs[-1]
        specs[-1] = CostColumnSpec(last.bracket_label, "Flat", source_column=last.source_column)

    return specs


def build_weight_bracket_specs(
    bracket_labels: list[str],
    *,
    rate_kind: str = "default",
) -> list[CostColumnSpec]:
    specs: list[CostColumnSpec] = []
    valid_labels = [label for label in bracket_labels if parse_range_upper(label) is not None]
    for index, label in enumerate(valid_labels):
        upper = parse_range_upper(label)
        if upper is None:
            continue
        is_last = index == len(valid_labels) - 1
        specs.append(
            CostColumnSpec(
                f"<={upper}",
                rate_unit_for_kind(rate_kind, is_last_bracket=is_last),
                weight_bracket_label=label,
            )
        )
    return specs


def filter_return_rate_columns(columns: list[str]) -> list[str]:
    route_columns = [column for column in columns if _cell_text(column).startswith("Route ")]
    if not route_columns:
        return columns

    filtered: list[str] = []
    for column in columns:
        label = _cell_text(column)
        if label.startswith("Route ") and label != "Route 1":
            continue
        filtered.append(column)
    return filtered


def build_return_bracket_specs(columns: list[str]) -> list[CostColumnSpec]:
    columns = filter_return_rate_columns(columns)
    specs: list[CostColumnSpec] = []
    for column in columns:
        label = _cell_text(column)
        if label.upper() == "MAX":
            specs.append(CostColumnSpec("MAX", "Flat", source_column=column))
        elif label.lower().startswith("rate for"):
            specs.append(CostColumnSpec("Flat", "Flat", source_column=column))
        elif label.startswith("Route "):
            specs.append(CostColumnSpec(label, "Flat", source_column=column))
        else:
            specs.append(CostColumnSpec(label or "Flat", "Flat", source_column=column))
    return specs


def build_shipment_from_row(
    row: pd.Series,
    *,
    returns: bool,
    destination_override: tuple[str | None, str | None] | None = None,
    pickup_mess: bool = False,
) -> dict[str, Any]:
    location = _cell_text(row.get("Location", "")).upper()
    dept_country, dept_postal = parse_dept_dest(row.get("Dept dest"))

    shipment = {
        "File name": row.get("Source File"),
        "Tab": row.get("Source Sheet"),
        "Origin Country": None,
        "Origin Postal Code": None,
        "Destination Country": None,
        "Destination Postal Code": None,
        "Destination City": None,
    }

    if pickup_mess:
        hub_code = to_country_code(location) if location else None
        shipment["Origin Country"] = dept_country
        shipment["Origin Postal Code"] = dept_postal
        shipment["Destination Country"] = hub_code
        return shipment

    if destination_override:
        dest_country, dest_postal = destination_override
        shipment["Destination Country"] = dest_country
        shipment["Destination Postal Code"] = dest_postal
        origin_code = origin_code_from_location(location)
        if origin_code:
            shipment["Origin Country"] = origin_code
        return shipment

    if returns and location in HUB_CITIES:
        city, hub_country = HUB_CITIES[location]
        shipment["Destination City"] = city
        shipment["Destination Country"] = hub_country
        shipment["Origin Country"] = dept_country
        shipment["Origin Postal Code"] = dept_postal
        return shipment

    if is_country_location(location):
        shipment["Origin Country"] = to_country_code(location)
        shipment["Destination Country"] = dept_country
        shipment["Destination Postal Code"] = dept_postal
        for column in row.index:
            if is_locality_column(column):
                shipment["Destination City"] = _cell_text(row.get(column))
                break
        return shipment

    if location in HUB_CITIES:
        city, hub_country = HUB_CITIES[location]
        shipment["Destination City"] = city
        shipment["Destination Country"] = hub_country

    shipment["Destination Country"] = dept_country or shipment["Destination Country"]
    shipment["Destination Postal Code"] = dept_postal or shipment["Destination Postal Code"]
    return shipment


def cost_key(block: CostBlock, spec: CostColumnSpec) -> tuple[str, str, str, str | None]:
    return (block.title, spec.bracket_label, spec.rate_unit, spec.source_column)


def merge_cost_blocks(block_groups: list[list[CostBlock]]) -> list[CostBlock]:
    merged: dict[str, CostBlock] = {}
    for blocks in block_groups:
        for block in blocks:
            existing = merged.get(block.title)
            if existing is None:
                merged[block.title] = CostBlock(
                    title=block.title,
                    apply_if=block.apply_if,
                    rate_by=block.rate_by,
                    columns=block.columns.copy(),
                )
                continue
            seen = {
                (spec.bracket_label, spec.rate_unit, spec.source_column)
                for spec in existing.columns
            }
            for spec in block.columns:
                key = (spec.bracket_label, spec.rate_unit, spec.source_column)
                if key in seen:
                    continue
                existing.columns.append(spec)
                seen.add(key)

    drop_off_blocks = [
        block
        for block in merged.values()
        if not is_return_cost_block(block)
    ]
    return_blocks = [block for block in merged.values() if is_return_cost_block(block)]
    return drop_off_blocks + return_blocks


def merge_matrix_rows(row_groups: list[list[MatrixRow]]) -> list[MatrixRow]:
    merged: list[MatrixRow] = []
    for group in row_groups:
        merged.extend(group)
    return merged


def group_destination_rate_columns(columns: list[str]) -> dict[tuple[str, str], list[DestinationRateColumn]]:
    parsed_columns = [
        parsed
        for column in columns
        if (parsed := parse_destination_rate_column(column)) is not None
    ]
    grouped: dict[tuple[str, str], list[DestinationRateColumn]] = {}
    for parsed in parsed_columns:
        key = (parsed.dest_code, parsed.dest_postal)
        grouped.setdefault(key, []).append(parsed)

    for key, items in grouped.items():
        has_typed_rate = any(item.rate_kind in {"fixed", "per100"} for item in items)
        if has_typed_rate:
            grouped[key] = [item for item in items if item.rate_kind in {"fixed", "per100"}]

    return grouped


def lookup_weight_bracket_value(
    df: pd.DataFrame,
    *,
    weight_bracket_label: str | None,
    source_column: str | None,
) -> float:
    if not weight_bracket_label or not source_column:
        return 0.0
    for _, row in df.iterrows():
        if _cell_text(row.get("Weight Bracket")) == weight_bracket_label:
            return _rate_value(row.get(source_column))
    return 0.0


def rows_from_weight_bracket_sheet(df: pd.DataFrame) -> tuple[list[MatrixRow], list[CostBlock]]:
    location = _cell_text(df.iloc[0].get("Location", ""))
    origin_code = origin_code_from_location(location)
    bracket_labels = [_cell_text(value) for value in df["Weight Bracket"].tolist()]
    destination_groups = group_destination_rate_columns(rate_columns(df))
    matrix_rows: list[MatrixRow] = []

    all_rate_columns: list[DestinationRateColumn] = [
        rate_column
        for rate_columns_group in destination_groups.values()
        for rate_column in rate_columns_group
    ]
    dest_codes = {column.dest_code for column in all_rate_columns}
    rate_kinds = {column.rate_kind for column in all_rate_columns}
    if is_additional_tab(df):
        title = additional_transport_cost_title(df)
    else:
        title = combined_transport_cost_title(dest_codes, origin_code, rate_kinds)
    specs = build_combined_weight_bracket_specs(
        bracket_labels,
        rate_kinds,
        df=df,
        rate_columns_list=all_rate_columns,
    )
    cost_config = transport_cost_config(df, returns=False)

    block = CostBlock(
        title=title,
        apply_if=cost_config["apply_if"],
        rate_by=cost_config["rate_by"],
        columns=specs,
    )

    for (dest_code, dest_postal), rate_columns_group in destination_groups.items():
        shipment = build_shipment_from_row(
            df.iloc[0],
            returns=False,
            destination_override=(dest_code, dest_postal),
        )
        costs: dict[tuple[str, str, str, str | None], float | None] = {}
        for spec in specs:
            source_column = source_column_for_row(rate_columns_group, spec.rate_unit)
            costs[cost_key(block, spec)] = lookup_weight_bracket_value(
                df,
                weight_bracket_label=spec.weight_bracket_label,
                source_column=source_column,
            )
        matrix_rows.append(MatrixRow(shipment=shipment, costs=costs))

    return matrix_rows, [block]


def sheet_to_matrix_rows(df: pd.DataFrame) -> tuple[list[MatrixRow], list[CostBlock]]:
    if df.empty:
        return [], []

    if "Weight Bracket" in df.columns:
        return rows_from_weight_bracket_sheet(df)
    if is_pickup_mess_sheet(df):
        cost_config = transport_cost_config_for_pickup_mess(df)
        columns = rate_columns(df)
        block = CostBlock(**cost_config, columns=build_messengerie_bracket_specs(columns))
        matrix_rows: list[MatrixRow] = []
        for _, row in df.iterrows():
            shipment = build_shipment_from_row(row, returns=False, pickup_mess=True)
            costs: dict[tuple[str, str, str, str | None], float | None] = {}
            for spec in block.columns:
                if spec.source_column:
                    costs[cost_key(block, spec)] = _rate_value(row.get(spec.source_column))
            matrix_rows.append(MatrixRow(shipment=shipment, costs=costs))
        return matrix_rows, [block]
    if is_returns_sheet(df):
        cost_config = transport_cost_config(df, returns=True)
        columns = rate_columns(df)
        block = CostBlock(**cost_config, columns=build_return_bracket_specs(columns))
        matrix_rows: list[MatrixRow] = []
        for _, row in df.iterrows():
            shipment = build_shipment_from_row(row, returns=True)
            costs: dict[tuple[str, str, str, str | None], float | None] = {}
            for spec in block.columns:
                if spec.source_column:
                    costs[cost_key(block, spec)] = _rate_value(row.get(spec.source_column))
            matrix_rows.append(MatrixRow(shipment=shipment, costs=costs, is_return=True))
        return matrix_rows, [block]

    cost_config = transport_cost_config(df, returns=False)
    columns = rate_columns(df)
    if is_messengerie_sheet(df):
        bracket_specs = build_messengerie_bracket_specs(columns)
    else:
        bracket_specs = build_dropoff_bracket_specs(columns)
    block = CostBlock(**cost_config, columns=bracket_specs)
    matrix_rows: list[MatrixRow] = []
    for _, row in df.iterrows():
        shipment = build_shipment_from_row(row, returns=False)
        costs: dict[tuple[str, str, str, str | None], float | None] = {}
        for spec in block.columns:
            if spec.source_column:
                costs[cost_key(block, spec)] = _rate_value(row.get(spec.source_column))
        matrix_rows.append(MatrixRow(shipment=shipment, costs=costs))
    return matrix_rows, [block]


def default_matrix_path(source_path: Path) -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = source_path.stem.replace("cleaned_", "")
    return OUTPUT_DIR / f"matrix_{stem}_{timestamp}.xlsx"


@dataclass
class AccessorialCostRow:
    cost_name: str
    cost_name_ra: str
    price: float
    origin_countries: str
    destination_countries: str


def is_return_matrix_row(row: MatrixRow) -> bool:
    return row.is_return


def swap_origin_destination_shipment(shipment: dict[str, Any]) -> dict[str, Any]:
    swapped = dict(shipment)
    swapped["Origin Country"] = shipment.get("Destination Country")
    swapped["Origin Postal Code"] = shipment.get("Destination Postal Code")
    swapped["Destination Country"] = shipment.get("Origin Country")
    swapped["Destination Postal Code"] = shipment.get("Origin Postal Code")
    return swapped


def cost_column_has_currency(spec: CostColumnSpec) -> bool:
    return spec.bracket_label.upper() != "MAX"


def block_uses_shared_currency(block: CostBlock) -> bool:
    return block.rate_by == DROP_OFF_COST["rate_by"]


def cost_column_width(spec: CostColumnSpec, *, block: CostBlock | None = None) -> int:
    if block is not None and block_uses_shared_currency(block):
        return 1
    return 2 if cost_column_has_currency(spec) else 1


def block_column_width(block: CostBlock) -> int:
    if block_uses_shared_currency(block):
        return 1 + len(block.columns)
    return sum(cost_column_width(spec, block=block) for spec in block.columns)


def filter_cost_blocks_with_data(
    matrix_rows: list[MatrixRow],
    cost_blocks: list[CostBlock],
) -> list[CostBlock]:
    return [
        block
        for block in cost_blocks
        if any(_block_has_any_cost(row, block) for row in matrix_rows)
    ]


def is_collapsible_weight_bracket(spec: CostColumnSpec) -> bool:
    return spec.bracket_label.startswith("<=")


def spec_has_any_nonzero_cost(
    matrix_rows: list[MatrixRow],
    block: CostBlock,
    spec: CostColumnSpec,
) -> bool:
    for row in matrix_rows:
        value = row.costs.get(cost_key(block, spec))
        if _has_cost(value):
            return True
    return False


def collapse_zero_bracket_columns(
    block: CostBlock,
    matrix_rows: list[MatrixRow],
) -> CostBlock:
    """Collapse consecutive all-zero <= brackets.

    - Leading / trailing all-zero runs are dropped (no pointless 0 columns).
    - A zero run between priced brackets keeps only the last threshold.
    """
    if is_return_cost_block(block):
        return block

    collapsed: list[CostColumnSpec] = []
    zero_run: list[CostColumnSpec] = []

    def flush_zero_run(*, trailing: bool = False) -> None:
        if not zero_run:
            return
        # Drop leading zeros and trailing zeros; keep only mid-run threshold.
        if collapsed and not trailing:
            collapsed.append(zero_run[-1])
        zero_run.clear()

    for spec in block.columns:
        if not is_collapsible_weight_bracket(spec):
            flush_zero_run()
            collapsed.append(spec)
            continue

        if spec_has_any_nonzero_cost(matrix_rows, block, spec):
            flush_zero_run()
            collapsed.append(spec)
        else:
            zero_run.append(spec)

    flush_zero_run(trailing=True)
    return CostBlock(
        title=block.title,
        apply_if=block.apply_if,
        rate_by=block.rate_by,
        columns=collapsed,
    )


def _cell_is_empty(value: Any) -> bool:
    return value is None or value == ""


def remove_fully_empty_columns(worksheet) -> None:
    max_row = worksheet.max_row
    max_col = worksheet.max_column
    for col_idx in range(max_col, 0, -1):
        if all(
            _cell_is_empty(worksheet.cell(row=row_idx, column=col_idx).value)
            for row_idx in range(1, max_row + 1)
        ):
            worksheet.delete_cols(col_idx, 1)


def duplicate_dropoff_reverse_lanes(matrix_rows: list[MatrixRow]) -> list[MatrixRow]:
    duplicates: list[MatrixRow] = []
    for row in matrix_rows:
        if is_return_matrix_row(row):
            continue
        duplicates.append(
            MatrixRow(
                shipment=swap_origin_destination_shipment(row.shipment),
                costs=dict(row.costs),
            )
        )
    return matrix_rows + duplicates


def has_dropoff_matrix_rows(matrix_rows: list[MatrixRow]) -> bool:
    return any(not is_return_matrix_row(row) for row in matrix_rows)


def prompt_dropoff_reverse_lanes(matrix_rows: list[MatrixRow]) -> bool:
    if not has_dropoff_matrix_rows(matrix_rows):
        return False

    print(
        "\nCreate duplicate drop-off rows with swapped origin/destination "
        "(origin <-> destination country and postal code)? [Y]es / [n]o:"
    )
    while True:
        raw = input("> ").strip().lower()
        if raw in ("", "y", "yes"):
            return True
        if raw in ("n", "no"):
            return False
        print("Please answer Y/yes or n/no.")


def expand_matrix_rows(
    matrix_rows: list[MatrixRow],
    *,
    duplicate_dropoff: bool,
) -> list[MatrixRow]:
    if duplicate_dropoff:
        matrix_rows = duplicate_dropoff_reverse_lanes(matrix_rows)
    return duplicate_celra_lanes(matrix_rows)


def duplicate_celra_lanes(matrix_rows: list[MatrixRow]) -> list[MatrixRow]:
    duplicates: list[MatrixRow] = []
    for row in matrix_rows:
        city = _cell_text(row.shipment.get("Destination City", "")).lower()
        if city not in CELRA_CITY_ALIASES:
            continue
        duplicate_shipment = dict(row.shipment)
        duplicate_shipment["Destination City"] = BIDONS_EGARA_CITY
        duplicate_shipment["Destination Postal Code"] = BIDONS_EGARA_POSTAL
        duplicates.append(
            MatrixRow(
                shipment=duplicate_shipment,
                costs=dict(row.costs),
            )
        )
    return matrix_rows + duplicates


def collect_accessorial_costs(
    cleaned_path: Path,
    origin_countries: str,
    destination_countries: str,
) -> list[AccessorialCostRow]:
    excel_file = pd.ExcelFile(cleaned_path)
    seen: set[tuple[str, float]] = set()
    rows: list[AccessorialCostRow] = []

    for sheet_name in excel_file.sheet_names:
        df = pd.read_excel(cleaned_path, sheet_name=sheet_name)
        for column in ACCESSORIAL_COST_COLUMNS:
            if column not in df.columns:
                continue
            for value in df[column].dropna().unique():
                price = _rate_value(value)
                if price == 0.0:
                    continue
                key = (column, price)
                if key in seen:
                    continue
                seen.add(key)
                rows.append(
                    AccessorialCostRow(
                        cost_name=column,
                        cost_name_ra=ACCESSORIAL_RA_NAMES.get(column, column),
                        price=price,
                        origin_countries=origin_countries,
                        destination_countries=destination_countries,
                    )
                )
    return rows


def shipment_countries(matrix_rows: list[MatrixRow]) -> tuple[str, str]:
    origins = sorted(
        {
            _cell_text(row.shipment.get("Origin Country", ""))
            for row in matrix_rows
            if _cell_text(row.shipment.get("Origin Country", ""))
        }
    )
    destinations = sorted(
        {
            _cell_text(row.shipment.get("Destination Country", ""))
            for row in matrix_rows
            if _cell_text(row.shipment.get("Destination Country", ""))
        }
    )
    return ", ".join(origins), ", ".join(destinations)


def build_conditions_rows(matrix_rows: list[MatrixRow]) -> list[dict[str, str]]:
    destination_cities = {
        _cell_text(row.shipment.get("Destination City", ""))
        for row in matrix_rows
    }
    destination_cities_lower = {city.lower() for city in destination_cities if city}
    return [
        condition
        for condition in DESTINATION_CITY_CONDITIONS
        if condition["name"].lower() in destination_cities_lower
    ]


def _write_header_row(worksheet, headers: list[str], *, row_index: int = 1) -> None:
    for col_idx, header in enumerate(headers, start=1):
        cell = worksheet.cell(row=row_index, column=col_idx, value=header)
        cell.font = BOLD
        cell.fill = HEADER_FILL
        cell.alignment = LEFT


def write_accessorial_sheet(
    worksheet,
    accessorial_rows: list[AccessorialCostRow],
) -> None:
    headers = [
        "Cost Name",
        "Cost name in RA",
        "Price",
        "Origin Country",
        "Destination Country",
    ]
    _write_header_row(worksheet, headers)
    for row_index, row in enumerate(accessorial_rows, start=2):
        worksheet.cell(row=row_index, column=1, value=row.cost_name)
        worksheet.cell(row=row_index, column=2, value=row.cost_name_ra)
        price_cell = worksheet.cell(row=row_index, column=3, value=row.price)
        price_cell.number_format = "0.00"
        worksheet.cell(row=row_index, column=4, value=row.origin_countries)
        worksheet.cell(row=row_index, column=5, value=row.destination_countries)
    for col_idx in range(1, len(headers) + 1):
        worksheet.column_dimensions[get_column_letter(col_idx)].width = 22


def write_conditions_sheet(
    worksheet,
    condition_rows: list[dict[str, str]],
) -> None:
    headers = ["Name", "Operator", "Values", "Scope"]
    _write_header_row(worksheet, headers)
    for row_index, condition in enumerate(condition_rows, start=2):
        worksheet.cell(row=row_index, column=1, value=condition["name"])
        worksheet.cell(row=row_index, column=2, value=condition["operator"])
        worksheet.cell(row=row_index, column=3, value=condition["values"])
        worksheet.cell(row=row_index, column=4, value=condition["scope"])
    for col_idx in range(1, len(headers) + 1):
        worksheet.column_dimensions[get_column_letter(col_idx)].width = 28


def write_rates_sheet(
    worksheet,
    matrix_rows: list[MatrixRow],
    cost_blocks: list[CostBlock],
) -> None:
    shipment_count = len(SHIPMENT_HEADERS)

    def write_cost_header_row(row_index: int, values: list[str]) -> None:
        column_index = shipment_count + 1
        for block_index, block in enumerate(cost_blocks):
            block_width = block_column_width(block)
            value = values[block_index] if block_index < len(values) else ""
            cell = worksheet.cell(row=row_index, column=column_index, value=value)
            cell.font = BOLD
            cell.fill = HEADER_FILL
            cell.alignment = LEFT
            if block_width > 1:
                worksheet.merge_cells(
                    start_row=row_index,
                    start_column=column_index,
                    end_row=row_index,
                    end_column=column_index + block_width - 1,
                )
            column_index += block_width

    write_cost_header_row(COST_NAME_ROW, [block.title for block in cost_blocks])
    write_cost_header_row(APPLY_IF_ROW, [block.apply_if for block in cost_blocks])
    write_cost_header_row(RATE_BY_ROW, [block.rate_by for block in cost_blocks])

    for col_idx, header in enumerate(SHIPMENT_HEADERS, start=1):
        cell = worksheet.cell(row=COLUMN_HEADER_ROW, column=col_idx, value=header)
        cell.font = BOLD
        cell.fill = HEADER_FILL
        cell.alignment = LEFT

    column_index = shipment_count + 1
    for block in cost_blocks:
        if block_uses_shared_currency(block):
            currency_bracket_cell = worksheet.cell(row=BRACKET_ROW, column=column_index)
            currency_bracket_cell.font = BOLD
            currency_bracket_cell.fill = HEADER_FILL
            currency_cell = worksheet.cell(row=COLUMN_HEADER_ROW, column=column_index, value=CURRENCY)
            currency_cell.font = BOLD
            currency_cell.fill = HEADER_FILL
            for spec_offset, spec in enumerate(block.columns):
                spec_col = column_index + 1 + spec_offset
                bracket_cell = worksheet.cell(row=BRACKET_ROW, column=spec_col, value=spec.bracket_label)
                bracket_cell.font = BOLD
                bracket_cell.fill = HEADER_FILL
                bracket_cell.alignment = CENTER
                unit_cell = worksheet.cell(row=COLUMN_HEADER_ROW, column=spec_col, value=spec.rate_unit)
                unit_cell.font = BOLD
                unit_cell.fill = HEADER_FILL
                unit_cell.alignment = CENTER
            column_index += 1 + len(block.columns)
            continue

        for spec in block.columns:
            width = cost_column_width(spec, block=block)
            bracket_cell = worksheet.cell(row=BRACKET_ROW, column=column_index, value=spec.bracket_label)
            bracket_cell.font = BOLD
            bracket_cell.fill = HEADER_FILL
            bracket_cell.alignment = CENTER
            if width == 2:
                worksheet.merge_cells(
                    start_row=BRACKET_ROW,
                    start_column=column_index,
                    end_row=BRACKET_ROW,
                    end_column=column_index + 1,
                )
                currency_cell = worksheet.cell(row=COLUMN_HEADER_ROW, column=column_index, value=CURRENCY)
                currency_cell.font = BOLD
                currency_cell.fill = HEADER_FILL
                unit_cell = worksheet.cell(row=COLUMN_HEADER_ROW, column=column_index + 1, value=spec.rate_unit)
            else:
                unit_cell = worksheet.cell(row=COLUMN_HEADER_ROW, column=column_index, value=spec.rate_unit)
            unit_cell.font = BOLD
            unit_cell.fill = HEADER_FILL
            unit_cell.alignment = CENTER
            column_index += width

    for row_offset, matrix_row in enumerate(matrix_rows):
        excel_row = DATA_START_ROW + row_offset
        for col_idx, header in enumerate(SHIPMENT_HEADERS, start=1):
            worksheet.cell(row=excel_row, column=col_idx, value=matrix_row.shipment.get(header))

        column_index = shipment_count + 1
        for block in cost_blocks:
            block_has_costs = _block_has_any_cost(matrix_row, block)
            if block_uses_shared_currency(block):
                if block_has_costs:
                    worksheet.cell(row=excel_row, column=column_index, value=CURRENCY)
                for spec_offset, spec in enumerate(block.columns):
                    spec_col = column_index + 1 + spec_offset
                    value = matrix_row.costs.get(cost_key(block, spec))
                    if _has_cost(value):
                        value_cell = worksheet.cell(row=excel_row, column=spec_col, value=value)
                        value_cell.number_format = "0.00"
                    elif block_has_costs:
                        value_cell = worksheet.cell(row=excel_row, column=spec_col, value=0)
                        value_cell.number_format = "0.00"
                column_index += 1 + len(block.columns)
                continue

            for spec in block.columns:
                value = matrix_row.costs.get(cost_key(block, spec))
                width = cost_column_width(spec, block=block)
                if _has_cost(value):
                    if width == 2:
                        worksheet.cell(row=excel_row, column=column_index, value=CURRENCY)
                        value_cell = worksheet.cell(row=excel_row, column=column_index + 1, value=value)
                    else:
                        value_cell = worksheet.cell(row=excel_row, column=column_index, value=value)
                    value_cell.number_format = "0.00"
                elif block_has_costs:
                    if width == 2:
                        worksheet.cell(row=excel_row, column=column_index, value=CURRENCY)
                        value_cell = worksheet.cell(row=excel_row, column=column_index + 1, value=0)
                    else:
                        value_cell = worksheet.cell(row=excel_row, column=column_index, value=0)
                    value_cell.number_format = "0.00"
                column_index += width

    remove_fully_empty_columns(worksheet)

    total_columns = worksheet.max_column
    for col_idx in range(1, total_columns + 1):
        worksheet.column_dimensions[get_column_letter(col_idx)].width = 18


def write_matrix_workbook(
    matrix_rows: list[MatrixRow],
    cost_blocks: list[CostBlock],
    output_path: Path,
    *,
    accessorial_rows: list[AccessorialCostRow] | None = None,
    condition_rows: list[dict[str, str]] | None = None,
) -> Path:
    workbook = Workbook()
    rates_worksheet = workbook.active
    rates_worksheet.title = "Rates"
    active_cost_blocks = [
        collapse_zero_bracket_columns(block, matrix_rows)
        for block in filter_cost_blocks_with_data(matrix_rows, cost_blocks)
    ]
    write_rates_sheet(rates_worksheet, matrix_rows, active_cost_blocks)

    accessorial_worksheet = workbook.create_sheet("Accessorial costs")
    write_accessorial_sheet(accessorial_worksheet, accessorial_rows or [])

    conditions_worksheet = workbook.create_sheet("Conditions")
    write_conditions_sheet(conditions_worksheet, condition_rows or [])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def build_matrix_from_workbook(
    cleaned_path: Path,
    output_path: Path | None = None,
    *,
    duplicate_dropoff: bool | None = None,
) -> Path:
    excel_file = pd.ExcelFile(cleaned_path)
    row_groups: list[list[MatrixRow]] = []
    block_groups: list[list[CostBlock]] = []

    for sheet_name in excel_file.sheet_names:
        df = pd.read_excel(cleaned_path, sheet_name=sheet_name)
        rows, blocks = sheet_to_matrix_rows(df)
        row_groups.append(rows)
        block_groups.append(blocks)
        print(f"  Built {len(rows)} matrix row(s) from tab '{sheet_name}'")

    merged_rows = merge_matrix_rows(row_groups)
    if duplicate_dropoff is None:
        duplicate_dropoff = prompt_dropoff_reverse_lanes(merged_rows)
    matrix_rows = expand_matrix_rows(merged_rows, duplicate_dropoff=duplicate_dropoff)
    if not matrix_rows:
        raise ValueError(f"No matrix rows produced from '{cleaned_path.name}'.")

    cost_blocks = merge_cost_blocks(block_groups)
    origin_countries, destination_countries = shipment_countries(matrix_rows)
    accessorial_rows = collect_accessorial_costs(
        cleaned_path,
        origin_countries,
        destination_countries,
    )
    condition_rows = build_conditions_rows(matrix_rows)
    target_path = output_path or default_matrix_path(cleaned_path)
    write_matrix_workbook(
        matrix_rows,
        cost_blocks,
        target_path,
        accessorial_rows=accessorial_rows,
        condition_rows=condition_rows,
    )
    return target_path


def run_matrix_build(cleaned_path: Path | None = None) -> Path:
    ensure_workspace_dirs()
    source_path = cleaned_path or prompt_cleaned_workbook()
    print(f"\n--- Building matrix from: {source_path.name} ---")
    output_path = build_matrix_from_workbook(source_path)
    rates_ws = load_workbook(output_path)["Rates"]
    matrix_row_count = rates_ws.max_row - DATA_START_ROW + 1
    print(f"\nSaved matrix workbook: {output_path}")
    print(f"  Matrix rows: {matrix_row_count}")
    return output_path


def matrix_rows_from_workbook(
    cleaned_path: Path,
    *,
    duplicate_dropoff: bool = True,
) -> list[MatrixRow]:
    excel_file = pd.ExcelFile(cleaned_path)
    row_groups = [
        sheet_to_matrix_rows(pd.read_excel(cleaned_path, sheet_name=sheet_name))[0]
        for sheet_name in excel_file.sheet_names
    ]
    return expand_matrix_rows(
        merge_matrix_rows(row_groups),
        duplicate_dropoff=duplicate_dropoff,
    )


def main() -> None:
    run_matrix_build()


if __name__ == "__main__":
    main()
