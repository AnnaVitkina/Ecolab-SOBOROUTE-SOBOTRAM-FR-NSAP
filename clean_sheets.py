#!/usr/bin/env python3
"""Clean extracted SOBOROUTE / SOBOTRAM rate sheets."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd

KNOWN_LOCATIONS = (
    "GERMANY",
    "SPAIN",
    "CELRA",
    "BIEBESHEIM",
    "SWITZERLAND",
    "BELGIUM",
    "FRANCE",
)
LOCATION_PRIORITY = (
    "CELRA",
    "BIEBESHEIM",
    "GERMANY",
    "SPAIN",
    "BELGIUM",
    "FRANCE",
    "SWITZERLAND",
)
LOCATION_PATTERN = re.compile(
    r"\b(" + "|".join(KNOWN_LOCATIONS) + r")\b",
    re.IGNORECASE,
)
POSTAL_ZONE_PATTERN = re.compile(r"^[A-Z]{2,3}\s+\d{2}\b")
WEIGHT_BRACKET_PATTERN = re.compile(r"^\d+\s+to\s+\d+", re.IGNORECASE)
MESSENGERIE_BRACKET_PATTERN = re.compile(r"^\d+\s*-\s*\d+", re.IGNORECASE)
ADDITIONAL_COST_LABELS = (
    ("transfer service tax", "Transfer Service Tax"),
    ("extracharge high mountain", "Extracharge High Mountain"),
    ("extracharge", "Extracharge High Mountain"),
)


@dataclass
class SheetMetadata:
    location: str | None = None
    validity_date: str | None = None
    activity: str | None = None
    fuel_surcharge_note: str | None = None
    additional_costs: dict[str, float] = field(default_factory=dict)
    layout: str = "unknown"
    source_file: str | None = None
    source_sheet: str | None = None
    is_additional_tab: bool = False


def read_raw_sheet(file_path: Path, sheet_name: str) -> pd.DataFrame:
    return pd.read_excel(file_path, sheet_name=sheet_name, header=None, engine="openpyxl")


def _cell_text(value: Any) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def _is_numeric(value: Any) -> bool:
    if pd.isna(value):
        return False
    if isinstance(value, (int, float)):
        return True
    text = str(value).strip().replace(",", ".")
    try:
        float(text)
        return True
    except ValueError:
        return False


def _to_float(value: Any) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    return float(str(value).strip().replace(",", "."))


def _format_date(value: Any) -> str | None:
    if pd.isna(value):
        return None
    if isinstance(value, datetime):
        if value.year < 2000:
            return None
        return value.date().isoformat()

    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return None

    text = _cell_text(value)
    if not text or not re.search(r"\d{4}", text):
        return None

    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed) or parsed.year < 2000:
        return None
    return parsed.date().isoformat()


def infer_location_from_names(file_stem: str, sheet_name: str) -> str | None:
    combined = f"{file_stem} {sheet_name}"
    matches = {match.group(1).upper() for match in LOCATION_PATTERN.finditer(combined)}
    for location in LOCATION_PRIORITY:
        if location in matches:
            return location
    return next(iter(matches), None)


def extract_location(raw: pd.DataFrame, file_stem: str, sheet_name: str) -> str | None:
    header_end_row = find_header_end_row(raw)
    scan_limit = header_end_row if header_end_row is not None else min(20, len(raw))

    for row_index in range(scan_limit):
        text = _cell_text(raw.iloc[row_index, 0]).upper()
        if text in LOCATION_PRIORITY:
            return text

    sheet_upper = sheet_name.upper()
    for location in LOCATION_PRIORITY:
        if sheet_upper.startswith(location):
            return location

    from_names = infer_location_from_names(file_stem, sheet_name)
    if from_names in {"CELRA", "BIEBESHEIM", "GERMANY", "SPAIN"}:
        return from_names

    found_in_cells: list[str] = []
    for row_index in range(scan_limit):
        for col_index in range(raw.shape[1]):
            text = _cell_text(raw.iloc[row_index, col_index])
            if not text:
                continue
            for match in LOCATION_PATTERN.finditer(text):
                found_in_cells.append(match.group(1).upper())

    for location in LOCATION_PRIORITY:
        if location in found_in_cells:
            return location

    return from_names


def find_dept_dest_row(raw: pd.DataFrame) -> int | None:
    for row_index in range(len(raw)):
        text = _cell_text(raw.iloc[row_index, 0]).lower()
        if text == "dept dest" or text.startswith("dept dest"):
            return row_index
    return None


def find_dept_locality_row(raw: pd.DataFrame) -> int | None:
    for row_index in range(len(raw)):
        col0 = _cell_text(raw.iloc[row_index, 0]).lower()
        col1 = _cell_text(raw.iloc[row_index, 1]).lower() if raw.shape[1] > 1 else ""
        if col0 == "dept" and "localit" in col1:
            return row_index
    return None


def has_messengerie_bracket_row(raw: pd.DataFrame, row_index: int) -> bool:
    if row_index < 0:
        return False
    for col_index in range(2, raw.shape[1]):
        text = _cell_text(raw.iloc[row_index, col_index])
        if MESSENGERIE_BRACKET_PATTERN.match(text):
            return True
    return False


def find_pickup_mess_header_rows(raw: pd.DataFrame) -> tuple[int, int] | None:
    for row_index in range(len(raw) - 1):
        bracket_count = sum(
            1
            for col_index in range(1, raw.shape[1])
            if is_weight_bracket_row(raw.iloc[row_index, col_index])
        )
        if bracket_count < 2:
            continue
        rate_text = _cell_text(raw.iloc[row_index + 1, 1]).lower()
        if "fixed rate" in rate_text:
            return row_index, row_index + 1
    return None


def find_post_code_row(raw: pd.DataFrame) -> int | None:
    for row_index in range(len(raw)):
        text = re.sub(r"\s+", "", _cell_text(raw.iloc[row_index, 0]).lower())
        if text == "postcode":
            return row_index
    return None


def find_rate_breaks_row(raw: pd.DataFrame) -> int | None:
    for row_index in range(len(raw)):
        text = _cell_text(raw.iloc[row_index, 0]).lower()
        if "rate breaks" in text:
            return row_index
    return None


def find_header_end_row(raw: pd.DataFrame) -> int | None:
    dept_dest_row = find_dept_dest_row(raw)
    if dept_dest_row is not None:
        return dept_dest_row + 1

    rate_breaks_row = find_rate_breaks_row(raw)
    if rate_breaks_row is not None:
        return rate_breaks_row + 1

    return None


def is_weight_bracket_row(value: Any) -> bool:
    return bool(WEIGHT_BRACKET_PATTERN.match(_cell_text(value)))


def is_postal_zone_row(raw: pd.DataFrame, row_index: int) -> bool:
    text = _cell_text(raw.iloc[row_index, 0])
    return bool(POSTAL_ZONE_PATTERN.match(text))


def is_dept_code_row(value: Any) -> bool:
    text = _cell_text(value)
    return bool(text) and text.isdigit()


def find_data_start_row(raw: pd.DataFrame, layout: str, anchor_row: int) -> int:
    if layout == "postcode_weight_breaks":
        for row_index in range(anchor_row + 1, len(raw)):
            if is_weight_bracket_row(raw.iloc[row_index, 0]):
                return row_index
        return anchor_row + 1

    if layout == "messengerie_weight":
        for row_index in range(anchor_row + 1, len(raw)):
            if is_dept_code_row(raw.iloc[row_index, 0]):
                return row_index
        return anchor_row + 1

    if layout == "pickup_mess_weight":
        for row_index in range(anchor_row + 1, len(raw)):
            if is_dept_code_row(raw.iloc[row_index, 0]):
                return row_index
        return anchor_row + 1

    for row_index in range(anchor_row + 1, len(raw)):
        if is_postal_zone_row(raw, row_index):
            return row_index
    return anchor_row + 1


def detect_layout(raw: pd.DataFrame) -> tuple[str, int | None]:
    dept_dest_row = find_dept_dest_row(raw)
    if dept_dest_row is not None:
        bracket_row = dept_dest_row - 1
        bracket_text = " ".join(_cell_text(value) for value in raw.iloc[bracket_row]).lower()
        if "route" in bracket_text or "rate for" in bracket_text:
            return "returns_route", dept_dest_row
        if any(_cell_text(value) for value in raw.iloc[bracket_row][1:]):
            return "drop_off_weight", dept_dest_row
        return "unknown", dept_dest_row

    dept_locality_row = find_dept_locality_row(raw)
    if dept_locality_row is not None and has_messengerie_bracket_row(
        raw, dept_locality_row - 1
    ):
        return "messengerie_weight", dept_locality_row

    pickup_mess_rows = find_pickup_mess_header_rows(raw)
    if pickup_mess_rows is not None:
        return "pickup_mess_weight", pickup_mess_rows[1]

    rate_breaks_row = find_rate_breaks_row(raw)
    if rate_breaks_row is not None and find_post_code_row(raw) is not None:
        return "postcode_weight_breaks", rate_breaks_row

    return "unknown", None


def extract_additional_costs(raw: pd.DataFrame, header_end_row: int) -> dict[str, float]:
    costs: dict[str, float] = {}
    seen_labels: set[str] = set()

    for row_index in range(header_end_row):
        for col_index in range(raw.shape[1]):
            text = _cell_text(raw.iloc[row_index, col_index])
            if not text:
                continue

            lowered = re.sub(r"\s+", " ", text.lower())
            if "without" in lowered:
                continue

            for keyword, label in ADDITIONAL_COST_LABELS:
                if keyword not in lowered or label in seen_labels:
                    continue

                value = _find_cost_amount(raw, row_index, col_index)
                if value is not None:
                    costs[label] = value
                    seen_labels.add(label)

    return costs


def _find_cost_amount(raw: pd.DataFrame, row_index: int, col_index: int) -> float | None:
    same_row_candidates = [
        raw.iloc[row_index, candidate_col]
        for candidate_col in range(col_index + 1, raw.shape[1])
    ]
    for value in same_row_candidates:
        if _is_numeric(value):
            return _to_float(value)

    if row_index + 1 < len(raw):
        below_candidates = [
            raw.iloc[row_index + 1, candidate_col]
            for candidate_col in range(max(0, col_index - 1), min(raw.shape[1], col_index + 4))
        ]
        for value in below_candidates:
            if _is_numeric(value):
                return _to_float(value)

    return None


def extract_header_notes(raw: pd.DataFrame, header_end_row: int) -> tuple[str | None, str | None]:
    activity: str | None = None
    fuel_note: str | None = None

    for row_index in range(header_end_row):
        row_text = " ".join(_cell_text(value) for value in raw.iloc[row_index])
        lowered = row_text.lower()

        if activity is None and (
            "drop off" in lowered or "returns" in lowered or "messengerie" in lowered
        ):
            for value in raw.iloc[row_index]:
                text = _cell_text(value)
                if text and any(
                    token in text.lower()
                    for token in ("drop off", "returns", "messengerie", "activity")
                ):
                    if text.lower() not in {"activity", "activities"}:
                        activity = text
                        break

        if activity is None and _cell_text(raw.iloc[row_index, 0]).lower() == "activity":
            activity = _cell_text(raw.iloc[row_index, 1]) or activity

        if fuel_note is None and (
            "fuel surcharge" in lowered or "overcharge" in lowered
        ):
            for value in raw.iloc[row_index]:
                text = _cell_text(value)
                if text and (
                    "fuel surcharge" in text.lower() or "overcharge" in text.lower()
                ):
                    fuel_note = text
                    break

    return activity, fuel_note


def extract_validity_date(
    raw: pd.DataFrame,
    layout: str,
    anchor_row: int,
) -> str | None:
    if layout == "drop_off_weight":
        bracket_row = anchor_row - 1
        if bracket_row >= 0:
            bracket_date = _format_date(raw.iloc[bracket_row, 0])
            if bracket_date:
                return bracket_date

    scan_limit = anchor_row + 1 if anchor_row >= 0 else len(raw)
    for row_index in range(scan_limit):
        for col_index in range(raw.shape[1]):
            formatted = _format_date(raw.iloc[row_index, col_index])
            if formatted:
                return formatted

    return None


def build_dropoff_headers(raw: pd.DataFrame, bracket_row: int, dept_dest_row: int) -> list[str]:
    headers = ["Dept dest"]
    bracket = raw.iloc[bracket_row]

    for col_index in range(1, raw.shape[1]):
        name = _cell_text(bracket.iloc[col_index])
        if name:
            headers.append(name)

    if len(headers) == 1:
        headers.extend(
            f"Column {col_index}"
            for col_index in range(1, raw.shape[1])
        )

    return headers[: raw.shape[1]]


def build_messengerie_headers(raw: pd.DataFrame, dept_row: int) -> list[str]:
    bracket_row = dept_row - 1
    locality_header = _cell_text(raw.iloc[dept_row, 1]) or "Localite"
    headers = ["Dept dest", locality_header]

    for col_index in range(2, raw.shape[1]):
        bracket = _cell_text(raw.iloc[bracket_row, col_index])
        rate_type = _cell_text(raw.iloc[dept_row, col_index])
        if bracket and rate_type:
            headers.append(f"{bracket} ({rate_type})")
        elif bracket:
            headers.append(bracket)
        else:
            headers.append(f"Column {col_index}")

    return headers


def build_pickup_mess_headers(
    raw: pd.DataFrame,
    bracket_row: int,
    rate_type_row: int,
) -> list[str]:
    headers = ["Dept dest"]
    for col_index in range(1, raw.shape[1]):
        bracket = _cell_text(raw.iloc[bracket_row, col_index])
        rate_type = _cell_text(raw.iloc[rate_type_row, col_index])
        if bracket and rate_type:
            headers.append(f"{bracket} ({rate_type})")
        elif bracket:
            headers.append(bracket)
        else:
            headers.append(f"Column {col_index}")
    return headers


def format_messengerie_dept_dest(value: Any) -> str:
    text = _cell_text(value)
    if not text:
        return text
    if re.match(r"^[A-Z]{2,3}\s+\S+$", text):
        return text
    if text.isdigit():
        return f"FRA {text.zfill(2)}"
    return text


def normalize_messengerie_departments(df: pd.DataFrame) -> pd.DataFrame:
    result = df.copy()
    if "Dept dest" not in result.columns:
        return result
    result["Dept dest"] = result["Dept dest"].map(format_messengerie_dept_dest)
    return result


def build_returns_headers(raw: pd.DataFrame, route_row: int) -> list[str]:
    headers = ["Dept dest"]
    row = raw.iloc[route_row]
    col_index = 1

    while col_index < len(row):
        value = row.iloc[col_index]
        text = _cell_text(value)

        if text.upper() == "MAX":
            headers.append("MAX")
            break

        if text.lower().startswith("rate for"):
            headers.append(text)
            col_index += 1
            continue

        if _is_numeric(value):
            headers.append(f"Route {int(float(value))}")
            col_index += 2
            continue

        if text:
            headers.append(text)
            col_index += 1
            continue

        col_index += 1

    return headers


def returns_rate_column_indices(column_count: int) -> list[int]:
    indices = [0]
    col_index = 1
    while col_index < column_count - 1:
        indices.append(col_index)
        col_index += 2
    if column_count - 1 > 0 and column_count - 1 not in indices:
        indices.append(column_count - 1)
    return indices


def build_postcode_weight_headers(
    raw: pd.DataFrame,
    post_code_row: int,
    rate_breaks_row: int,
) -> tuple[list[str], list[int]]:
    headers = ["Weight Bracket"]
    column_indices = [0]
    post_codes = raw.iloc[post_code_row]
    rate_bases = raw.iloc[rate_breaks_row]
    current_destination = ""

    for col_index in range(1, raw.shape[1]):
        destination = _cell_text(post_codes.iloc[col_index])
        rate_base = re.sub(r"\s+", " ", _cell_text(rate_bases.iloc[col_index]))
        if destination:
            current_destination = destination
        if not current_destination and not rate_base:
            continue

        if current_destination and rate_base:
            headers.append(f"{current_destination} ({rate_base})")
        elif current_destination:
            headers.append(current_destination)
        else:
            headers.append(rate_base)
        column_indices.append(col_index)

    return headers, column_indices


def build_clean_dataframe(
    raw: pd.DataFrame,
    headers: list[str],
    column_indices: list[int],
    data_start_row: int,
    *,
    first_column_filter: str = "postal",
) -> pd.DataFrame:
    selected = raw.iloc[data_start_row :, column_indices].copy()
    selected.columns = headers[: len(column_indices)]
    selected = selected.dropna(how="all").reset_index(drop=True)

    first_col = selected.columns[0]
    if first_column_filter == "weight_bracket":
        selected = selected[
            selected[first_col].map(lambda value: is_weight_bracket_row(value))
        ]
    elif first_column_filter == "dept_code":
        selected = selected[
            selected[first_col].map(lambda value: is_dept_code_row(value))
        ]
    else:
        selected = selected[
            selected[first_col].map(lambda value: bool(_cell_text(value)))
        ]
    return selected.reset_index(drop=True)


def attach_metadata(df: pd.DataFrame, metadata: SheetMetadata) -> pd.DataFrame:
    result = df.copy()
    result.insert(0, "Source Sheet", metadata.source_sheet)
    result.insert(0, "Source File", metadata.source_file)
    result.insert(0, "Location", metadata.location)
    result.insert(0, "Validity Date", metadata.validity_date)
    result.insert(0, "Activity", metadata.activity)
    result.insert(0, "Fuel Surcharge Note", metadata.fuel_surcharge_note)
    result["Is Additional Tab"] = metadata.is_additional_tab

    for label, value in metadata.additional_costs.items():
        result[label] = value

    return result


def clean_raw_sheet(
    raw: pd.DataFrame,
    *,
    source_file: str | None = None,
    source_sheet: str | None = None,
    is_additional_tab: bool = False,
) -> pd.DataFrame:
    file_stem = Path(source_file).stem if source_file else ""
    layout, anchor_row = detect_layout(raw)
    if layout == "unknown" or anchor_row is None:
        raise ValueError(
            f"Unsupported or unrecognized sheet layout in '{source_sheet}'."
        )

    header_end_row = anchor_row + 1
    data_start_row = find_data_start_row(raw, layout, anchor_row)

    activity, fuel_note = extract_header_notes(raw, header_end_row)
    validity_date = extract_validity_date(raw, layout, anchor_row)

    metadata = SheetMetadata(
        location=extract_location(raw, file_stem, source_sheet or ""),
        validity_date=validity_date,
        activity=activity,
        fuel_surcharge_note=fuel_note,
        additional_costs=extract_additional_costs(raw, header_end_row),
        layout=layout,
        source_file=source_file,
        source_sheet=source_sheet,
        is_additional_tab=is_additional_tab,
    )

    first_column_filter = "postal"

    if layout == "returns_route":
        bracket_row = anchor_row - 1
        headers = build_returns_headers(raw, bracket_row)
        column_indices = returns_rate_column_indices(raw.shape[1])
        headers = headers[: len(column_indices)]
    elif layout == "drop_off_weight":
        bracket_row = anchor_row - 1
        headers = build_dropoff_headers(raw, bracket_row, anchor_row)
        column_indices = list(range(min(len(headers), raw.shape[1])))
        headers = headers[: len(column_indices)]
    elif layout == "postcode_weight_breaks":
        post_code_row = find_post_code_row(raw)
        if post_code_row is None:
            raise ValueError(f"Could not find post code row in sheet '{source_sheet}'.")
        headers, column_indices = build_postcode_weight_headers(
            raw,
            post_code_row,
            anchor_row,
        )
        first_column_filter = "weight_bracket"
    elif layout == "messengerie_weight":
        headers = build_messengerie_headers(raw, anchor_row)
        column_indices = list(range(min(len(headers), raw.shape[1])))
        headers = headers[: len(column_indices)]
        first_column_filter = "dept_code"
    elif layout == "pickup_mess_weight":
        bracket_row = anchor_row - 1
        headers = build_pickup_mess_headers(raw, bracket_row, anchor_row)
        column_indices = list(range(min(len(headers), raw.shape[1])))
        headers = headers[: len(column_indices)]
        first_column_filter = "dept_code"
    else:
        raise ValueError(f"Unsupported sheet layout in '{source_sheet}'.")

    cleaned = build_clean_dataframe(
        raw,
        headers,
        column_indices,
        data_start_row,
        first_column_filter=first_column_filter,
    )
    if layout == "messengerie_weight":
        cleaned = normalize_messengerie_departments(cleaned)
    if layout == "pickup_mess_weight":
        cleaned = normalize_messengerie_departments(cleaned)
    return attach_metadata(cleaned, metadata)


def clean_sheet_from_file(file_path: Path, sheet_name: str) -> pd.DataFrame:
    raw = read_raw_sheet(file_path, sheet_name)
    return clean_raw_sheet(
        raw,
        source_file=file_path.name,
        source_sheet=sheet_name,
    )


def clean_extracted_workbook(sheets: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    cleaned: dict[str, pd.DataFrame] = {}
    for tab_name, df in sheets.items():
        cleaned[tab_name] = clean_raw_sheet(df, source_sheet=tab_name)
    return cleaned
