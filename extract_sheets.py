#!/usr/bin/env python3
"""Select input workbooks, extract drop-off / returns tabs, save combined XLSX."""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

import pandas as pd

from clean_sheets import clean_raw_sheet
from project_paths import INPUT_DIR, PROCESSING_DIR, ensure_workspace_dirs

TAB_KEYWORDS = ("drop off", "returns")


@dataclass(frozen=True)
class SheetSelection:
    file_path: Path
    sheet_name: str
    is_additional: bool = False


def list_input_files() -> list[Path]:
    if not INPUT_DIR.exists():
        INPUT_DIR.mkdir(parents=True, exist_ok=True)

    files = sorted(INPUT_DIR.glob("*.xlsx")) + sorted(INPUT_DIR.glob("*.xls"))
    return [path for path in files if not path.name.startswith("~$")]


def list_workbook_sheets(file_path: Path) -> list[str]:
    return pd.ExcelFile(file_path).sheet_names


def sheet_matches_keywords(sheet_name: str) -> bool:
    normalized = re.sub(r"\s+", " ", sheet_name.lower())
    return any(keyword in normalized for keyword in TAB_KEYWORDS)


def auto_select_sheets(sheet_names: list[str]) -> list[str]:
    return [name for name in sheet_names if sheet_matches_keywords(name)]


def prompt_multi_choice(prompt: str, options: list[str]) -> list[str]:
    print(f"\n{prompt}")
    for index, option in enumerate(options, start=1):
        print(f"  {index}. {option}")
    print("  all. Select all files")
    print("\nEnter one or more numbers separated by commas (e.g. 1,3), or 'all':")

    while True:
        raw = input("> ").strip().lower()
        if raw == "all":
            return options.copy()

        if not raw:
            print("Please enter at least one selection.")
            continue

        selected: list[str] = []
        valid = True
        for part in raw.split(","):
            part = part.strip()
            if not part.isdigit():
                valid = False
                break
            index = int(part) - 1
            if not 0 <= index < len(options):
                valid = False
                break
            option = options[index]
            if option not in selected:
                selected.append(option)

        if valid and selected:
            return selected

        print("Invalid selection. Try again.")


def prompt_additional_sheet_selection(
    sheet_names: list[str],
    already_selected: list[str],
) -> list[str]:
    print("\nAdd tabs to the pre-selection.")
    print("Enter tab numbers separated by commas, or press Enter to keep pre-selected only:")
    raw = input("> ").strip()
    if not raw:
        return []

    added: list[str] = []
    valid = True
    for part in raw.split(","):
        part = part.strip()
        if not part.isdigit():
            valid = False
            break
        index = int(part) - 1
        if not 0 <= index < len(sheet_names):
            valid = False
            break
        name = sheet_names[index]
        if name not in already_selected and name not in added:
            added.append(name)

    if valid:
        return added

    print("Invalid selection. Try again.")
    return prompt_additional_sheet_selection(sheet_names, already_selected)


def mark_additional_selections(
    chosen: list[str],
    suggested: list[str],
) -> list[tuple[str, bool]]:
    if not suggested:
        return [(name, False) for name in chosen]
    suggested_set = set(suggested)
    return [(name, name not in suggested_set) for name in chosen]


def prompt_sheet_selection(file_path: Path, sheet_names: list[str]) -> list[tuple[str, bool]]:
    suggested = auto_select_sheets(sheet_names)

    print(f"\n--- Tabs in: {file_path.name} ---")
    for index, name in enumerate(sheet_names, start=1):
        markers: list[str] = []
        if name in suggested:
            markers.append("auto-selected")
        keyword_hits = [kw for kw in TAB_KEYWORDS if kw in re.sub(r"\s+", " ", name.lower())]
        if keyword_hits:
            markers.append(f"matches: {', '.join(keyword_hits)}")
        marker_text = f"  <-- {', '.join(markers)}" if markers else ""
        print(f"  {index}. {name}{marker_text}")

    if suggested:
        print("\nPre-selected tabs:")
        for name in suggested:
            print(f"  - {name}")
        print("\nUse pre-selected tabs? [Y]es / [n]o (choose manually) / [a]dd more:")
    else:
        print("\nNo tabs matched 'drop off' or 'returns'.")
        print("Enter tab numbers (e.g. 1,2), type 'all' for every tab, or press Enter to skip:")
        suggested = []

    while True:
        raw = input("> ").strip().lower()

        if suggested and raw in ("", "y", "yes"):
            return mark_additional_selections(suggested, suggested)

        if suggested and raw in ("a", "add"):
            added = prompt_additional_sheet_selection(sheet_names, suggested)
            return mark_additional_selections(suggested + added, suggested)

        if suggested and raw in ("n", "no"):
            return mark_additional_selections(
                prompt_manual_sheet_selection(sheet_names),
                suggested,
            )

        if not suggested and raw == "":
            return []

        if not suggested and raw == "all":
            return mark_additional_selections(sheet_names.copy(), suggested)

        if not suggested and _looks_like_tab_selection(raw, len(sheet_names)):
            return mark_additional_selections(
                prompt_manual_sheet_selection(sheet_names, initial_raw=raw),
                suggested,
            )

        if not suggested:
            print("Enter tab numbers (e.g. 1,2), type 'all', or press Enter to skip.")
            continue

        print("Please answer Y/yes, n/no, or a/add.")


def _looks_like_tab_selection(raw: str, option_count: int) -> bool:
    parts = [part.strip() for part in raw.split(",") if part.strip()]
    if not parts:
        return False
    for part in parts:
        if not part.isdigit():
            return False
        index = int(part) - 1
        if not 0 <= index < option_count:
            return False
    return True


def prompt_manual_sheet_selection(
    sheet_names: list[str],
    *,
    initial_raw: str | None = None,
) -> list[str]:
    print("\nManual tab selection.")
    print("Enter tab numbers separated by commas (e.g. 1,2), or press Enter to skip:")

    raw = initial_raw if initial_raw is not None else input("> ").strip()
    if not raw:
        return []

    selected: list[str] = []
    valid = True
    for part in raw.split(","):
        part = part.strip()
        if not part.isdigit():
            valid = False
            break
        index = int(part) - 1
        if not 0 <= index < len(sheet_names):
            valid = False
            break
        name = sheet_names[index]
        if name not in selected:
            selected.append(name)

    if valid:
        return selected

    print("Invalid selection. Try again.")
    return prompt_manual_sheet_selection(sheet_names)


def sanitize_sheet_name(name: str) -> str:
    return re.sub(r'[\\/*?:\[\]]', "_", name).strip() or "Sheet"


def unique_output_sheet_name(file_stem: str, sheet_name: str, used_names: set[str]) -> str:
    sheet_part = sanitize_sheet_name(sheet_name)[:24]
    file_part = sanitize_sheet_name(file_stem)[:6]
    base = f"{sheet_part}_{file_part}"[:31]
    if base not in used_names:
        used_names.add(base)
        return base

    for index in range(2, 100):
        suffix = f"_{index}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        if candidate not in used_names:
            used_names.add(candidate)
            return candidate

    raise ValueError(f"Could not create a unique sheet name for '{sheet_name}'.")


def read_sheet_to_df(file_path: Path, sheet_name: str) -> pd.DataFrame:
    return pd.read_excel(
        file_path,
        sheet_name=sheet_name,
        header=None,
        engine="openpyxl",
    )


def save_combined_workbook(sheets: dict[str, pd.DataFrame], output_path: Path) -> Path:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
    return output_path


def collect_sheet_selections(file_paths: list[Path]) -> list[SheetSelection]:
    selections: list[SheetSelection] = []

    for file_path in file_paths:
        sheet_names = list_workbook_sheets(file_path)
        chosen = prompt_sheet_selection(file_path, sheet_names)
        for sheet_name, is_additional in chosen:
            selections.append(
                SheetSelection(
                    file_path=file_path,
                    sheet_name=sheet_name,
                    is_additional=is_additional,
                )
            )

    return selections


def extract_selected_sheets(selections: list[SheetSelection]) -> dict[str, pd.DataFrame]:
    used_names: set[str] = set()
    result: dict[str, pd.DataFrame] = {}

    for selection in selections:
        raw_df = read_sheet_to_df(selection.file_path, selection.sheet_name)
        df = clean_raw_sheet(
            raw_df,
            source_file=selection.file_path.name,
            source_sheet=selection.sheet_name,
            is_additional_tab=selection.is_additional,
        )
        output_name = unique_output_sheet_name(
            selection.file_path.stem,
            selection.sheet_name,
            used_names,
        )
        result[output_name] = df
        extra_note = " [additional tab]" if selection.is_additional else ""
        print(
            f"  Cleaned '{selection.sheet_name}' from {selection.file_path.name} "
            f"-> tab '{output_name}' ({len(df)} rows){extra_note}"
        )

    return result


def default_output_path() -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return PROCESSING_DIR / f"cleaned_dropoff_returns_{timestamp}.xlsx"


def run_interactive_extraction() -> Path:
    ensure_workspace_dirs()

    input_files = list_input_files()
    if not input_files:
        raise FileNotFoundError(
            f"No Excel files found in {INPUT_DIR}. "
            "Place .xlsx files in the input folder and run again."
        )

    print(f"Input folder: {INPUT_DIR}")
    print(f"Processing folder: {PROCESSING_DIR}")

    selected_names = prompt_multi_choice(
        "Which file(s) should be processed?",
        [path.name for path in input_files],
    )
    selected_files = [INPUT_DIR / name for name in selected_names]

    selections = collect_sheet_selections(selected_files)
    if not selections:
        raise ValueError("No tabs were selected. Nothing to extract.")

    print("\n--- Cleaning selected tabs ---")
    sheets = extract_selected_sheets(selections)

    output_path = default_output_path()
    save_combined_workbook(sheets, output_path)

    print(f"\nSaved combined workbook: {output_path}")
    print(f"  Tabs written: {len(sheets)}")
    return output_path


def main() -> None:
    run_interactive_extraction()


if __name__ == "__main__":
    main()
