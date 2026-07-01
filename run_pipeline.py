"""
SOBOROUTE / SOBOTRAM FR NSAP — rate pipeline.

Steps:
  1. Choose one or more Excel files from input/
  2. For each file, pre-select tabs containing "drop off" or "returns"
  3. Confirm pre-selection, add more tabs, or choose manually
  4. Clean sheets (metadata, additional costs, rate rows only)
  5. Save all selected tabs into one workbook in processing/
  6. Build matrix workbook in output/ (Rates, Accessorial costs, Conditions tabs)
     Optional duplicate drop-off rows with swapped origin/destination
"""

from __future__ import annotations

import sys
from pathlib import Path


def _ensure_code_on_path() -> None:
    """Make project modules importable (local run, Colab exec, or notebook cwd)."""
    candidates: list[Path] = []
    file_path = globals().get("__file__")
    if file_path:
        candidates.append(Path(file_path).resolve().parent)
    candidates.append(Path("/content/Ecolab-SOBOROUTE-SOBOTRAM-FR-NSAP"))
    candidates.append(Path.cwd())

    seen: set[str] = set()
    for path in candidates:
        path = path.resolve()
        if not (path / "build_matrix.py").is_file():
            continue
        path_str = str(path)
        if path_str in seen:
            continue
        seen.add(path_str)
        if path_str not in sys.path:
            sys.path.insert(0, path_str)


_ensure_code_on_path()

from build_matrix import run_matrix_build
from extract_sheets import run_interactive_extraction


def main() -> None:
    cleaned_path = run_interactive_extraction()
    run_matrix_build(cleaned_path)


if __name__ == "__main__":
    main()
