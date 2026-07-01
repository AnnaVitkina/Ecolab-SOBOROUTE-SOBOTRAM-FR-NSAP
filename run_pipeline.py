"""
SOBOROUTE / SOBOTRAM FR NSAP — rate pipeline.

Steps:
  1. Choose one or more Excel files from input/
  2. For each file, pre-select tabs containing "drop off" or "returns"
  3. Confirm pre-selection, add more tabs, or choose manually
  4. Clean sheets (metadata, additional costs, rate rows only)
  5. Save all selected tabs into one workbook in processing/1,2,4,6
  6. Build matrix workbook in output/ (Rates, Accessorial costs, Conditions tabs)
     Optional duplicate drop-off rows with swapped origin/destination
"""

from __future__ import annotations

from build_matrix import run_matrix_build
from extract_sheets import run_interactive_extraction


def main() -> None:
    cleaned_path = run_interactive_extraction()
    run_matrix_build(cleaned_path)


if __name__ == "__main__":
    main()
