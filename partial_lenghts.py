#!/usr/bin/env python3
"""
Compute luminaire combinations without overshoot.

Reads:
  - Input Excel: 'Combinations.xlsx'
  - Sheet1 layout:
      Row 1: headers
      Row 2: [ "", 1124, 1683, 2242, "" ]
      Col A: Goal Lengths (from row 3 downward)

Writes:
  - Output Excel: 'Combinations_filled_no_overshoot.xlsx'
  - Adds #A, #B, #C in cols B–D, True Length in col E, and Shortfall in col F.
"""

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Alignment, Font
from pathlib import Path
from typing import Tuple

def best_combo_no_overshoot(goal: int, a: int, b: int, c: int) -> Tuple[int, int, int, int]:
    """
    Find non-negative integers (x, y, z) for modules (a, b, c) that:
      - Do not exceed `goal` (a*x + b*y + c*z <= goal)
      - Maximize the sum S = a*x + b*y + c*z
    Tie-break:
      1) fewer total parts (x + y + z)
      2) prefer larger modules: more z (c), then more y (b)

    Returns: (x, y, z, S)
    """
    best_key = None
    best_tuple = (0, 0, 0, 0)

    # z from high to low tends to find good S sooner (not required but helps)
    for z in range(goal // c, -1, -1):
        rem_after_c = goal - c * z
        for y in range(rem_after_c // b, -1, -1):
            rem = rem_after_c - b * y
            x = rem // a  # greedy for a doesn't hurt optimality with the chosen tie-breaks
            S = a * x + b * y + c * z
            if S > goal:
                continue
            # Build a comparison key:
            #   Maximize S => first component S
            #   Minimize parts => second component is negative total parts
            #   Prefer larger modules => then z, then y
            key = (S, -(x + y + z), z, y, x)
            if best_key is None or key > best_key:
                best_key = key
                best_tuple = (x, y, z, S)

            # Early exit if perfect match
            if S == goal:
                return best_tuple

    return best_tuple


def process_workbook(
    in_path: Path = Path("Combinations.xlsx"),
    out_path: Path = Path("Combinations_filled_no_overshoot.xlsx"),
    sheet_name: str = "Sheet1",
) -> None:
    wb = load_workbook(in_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found in {in_path}")

    ws = wb[sheet_name]

    # Read module lengths from row 2 (B2, C2, D2)
    a_len = int(ws.cell(row=2, column=2).value)  # 1124
    b_len = int(ws.cell(row=2, column=3).value)  # 1683
    c_len = int(ws.cell(row=2, column=4).value)  # 2242

    # Format header row (optional)
    header_font = Font(bold=True)
    center = Alignment(horizontal="center")
    for col in range(1, 7):  # A..F
        ws.cell(row=1, column=col).font = header_font
        ws.cell(row=1, column=col).alignment = center
        ws.cell(row=2, column=col).alignment = center

    # Ensure header titles exist (non-destructive: only fill if empty)
    ws.cell(row=1, column=1, value=ws.cell(row=1, column=1).value or "Goal Lengths")
    ws.cell(row=1, column=2, value=ws.cell(row=1, column=2).value or "Number Partial Luminaires Type A")
    ws.cell(row=1, column=3, value=ws.cell(row=1, column=3).value or "Number Partial Luminaires Type B")
    ws.cell(row=1, column=4, value=ws.cell(row=1, column=4).value or "Number Partial Luminaires Type C")
    ws.cell(row=1, column=5, value=ws.cell(row=1, column=5).value or "True Lengths")
    ws.cell(row=1, column=6, value=ws.cell(row=1, column=6).value or "Shortfall")

    # Walk down column A from row 3
    row = 3
    while True:
        goal_cell = ws.cell(row=row, column=1)
        if goal_cell.value is None:
            break

        goal = int(goal_cell.value)
        x, y, z, S = best_combo_no_overshoot(goal, a_len, b_len, c_len)

        ws.cell(row=row, column=2, value=x)     # #A
        ws.cell(row=row, column=3, value=y)     # #B
        ws.cell(row=row, column=4, value=z)     # #C
        ws.cell(row=row, column=5, value=S)     # True Length
        ws.cell(row=row, column=6, value=goal - S)  # Shortfall

        # Align the row nicely
        for col in range(1, 7):
            ws.cell(row=row, column=col).alignment = center

        row += 1

    # Save as a separate file so you keep the original
    wb.save(out_path)
    print(f"Saved: {out_path.resolve()}")


if __name__ == "__main__":
    process_workbook()
