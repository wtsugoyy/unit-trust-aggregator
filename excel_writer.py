"""
excel_writer.py — Build the multi-sheet Excel workbook.

Tab order:
  1. "Portfolio Weights"   — User types fund allocations here (editable input)
  2. "Balanced"            — Top 5 holdings, auto-ranked by effective contribution
  3. "Balanced+"
  4. "Advanced"
  5. "Advanced+"
  6. "Per Fund Holdings"   — Raw holdings extracted from factsheets
  7. "Consolidated Top 5"  — All-fund aggregate top 5 by MYR value

How it works (compliance trail):
  - Portfolio Weights col A lists every fund; cols B-E are allocation % inputs.
  - Per Fund Holdings has hidden helper columns E (fund name) and F-I (effective
    contribution per portfolio), computed via VLOOKUP into Portfolio Weights.
  - Portfolio sheets rank via LARGE/INDEX/MATCH on those hidden columns, so
    changing any allocation in Portfolio Weights instantly re-ranks all sheets.
  - No values are ever hardcoded in formula cells.
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

PORTFOLIO_WEIGHTS_SHEET = "Portfolio Weights"
PER_FUND_SHEET          = "Per Fund Holdings"
CONSOLIDATED_SHEET      = "Consolidated Top 5"

# Visible columns in Per Fund Holdings (1-based)
_COL_HOLDING  = 1   # A
_COL_WEIGHT   = 2   # B
_COL_AUM      = 3   # C
_COL_VALUE    = 4   # D
# Hidden helper columns written by Python, read by portfolio sheet formulas:
_COL_FUNDNAME = 5   # E — fund name repeated on every data row (VLOOKUP key)
#                      F  — Balanced effective contribution    = B * VLOOKUP(E, PW, 2)
#                      G  — Balanced+ effective contribution   = B * VLOOKUP(E, PW, 3)
#                      H  — Advanced effective contribution    = B * VLOOKUP(E, PW, 4)
#                      I  — Advanced+ effective contribution   = B * VLOOKUP(E, PW, 5)

# Portfolio config: (sheet_name, PFH_hidden_col_letter, PW_alloc_col_index)
# PFH_hidden_col_letter → the F/G/H/I column in Per Fund Holdings
# PW_alloc_col_index    → column position in Portfolio Weights (B=2, C=3, …)
_PORTFOLIOS = [
    ("Balanced",  "F", 2),
    ("Balanced+", "G", 3),
    ("Advanced",  "H", 4),
    ("Advanced+", "I", 5),
]

# Colour palette
_BG_FUND_HDR = "1F5C99"   # deep blue   — banner rows
_BG_COL_HDR  = "D9E1F2"   # pale blue   — column headers
_BG_TOTAL    = "FFF2CC"   # pale amber  — total rows
_BG_NOTE     = "F2F2F2"   # light grey  — disclaimer / note rows
_BG_INPUT    = "FFFDE7"   # pale yellow — user-editable cells
_BG_SUBTITLE = "EBF1FA"   # very pale blue — subtitles

# Number formats
_FMT_PCT = "0.00%"
_FMT_MYR = "#,##0.00"

# Illustrative allocations used only to pre-fill Portfolio Weights so the sheet
# opens with something plausible. They are placeholders, not advice and not any
# firm's model portfolio. Overwrite any value in the sheet; Python never reads
# them back. Keys are partial fund name strings matched case-insensitively.
_DEFAULT_ALLOCATIONS = {
    "Balanced": [
        ("RHB Bond Fund",            0.70),
        ("United Golden Opportunity", 0.15),
        ("Ethereal Growth Fund",      0.10),
        ("RHB Gold and General",      0.05),
    ],
    "Balanced+": [
        ("RHB Bond Fund",            0.60),
        ("United Golden Opportunity", 0.20),
        ("Ethereal Growth Fund",      0.12),
        ("RHB Gold and General",      0.08),
    ],
    "Advanced": [
        ("RHB Bond Fund",            0.50),
        ("United Golden Opportunity", 0.25),
        ("Ethereal Growth Fund",      0.15),
        ("RHB Gold and General",      0.10),
    ],
    "Advanced+": [
        ("RHB Bond Fund",            0.40),
        ("United Golden Opportunity", 0.30),
        ("Ethereal Growth Fund",      0.18),
        ("RHB Gold and General",      0.12),
    ],
}


# ---------------------------------------------------------------------------
# Style helpers
# ---------------------------------------------------------------------------

def _font(bold=False, size=11, color="000000", italic=False) -> Font:
    return Font(bold=bold, size=size, color=color, italic=italic)

def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)

def _center() -> Alignment:
    return Alignment(horizontal="center", vertical="center", wrap_text=False)

def _left() -> Alignment:
    return Alignment(horizontal="left", vertical="center", wrap_text=False)


# ---------------------------------------------------------------------------
# Fund list helpers
# ---------------------------------------------------------------------------

def _default_alloc(fund_name: str, portfolio_name: str) -> float:
    """Return the pre-fill allocation for fund_name in portfolio_name."""
    needle = fund_name.lower().strip()
    for alloc_name, frac in _DEFAULT_ALLOCATIONS.get(portfolio_name, []):
        hay = alloc_name.lower().strip()
        if hay in needle or needle in hay:
            return frac
    return 0.0


def _all_fund_names(all_fund_data: list[dict]) -> list[str]:
    """
    Build the ordered fund list for Portfolio Weights.
    Starts with every extracted fund (in extraction order), then appends
    any funds that appear in the default allocations but were not extracted
    (e.g. a fund whose factsheet hasn't been loaded yet).
    """
    names = [f["fund_name"] for f in all_fund_data]
    lower_names = {n.lower() for n in names}
    seen = set()

    for portfolio_allocs in _DEFAULT_ALLOCATIONS.values():
        for alloc_name, _ in portfolio_allocs:
            if alloc_name in seen:
                continue
            seen.add(alloc_name)
            needle = alloc_name.lower().strip()
            matched = any(needle in n or n in needle for n in lower_names)
            if not matched:
                names.append(alloc_name)
                lower_names.add(needle)

    return names


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def write_excel(all_fund_data: list[dict], output_path: str) -> None:
    """
    Build and save the workbook.

    all_fund_data: list of dicts produced by extractor.extract_fund_data()
                   keys: fund_name, aum_myr, holdings, source_file
    """
    if not all_fund_data:
        print("  No fund data to write -- skipping Excel output.")
        return

    fund_names = _all_fund_names(all_fund_data)

    wb = Workbook()

    # Sheet 1 — Portfolio Weights (active sheet, opens first)
    ws_pw = wb.active
    ws_pw.title = PORTFOLIO_WEIGHTS_SHEET
    _write_portfolio_weights_sheet(ws_pw, fund_names, all_fund_data)
    _tune_portfolio_weights_columns(ws_pw)

    # Sheets 2-5 — Portfolio breakdown sheets
    for pname, pfh_col, pw_col_idx in _PORTFOLIOS:
        ws_p = wb.create_sheet(pname)
        _write_portfolio_sheet(ws_p, pname, pfh_col, pw_col_idx)
        _tune_portfolio_columns(ws_p)

    # Sheet 6 — Per Fund Holdings (underlying data)
    ws_pf = wb.create_sheet(PER_FUND_SHEET)
    _write_per_fund_sheet(ws_pf, all_fund_data)
    _tune_per_fund_columns(ws_pf)

    # Sheet 7 — Consolidated Top 5
    ws_con = wb.create_sheet(CONSOLIDATED_SHEET)
    _write_consolidated_sheet(ws_con, all_fund_data)
    _tune_consolidated_columns(ws_con)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    print(f"  Saved: {Path(output_path).resolve()}")


# ---------------------------------------------------------------------------
# Sheet 1 · Portfolio Weights  (user input)
# ---------------------------------------------------------------------------

def _write_portfolio_weights_sheet(
    ws, fund_names: list[str], all_fund_data: list[dict]
) -> None:
    portfolio_names = [p[0] for p in _PORTFOLIOS]
    num_portfolios  = len(portfolio_names)

    # Row 1 — Title
    ws.merge_cells(f"A1:{get_column_letter(1 + num_portfolios)}1")
    t = ws.cell(row=1, column=1, value="PORTFOLIO WEIGHTS — FUND ALLOCATION INPUT")
    t.font      = Font(bold=True, size=14, color="FFFFFF")
    t.fill      = _fill(_BG_FUND_HDR)
    t.alignment = _center()
    ws.row_dimensions[1].height = 30

    # Row 2 — Instructions
    ws.merge_cells(f"A2:{get_column_letter(1 + num_portfolios)}2")
    ins = ws.cell(
        row=2, column=1,
        value=(
            "Enter fund allocation % for each portfolio below. "
            "Each column should sum to 100%. "
            "Portfolio sheets update automatically."
        ),
    )
    ins.font      = _font(size=10, italic=True, color="555555")
    ins.fill      = _fill(_BG_SUBTITLE)
    ins.alignment = _left()
    ws.row_dimensions[2].height = 18

    # Row 3 — blank spacer
    ws.row_dimensions[3].height = 6

    # Row 4 — Column headers
    ws.cell(row=4, column=1, value="Fund Name").font      = _font(bold=True)
    ws.cell(row=4, column=1).fill                         = _fill(_BG_COL_HDR)
    ws.cell(row=4, column=1).alignment                    = _center()
    for col_idx, pname in enumerate(portfolio_names, start=2):
        c = ws.cell(row=4, column=col_idx, value=pname)
        c.font      = _font(bold=True)
        c.fill      = _fill(_BG_COL_HDR)
        c.alignment = _center()
    ws.row_dimensions[4].height = 18

    # Rows 5+ — Fund data rows
    DATA_START = 5
    for i, fund_name in enumerate(fund_names):
        r = DATA_START + i

        # Fund name cell (A column)
        nc = ws.cell(row=r, column=1, value=fund_name)
        nc.alignment = _left()
        nc.font      = _font(size=10)

        # Allocation cells (B-E columns) — pre-filled, user can edit
        for col_idx, pname in enumerate(portfolio_names, start=2):
            alloc = _default_alloc(fund_name, pname)
            ac = ws.cell(row=r, column=col_idx, value=alloc)
            ac.number_format = _FMT_PCT
            ac.alignment     = _center()
            ac.fill          = _fill(_BG_INPUT)

        ws.row_dimensions[r].height = 16

    # Total row
    last_data_row = DATA_START + len(fund_names) - 1
    total_row     = last_data_row + 1
    ws.row_dimensions[total_row].height = 18

    tc = ws.cell(row=total_row, column=1, value="TOTAL")
    tc.font      = _font(bold=True)
    tc.fill      = _fill(_BG_TOTAL)
    tc.alignment = _center()

    for col_idx in range(2, 2 + num_portfolios):
        col_letter = get_column_letter(col_idx)
        fc = ws.cell(
            row=total_row,
            column=col_idx,
            value=f"=SUM({col_letter}{DATA_START}:{col_letter}{last_data_row})",
        )
        fc.number_format = _FMT_PCT
        fc.font          = _font(bold=True)
        fc.fill          = _fill(_BG_TOTAL)
        fc.alignment     = _center()

    # Note row
    note_row = total_row + 2
    ws.merge_cells(f"A{note_row}:{get_column_letter(1 + num_portfolios)}{note_row}")
    note = ws.cell(
        row=note_row, column=1,
        value=(
            "Fund names in column A must match the names shown in the "
            "'Per Fund Holdings' sheet exactly (they are pre-filled automatically). "
            "Add a new row for any additional fund and re-run the pipeline."
        ),
    )
    note.font      = _font(size=9, italic=True, color="888888")
    note.fill      = _fill(_BG_NOTE)
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[note_row].height = 32


def _tune_portfolio_weights_columns(ws) -> None:
    ws.column_dimensions["A"].width = 44
    for col_letter in ("B", "C", "D", "E"):
        ws.column_dimensions[col_letter].width = 14


# ---------------------------------------------------------------------------
# Sheet 6 · Per Fund Holdings  (with hidden helper columns for portfolio calc)
# ---------------------------------------------------------------------------

def _write_per_fund_sheet(ws, all_fund_data: list[dict]) -> None:
    row = 1

    for fund in all_fund_data:
        fund_name = fund["fund_name"]
        aum       = fund.get("aum_myr")
        holdings  = fund.get("holdings", [])

        # -- Fund name banner (A:D merged, visible) --
        ws.merge_cells(
            start_row=row, start_column=1,
            end_row=row,   end_column=4,
        )
        cell = ws.cell(row=row, column=1, value=fund_name)
        cell.font      = _font(bold=True, size=12, color="FFFFFF")
        cell.fill      = _fill(_BG_FUND_HDR)
        cell.alignment = _left()
        ws.row_dimensions[row].height = 22
        row += 1

        # -- Column headers (visible) --
        for col, label in enumerate(
            ["Holding", "Weight (%)", "AUM (MYR)", "Value (MYR)"], start=1
        ):
            c = ws.cell(row=row, column=col, value=label)
            c.font      = _font(bold=True)
            c.fill      = _fill(_BG_COL_HDR)
            c.alignment = _center()
        row += 1

        # -- Data rows (always 5, padded with N/A) --
        for i in range(5):
            if i < len(holdings):
                h      = holdings[i]
                name   = h["name"]
                weight = h["weight_pct"]

                ws.cell(row=row, column=_COL_HOLDING, value=name).alignment = _left()

                wc = ws.cell(row=row, column=_COL_WEIGHT, value=weight)
                wc.number_format = _FMT_PCT
                wc.alignment     = _center()

                if aum is not None:
                    ac = ws.cell(row=row, column=_COL_AUM, value=aum)
                    ac.number_format = _FMT_MYR
                    ac.alignment     = _center()

                    vc = ws.cell(row=row, column=_COL_VALUE, value=f"=B{row}*C{row}")
                    vc.number_format = _FMT_MYR
                    vc.alignment     = _center()
                else:
                    ws.cell(row=row, column=_COL_AUM,   value="AUM unknown").alignment = _center()
                    ws.cell(row=row, column=_COL_VALUE, value="N/A").alignment          = _center()

                # -- Hidden col E: fund name (VLOOKUP key for portfolio formulas) --
                ws.cell(row=row, column=_COL_FUNDNAME, value=fund_name)

                # -- Hidden cols F-I: effective contribution per portfolio --
                # Formula: if fund name found in Portfolio Weights, return B * allocation; else ""
                pw = PORTFOLIO_WEIGHTS_SHEET
                for col_offset, (_, _, pw_col_idx) in enumerate(_PORTFOLIOS):
                    col = _COL_FUNDNAME + 1 + col_offset   # 6, 7, 8, 9
                    formula = (
                        f"=IFERROR("
                        f"IF(E{row}=\"\",\"\","
                        f"B{row}*VLOOKUP(E{row},'{pw}'!$A:$E,{pw_col_idx},0)"
                        f"),\"\")"
                    )
                    ws.cell(row=row, column=col, value=formula)
            else:
                for col in range(1, 5):
                    ws.cell(row=row, column=col, value="N/A").alignment = _center()

            row += 1

        # -- Thin blank separator --
        ws.row_dimensions[row].height = 8
        row += 1


def _tune_per_fund_columns(ws) -> None:
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 22
    # Hide helper columns E-I
    for col_letter in ("E", "F", "G", "H", "I"):
        ws.column_dimensions[col_letter].hidden = True


# ---------------------------------------------------------------------------
# Sheet 7 · Consolidated Top 5
# ---------------------------------------------------------------------------

def _write_consolidated_sheet(ws, all_fund_data: list[dict]) -> None:
    holding_map: dict[str, dict] = {}

    for fund in all_fund_data:
        fname = fund["fund_name"]
        aum   = fund.get("aum_myr") or 0

        for h in fund.get("holdings", []):
            name = h["name"].strip()
            if not name or name.upper() == "N/A":
                continue
            key = name.lower()
            if key not in holding_map:
                holding_map[key] = {"canonical": name, "py_total": 0.0, "funds": []}
            holding_map[key]["py_total"] += h["weight_pct"] * aum
            if fname not in holding_map[key]["funds"]:
                holding_map[key]["funds"].append(fname)

    top5 = sorted(holding_map.values(), key=lambda x: x["py_total"], reverse=True)[:5]

    ws.merge_cells("A1:C1")
    title = ws.cell(row=1, column=1, value="Consolidated Top 5 Holdings (by MYR Value)")
    title.font      = Font(bold=True, size=13, color="FFFFFF")
    title.fill      = _fill(_BG_FUND_HDR)
    title.alignment = _center()
    ws.row_dimensions[1].height = 26

    for col, label in enumerate(
        ["Holding Name", "Total Value (MYR)", "Funds Present In"], start=1
    ):
        c = ws.cell(row=2, column=col, value=label)
        c.font      = _font(bold=True)
        c.fill      = _fill(_BG_COL_HDR)
        c.alignment = _center()

    data_start = 3
    for i, info in enumerate(top5):
        r = data_start + i
        ws.cell(row=r, column=1, value=info["canonical"]).alignment = _left()

        sumif = (
            f"=SUMIF('{PER_FUND_SHEET}'!$A:$A,"
            f"A{r},"
            f"'{PER_FUND_SHEET}'!$D:$D)"
        )
        vc = ws.cell(row=r, column=2, value=sumif)
        vc.number_format = _FMT_MYR
        vc.alignment     = _center()

        ws.cell(row=r, column=3, value=", ".join(info["funds"])).alignment = _left()

    for j in range(len(top5), 5):
        r = data_start + j
        for col in range(1, 4):
            ws.cell(row=r, column=col, value="--").alignment = _center()

    total_row = data_start + 5
    for col in range(1, 4):
        ws.cell(row=total_row, column=col).fill = _fill(_BG_TOTAL)

    gt_lbl = ws.cell(row=total_row, column=1, value="Grand Total")
    gt_lbl.font      = _font(bold=True)
    gt_lbl.alignment = _left()

    gt_val = ws.cell(
        row=total_row, column=2,
        value=f"=SUM(B{data_start}:B{total_row - 1})",
    )
    gt_val.font          = _font(bold=True)
    gt_val.number_format = _FMT_MYR
    gt_val.alignment     = _center()

    gt_note = ws.cell(
        row=total_row, column=3,
        value="* Values recomputed by Excel via SUMIF from Per Fund Holdings sheet",
    )
    gt_note.font      = _font(italic=True, size=9, color="666666")
    gt_note.alignment = _left()

    note_row = total_row + 2
    ws.merge_cells(
        start_row=note_row, start_column=1,
        end_row=note_row,   end_column=3,
    )
    note = ws.cell(
        row=note_row, column=1,
        value=(
            "Known limitation: deduplication uses case-insensitive exact match. "
            "Holdings with slight name variations across funds are treated as separate holdings."
        ),
    )
    note.font      = _font(size=9, color="888888", italic=True)
    note.fill      = _fill(_BG_NOTE)
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[note_row].height = 32


def _tune_consolidated_columns(ws) -> None:
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 52


# ---------------------------------------------------------------------------
# Sheets 2-5 · Portfolio breakdowns  (all formula-driven)
# ---------------------------------------------------------------------------

def _write_portfolio_sheet(
    ws,
    portfolio_name: str,
    pfh_col: str,       # letter of the contribution column in Per Fund Holdings
    pw_col_idx: int,    # column index in Portfolio Weights for this portfolio's allocs
) -> None:
    """
    Write a portfolio sheet where every cell (except rank numbers) is a formula.

    Data flow:
      Portfolio Weights col A  →  matched by hidden Per Fund Holdings col E
      Portfolio Weights col {pw_col_idx}  →  VLOOKUP'd into Per Fund Holdings col {pfh_col}
      LARGE/INDEX/MATCH on col {pfh_col}  →  ranked top 5 in this sheet
    """
    pw        = PORTFOLIO_WEIGHTS_SHEET
    pfh       = PER_FUND_SHEET
    pfh_range = f"'{pfh}'!${pfh_col}:${pfh_col}"
    pw_range  = f"'{pw}'!$A:$E"

    # -- Row 1: Title --
    ws.merge_cells("A1:F1")
    title = ws.cell(row=1, column=1, value=f"{portfolio_name.upper()} PORTFOLIO")
    title.font      = Font(bold=True, size=14, color="FFFFFF")
    title.fill      = _fill(_BG_FUND_HDR)
    title.alignment = _center()
    ws.row_dimensions[1].height = 30

    # -- Row 2: Subtitle --
    ws.merge_cells("A2:F2")
    sub = ws.cell(
        row=2, column=1,
        value="Top 5 Holdings by Effective Portfolio Contribution",
    )
    sub.font      = _font(bold=True, size=11)
    sub.fill      = _fill(_BG_SUBTITLE)
    sub.alignment = _center()
    ws.row_dimensions[2].height = 20

    # -- Row 3: Data source note --
    ws.merge_cells("A3:F3")
    src = ws.cell(
        row=3, column=1,
        value=(
            "Allocation weights sourced from 'Portfolio Weights' sheet. "
            "Holdings sourced from 'Per Fund Holdings' sheet. "
            "Update either sheet to recalculate automatically."
        ),
    )
    src.font      = _font(size=9, italic=True, color="555555")
    src.alignment = _left()
    ws.row_dimensions[3].height = 16

    # -- Row 4: blank spacer --
    ws.row_dimensions[4].height = 6

    # -- Row 5: Column headers --
    for col, label in enumerate(
        ["#", "Holding Name", "Source Fund", "Fund Alloc", "Fund Holding Wt", "Portfolio Contribution"],
        start=1,
    ):
        c = ws.cell(row=5, column=col, value=label)
        c.font      = _font(bold=True)
        c.fill      = _fill(_BG_COL_HDR)
        c.alignment = _center()
    ws.row_dimensions[5].height = 18

    # -- Rows 6-10: Top 5 data rows (all formulas) --
    DATA_START = 6
    for rank in range(1, 6):
        r = DATA_START + rank - 1

        # Helper sub-expressions to avoid repeating the full LARGE/MATCH chain
        large_expr = f"LARGE({pfh_range},{rank})"
        match_expr = f"MATCH({large_expr},{pfh_range},0)"

        # A: Rank number (literal — the only non-formula value in these rows)
        ws.cell(row=r, column=1, value=rank).alignment = _center()

        # B: Holding name — INDEX into Per Fund Holdings col A at matched row
        b = ws.cell(
            row=r, column=2,
            value=f"=IFERROR(INDEX('{pfh}'!$A:$A,{match_expr}),\"N/A\")",
        )
        b.alignment = _left()

        # C: Source fund — INDEX into Per Fund Holdings hidden col E
        c_cell = ws.cell(
            row=r, column=3,
            value=f"=IFERROR(INDEX('{pfh}'!$E:$E,{match_expr}),\"N/A\")",
        )
        c_cell.alignment = _left()

        # D: Fund allocation % — VLOOKUP source fund against Portfolio Weights
        d = ws.cell(
            row=r, column=4,
            value=f"=IFERROR(VLOOKUP(C{r},{pw_range},{pw_col_idx},0),\"N/A\")",
        )
        d.number_format = _FMT_PCT
        d.alignment     = _center()

        # E: Fund holding weight — INDEX into Per Fund Holdings col B
        e = ws.cell(
            row=r, column=5,
            value=f"=IFERROR(INDEX('{pfh}'!$B:$B,{match_expr}),\"N/A\")",
        )
        e.number_format = _FMT_PCT
        e.alignment     = _center()

        # F: Portfolio contribution % — the LARGE value itself (= D * E)
        f_cell = ws.cell(
            row=r, column=6,
            value=f"=IFERROR({large_expr},0)",
        )
        f_cell.number_format = _FMT_PCT
        f_cell.alignment     = _center()

    # -- Row 11: blank spacer --
    ws.row_dimensions[DATA_START + 5].height = 6

    # -- Row 12: Compliance note --
    note_row = DATA_START + 6
    ws.merge_cells(f"A{note_row}:F{note_row}")
    note = ws.cell(
        row=note_row, column=1,
        value=(
            "All values are live Excel formulas. "
            "Ranking uses LARGE/INDEX/MATCH on effective contribution "
            "(fund allocation x holding weight). "
            "Funds with 0% allocation in Portfolio Weights sheet are excluded. "
            "Funds without a loaded factsheet do not appear in rankings."
        ),
    )
    note.font      = _font(size=9, italic=True, color="888888")
    note.fill      = _fill(_BG_NOTE)
    note.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[note_row].height = 36


def _tune_portfolio_columns(ws) -> None:
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 48
    ws.column_dimensions["C"].width = 30
    ws.column_dimensions["D"].width = 13
    ws.column_dimensions["E"].width = 17
    ws.column_dimensions["F"].width = 24
