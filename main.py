"""
main.py — Orchestrator for the Malaysia Unit Trust Holdings Aggregator.

Usage:
    python main.py

Drop PDF factsheets into the  factsheets/  directory, then run.
Successful output → output/holdings_output.xlsx
Failed PDFs       → output/failed_extractions.txt
"""

import os
import sys
from pathlib import Path

# Force UTF-8 output so box-drawing characters render correctly on Windows
sys.stdout.reconfigure(encoding="utf-8")

from dotenv import load_dotenv

# Resolve paths relative to this file so the script works when invoked
# from any working directory (e.g. python "C:\...\main.py" from elsewhere).
_HERE = Path(__file__).parent

load_dotenv(_HERE / ".env")

FACTSHEETS_DIR = _HERE / "factsheets"
OUTPUT_FILE    = _HERE / "output" / "holdings_output.xlsx"
FAILED_LOG     = _HERE / "output" / "failed_extractions.txt"


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main() -> None:
    _preflight_check()

    pdf_files = sorted(FACTSHEETS_DIR.glob("*.pdf"))
    if not pdf_files:
        print(f"No PDF files found in '{FACTSHEETS_DIR}/'. Drop factsheets there and re-run.")
        sys.exit(0)

    print(f"Found {len(pdf_files)} PDF(s) to process.\n" + "─" * 60)

    # Import here so missing-dependency errors surface after preflight
    from extractor import extract_fund_data
    from excel_writer import write_excel

    all_fund_data: list[dict] = []
    failed: list[str] = []

    for pdf_path in pdf_files:
        print(f"\n>> {pdf_path.name}")

        # extract_fund_data handles both text and scanned-image PDFs internally
        try:
            fund_data = extract_fund_data(str(pdf_path))
        except Exception as exc:
            print(f"  [ERROR] Extraction failed: {exc}")
            failed.append(pdf_path.name)
            continue

        print(f"  Fund name : {fund_data['fund_name']}")
        print(f"  Holdings  : {len(fund_data['holdings'])} extracted")

        # ── Handle missing AUM (prompt user) ──────────────────────────────
        if fund_data.get("aum_myr") is None:
            print(f"  [WARNING] AUM not found in factsheet.")
            fund_data["aum_myr"] = _prompt_for_aum(fund_data["fund_name"])

        print(f"  AUM       : {_fmt_aum(fund_data.get('aum_myr'))}")

        # ── Cross-fund duplicate detection (exact case-insensitive match) ──
        _report_shared_holdings(fund_data, all_fund_data)

        _print_holdings_table(fund_data)
        all_fund_data.append(fund_data)

    # ── Excel output ───────────────────────────────────────────────────────
    print("\n" + "─" * 60)
    if all_fund_data:
        print(f"Writing Excel workbook for {len(all_fund_data)} fund(s)...")
        write_excel(all_fund_data, str(OUTPUT_FILE))
    else:
        print("No funds successfully extracted — Excel output skipped.")

    # ── Log failures ───────────────────────────────────────────────────────
    if failed:
        Path("output").mkdir(exist_ok=True)
        FAILED_LOG.write_text("\n".join(failed) + "\n", encoding="utf-8")
        print(f"\nFailed PDFs ({len(failed)}) logged to: {FAILED_LOG}")
        for f in failed:
            print(f"  · {f}")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _preflight_check() -> None:
    if not os.getenv("GEMINI_API_KEY"):
        sys.exit("ERROR: GEMINI_API_KEY is not set. Add it to your .env file and re-run.\nGet a free key at: aistudio.google.com")
    FACTSHEETS_DIR.mkdir(exist_ok=True)
    (_HERE / "output").mkdir(exist_ok=True)


def _prompt_for_aum(fund_name: str) -> float | None:
    """Ask the user to supply AUM manually when the factsheet omits it."""
    while True:
        raw = input(
            f"  Enter AUM (MYR) for '{fund_name}' — e.g. 1234000000 or 1,234,000,000\n"
            f"  (press Enter to skip and mark as unknown): "
        ).strip()
        if not raw:
            print("  AUM left as unknown — Value (MYR) column will show N/A for this fund.")
            return None
        try:
            return float(raw.replace(",", "").replace(" ", ""))
        except ValueError:
            print(f"  Invalid input '{raw}'. Please enter a plain number, e.g. 500000000.")


def _fmt_aum(aum: float | None) -> str:
    return f"MYR {aum:>20,.2f}" if aum is not None else "Unknown"


def _print_holdings_table(fund_data: dict) -> None:
    aum = fund_data.get("aum_myr") or 0
    print(f"  {'#':<3}  {'Holding':<42}  {'Weight':>7}  {'Value (MYR)':>18}")
    print(f"  {'─'*3}  {'─'*42}  {'─'*7}  {'─'*18}")
    for h in fund_data["holdings"]:
        value = h["weight_pct"] * aum
        print(
            f"  {h['rank']:<3}  {h['name']:<42}  "
            f"{h['weight_pct']:>6.2%}  {value:>18,.2f}"
        )


def _report_shared_holdings(new_fund: dict, existing_funds: list[dict]) -> None:
    """
    Print an info line when a holding from new_fund also appears (by exact
    case-insensitive name) in a fund already processed.  These will be
    correctly deduplicated via SUMIF in the Consolidated sheet.
    """
    new_names = {h["name"].lower() for h in new_fund["holdings"]}
    for ef in existing_funds:
        for h in ef["holdings"]:
            if h["name"].lower() in new_names:
                print(
                    f"  [INFO] '{h['name']}' also in '{ef['fund_name']}' "
                    f"→ will be summed in Consolidated sheet."
                )


if __name__ == "__main__":
    main()
