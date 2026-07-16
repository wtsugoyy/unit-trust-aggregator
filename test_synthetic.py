"""
test_synthetic.py: validates the Excel writer with fake fund data.

Exercises the whole workbook build (formulas, ranking, SUMIF deduplication) without
needing any PDFs or a Gemini API key, so the Excel layer can be checked in isolation
from extraction.

Run:  python test_synthetic.py
Output: output/test_holdings_output.xlsx
"""

from pathlib import Path
from excel_writer import write_excel

# Fake data that mimics what extractor.extract_fund_data() returns.
# Two funds share "Maybank Berhad" so SUMIF deduplication can be verified.
SYNTHETIC_DATA = [
    {
        "fund_name": "Public Mutual Growth Fund",
        "aum_myr": 1_800_000_000,
        "holdings": [
            {"rank": 1, "name": "Maybank Berhad",           "weight_pct": 0.0892},
            {"rank": 2, "name": "CIMB Group Holdings",      "weight_pct": 0.0754},
            {"rank": 3, "name": "Tenaga Nasional Berhad",   "weight_pct": 0.0681},
            {"rank": 4, "name": "IHH Healthcare Berhad",    "weight_pct": 0.0523},
            {"rank": 5, "name": "Petronas Chemicals Group", "weight_pct": 0.0410},
        ],
        "source_file": "synthetic_public_mutual.pdf",
    },
    {
        "fund_name": "Kenanga Growth Fund",
        "aum_myr": 950_000_000,
        "holdings": [
            {"rank": 1, "name": "Maybank Berhad",           "weight_pct": 0.1120},  # shared
            {"rank": 2, "name": "Top Glove Corporation",    "weight_pct": 0.0835},
            {"rank": 3, "name": "Hartalega Holdings",       "weight_pct": 0.0712},
            {"rank": 4, "name": "Supermax Corporation",     "weight_pct": 0.0598},
            {"rank": 5, "name": "CIMB Group Holdings",      "weight_pct": 0.0480},  # shared
        ],
        "source_file": "synthetic_kenanga.pdf",
    },
    {
        "fund_name": "Eastspring Investments Dana Al-Ilham",
        "aum_myr": None,   # intentionally missing — Value column should show N/A
        "holdings": [
            {"rank": 1, "name": "Tenaga Nasional Berhad",   "weight_pct": 0.0950},  # shared
            {"rank": 2, "name": "Digi.Com Berhad",          "weight_pct": 0.0820},
            {"rank": 3, "name": "Axiata Group Berhad",      "weight_pct": 0.0710},
        ],
        "source_file": "synthetic_eastspring.pdf",
    },
]

if __name__ == "__main__":
    out = Path(__file__).parent / "output" / "test_holdings_output.xlsx"
    print("Writing synthetic test workbook...")
    write_excel(SYNTHETIC_DATA, str(out))
    print("\nOpen the file and check:")
    print("  Per Fund Holdings  - column D cells should show =B*C formulas, not numbers")
    print("  Consolidated Top 5 - column B cells should show SUMIF formulas")
    print("  Eastspring rows    - Value column shows N/A (AUM unknown)")
    print("  Maybank Berhad     - appears in both Fund 1 & 2, SUMIF should sum both")
