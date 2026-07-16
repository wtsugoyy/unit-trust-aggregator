# Unit Trust Aggregator: Project Guide

Malaysian unit trust fund factsheet aggregator. Extracts top 5 holdings from PDF factsheets using Gemini AI and outputs a multi-sheet Excel workbook with live formula calculations.

## Project Structure

```
unit-trust-aggregator/
├── main.py              # Orchestrator: runs pipeline, prints results, writes Excel
├── extractor.py         # PDF extraction engine (3-strategy cascade + Gemini AI)
├── excel_writer.py      # Excel workbook builder (7 sheets, all live formulas)
├── factsheets/          # Drop PDF factsheets here before running
├── output/              # Generated Excel workbook goes here
│   └── holdings_output.xlsx
├── .env                 # GEMINI_API_KEY (never commit)
└── requirements.txt
```

## How to Run

```powershell
python main.py
```

Drop PDF factsheets into the `factsheets/` folder before running. The pipeline processes all `.pdf` files found there.

## Dependencies

```
google-genai>=1.0.0      # Gemini AI client (NOT google-generativeai, which is deprecated)
pymupdf>=1.24.0          # PDF-to-image rendering for scanned PDFs
pdfplumber>=0.11.0       # Text + word-coordinate extraction for digital PDFs
openpyxl>=3.1.0          # Excel workbook builder
python-dotenv>=1.0.0     # .env file loader
```

Install: `pip install -r requirements.txt`

## Environment

`.env` file required:
```
GEMINI_API_KEY=your_key_here
# GEMINI_MODEL=gemini-2.5-flash   # optional override; default is gemini-2.5-flash
```

Free-tier quota is provisioned per key and per region, and not every model is available on
every key. `gemini-2.5-flash` was the one with non-zero free-tier quota during development;
`gemini-2.0-flash` and `gemini-2.0-flash-lite` returned 429 with quota=0. If you hit that,
try another model rather than assuming the key is bad.

## Extraction Pipeline (`extractor.py`)

Three-strategy cascade. Tries each in order, stops at first success.

### Strategy 1: Table Extraction (pdfplumber)
Scans every page for a structured table. Identifies the weight column by counting which column contains the most standalone `%` values (needs at least 2). Works for most modern fund house PDFs regardless of layout. Outputs `[WEIGHT: X.XX%]` annotations.

### Strategy 2: Geometry-based Word Extraction
For two-column flowing text layouts. Uses word x-coordinates to:
- Detect right-column boundary (sector allocation headers like SECTOR, ALLOCATION, GEOGRAPHY)
- Cluster `%` token x-positions in 5pt buckets. The modal x is the weight column
- Annotate weight tokens as `[WEIGHT: X.XX%]` to prevent coupon-rate hallucination

**Critical anti-hallucination:** Bond/sukuk names embed coupon rates (e.g. `"SUSTAINABILITY GII 3/2022 4.662%"`). Geometry pre-processing distinguishes these (varying x, inline with name) from portfolio weights (consistent right-aligned x). Only the latter get `[WEIGHT]` tags, and Gemini is instructed to use only tagged values.

### Strategy 3: Vision OCR (PyMuPDF + Gemini Vision)
For scanned image PDFs with no selectable text. Renders pages at 144 DPI (2x matrix), sends PNGs to Gemini Vision. The vision prompt explicitly warns about coupon rates in bond names.

### Gemini API
- Model: `gemini-2.5-flash` (free tier)
- Retry logic: 4 retries with exponential backoff (5s, 10s, 20s, 40s) on 503 UNAVAILABLE and 429 RESOURCE_EXHAUSTED
- Rate limit: 10 requests/min, 1,500 requests/day on free tier

### Failsafe Validator
Raises `ValueError` before results reach Excel if:
- Fund name < 3 characters
- No holdings extracted
- Any holding weight <= 0 or > 100%
- Total weight < 0.5% or > 105%
- AUM < MYR 500,000

### Normalisation
Gemini sometimes returns weights as `8.5` instead of `0.085` despite instructions. Any weight > 1.5 is auto-divided by 100.

## Excel Workbook (`excel_writer.py`)

7 sheets in tab order:

| Tab | Purpose | Editable? |
|-----|---------|-----------|
| Portfolio Weights | Fund allocation % inputs per portfolio | Yes, user types here |
| Balanced | Top 5 holdings by effective contribution | Formula-only |
| Balanced+ | Top 5 holdings by effective contribution | Formula-only |
| Advanced | Top 5 holdings by effective contribution | Formula-only |
| Advanced+ | Top 5 holdings by effective contribution | Formula-only |
| Per Fund Holdings | Raw holdings from factsheets | No, written by pipeline |
| Consolidated Top 5 | All-fund top 5 by total MYR value | No, SUMIF formulas |

### Formula Architecture

**Per Fund Holdings** has hidden helper columns E to I:
- `E`: fund name (plain text, repeated per data row; VLOOKUP key)
- `F`: Balanced effective contribution = `B * VLOOKUP(E, 'Portfolio Weights'!$A:$E, 2)`
- `G`: Balanced+ (col index 3)
- `H`: Advanced (col index 4)
- `I`: Advanced+ (col index 5)

**Portfolio sheets** rank via:
```excel
=LARGE('Per Fund Holdings'!$F:$F, rank)           ← contribution value
=INDEX('Per Fund Holdings'!$A:$A, MATCH(...))      ← holding name
=INDEX('Per Fund Holdings'!$E:$E, MATCH(...))      ← source fund
=VLOOKUP(C_row, 'Portfolio Weights'!$A:$E, pw_col) ← fund alloc %
```

Changing any allocation % in **Portfolio Weights** instantly re-ranks all 4 portfolio sheets. No Python re-run needed for allocation changes.

**Portfolio Weights** is pre-filled with default allocations from `_DEFAULT_ALLOCATIONS` in `excel_writer.py`. Update that constant to change defaults, or just edit the yellow cells directly in Excel.

## Portfolio Allocations (illustrative defaults)

These are placeholder weights so the workbook opens with something plausible. They are not
investment advice and not any firm's model portfolio. Edit them freely.

| Fund | Balanced | Balanced+ | Advanced | Advanced+ |
|------|----------|-----------|----------|-----------|
| RHB Bond Fund | 70% | 60% | 50% | 40% |
| United Golden Opportunity | 15% | 20% | 25% | 30% |
| Ethereal Growth Fund* | 10% | 12% | 15% | 18% |
| RHB Gold and General | 5% | 8% | 10% | 12% |

*Ethereal Growth Fund has no factsheet loaded. It appears in Portfolio Weights but contributes 0% to rankings until its PDF is added.

## Adding a New Fund

1. Drop the fund's PDF factsheet into `factsheets/`
2. Run `python main.py`
3. The new fund appears automatically in Portfolio Weights (row added) and Per Fund Holdings
4. Set its allocation % in Portfolio Weights. Portfolio sheets update immediately

## Known Limitations

- Holding deduplication (Consolidated Top 5) uses case-insensitive exact name match. Holdings with slight name variations across funds (e.g. different abbreviations) count as separate entries.
- Portfolio sheet ranking uses `LARGE/MATCH`. If two holdings have identical effective contribution %, the same holding may appear twice. Extremely rare in practice.
- Ethereal Growth Fund and any fund without a loaded factsheet are excluded from portfolio rankings.
