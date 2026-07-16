# unit-trust-aggregator

Extracts the top holdings out of Malaysian unit trust **PDF factsheets** and builds a
multi-sheet Excel workbook that ranks what you actually own across a portfolio, including the
same holding reached through two different funds.

Fund factsheets are PDFs designed for humans. Some are digital text, some are scans, and the
holdings table is laid out differently in every one. This handles all three cases and tells
you which path it took.

## How extraction works

A three-strategy cascade, in order of how much it trusts the file:

1. **Digital text.** `pdfplumber` pulls the text layer directly.
2. **Geometry-aware weights.** Holdings tables often place the percentage in a separate column
   that naive text extraction reorders or drops. Weights are located by *position* and
   pre-annotated as `[WEIGHT: X.XX%]` before the text ever reaches the model, so the
   percentage stays welded to its holding.
3. **Vision OCR fallback.** If the PDF is a scan with no usable text layer, PyMuPDF renders
   each page to PNG and Gemini reads it as an image.

Gemini turns the prepared text or images into structured JSON. It is asked to *read*, never to
compute: weights come from the annotations, not from the model's arithmetic.

## The workbook

Formulas, not baked-in values, so allocation changes recalculate in Excel with no Python
re-run:

- **Per Fund Holdings.** Every extracted holding with its source fund and effective
  contribution.
- **Portfolio Weights.** Editable allocation % per fund per portfolio (the yellow cells).
- **Four portfolio sheets.** Top holdings ranked by effective contribution, via
  `LARGE`/`INDEX`/`MATCH`/`VLOOKUP` against Portfolio Weights.
- **Consolidated Top 5.** Deduplicated across funds, so a holding you reach through two funds
  shows its combined exposure.

Change any allocation percentage and all four portfolio sheets re-rank instantly.

## Usage

```powershell
pip install -r requirements.txt
copy .env.example .env          # add your GEMINI_API_KEY (free tier is enough)
# drop fund factsheet PDFs into factsheets/
python main.py                  # writes output/holdings_output.xlsx
```

A free Gemini key from [aistudio.google.com](https://aistudio.google.com) covers this
comfortably. The free tier allows 1,500 requests/day and a factsheet is one request.

Factsheet PDFs are **not** included in this repo. They're the fund houses' documents, not mine
to redistribute. Drop your own into `factsheets/`.

## Notes

- Uses `google-genai`, not the deprecated `google-generativeai` package.
- Retries transient 503/429 responses with exponential backoff.
- The allocations pre-filled in Portfolio Weights are **illustrative placeholders**. They are
  not investment advice and not any firm's model portfolio. Edit `_DEFAULT_ALLOCATIONS` in
  `excel_writer.py`, or just overwrite the cells.

## Known limitations

- Deduplication in Consolidated Top 5 matches holding names case-insensitively but exactly.
  The same company abbreviated differently across two factsheets counts twice.
- A fund with no factsheet loaded appears in Portfolio Weights but contributes 0% to rankings,
  rather than being silently dropped.
- Ranking uses `LARGE`/`MATCH`; two holdings with identical contributions can surface the same
  one twice. Rare in practice.
