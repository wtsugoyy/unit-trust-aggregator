"""
extractor.py — PDF text extraction + Gemini AI structured data extraction.

Two extraction paths:
  TEXT PATH  — pdfplumber pulls selectable text with geometry-aware annotation,
               sent to Gemini as a structured prompt.
  VISION PATH — PyMuPDF renders each page to a PNG image, sent to Gemini
                Vision for OCR. Used automatically when the PDF is a scanned
                image with no selectable text.

Key anti-hallucination technique (text path):
  Malaysian bond/sukuk names often contain coupon rates (e.g. "4.662%") that
  look like portfolio weights. We use word-level x-coordinates from pdfplumber
  to detect which % values are genuine portfolio weights (they cluster at a
  consistent x-position, right-aligned in the holdings column) vs coupon rates
  embedded in the holding name (varying x, inline with name text). Weights are
  pre-annotated as [WEIGHT: X.XX%] before Gemini sees the text, so the model
  reads an explicit tag rather than guessing from context.

Both paths run the same JSON normalisation and a failsafe validator that
rejects results that look unreasonable before they reach the Excel writer.

Free tier limits (gemini-2.5-flash): 10 requests/min, 1,500 requests/day.
Get a free API key at: aistudio.google.com
"""

import json
import os
import re
import time
from collections import Counter, defaultdict
from pathlib import Path

import fitz          # PyMuPDF — page-to-image rendering
import pdfplumber    # text + word-coordinate extraction for digital PDFs
from google import genai
from google.genai import types

MODEL     = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")
MAX_PAGES = 8   # cap pages sent to vision to control token usage

client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))

# Regex: a standalone percentage token e.g. "4.54%" or "12.3%" or "100%"
_PCT_RE = re.compile(r'^\d{1,3}\.?\d{0,4}%$')

# Words that appear as column/section headers in adjacent right-hand columns
# (sector allocation, credit rating, geographic breakdown, etc.)
# Expanded to cover labels used across major Malaysian fund houses.
_RIGHT_COL_HEADERS = {
    # Sector / allocation
    'SECTOR', 'ALLOCATION', 'BREAKDOWN', 'COMPOSITION', 'MIX',
    # Credit / rating
    'RATING', 'CREDIT', 'QUALITY',
    # Geography / country
    'GEOGRAPHIC', 'GEOGRAPHY', 'COUNTRY', 'REGION', 'MARKET',
    # Currency
    'CURRENCY', 'DENOMINATION',
    # Asset class
    'ASSET', 'CLASS', 'TYPE', 'CATEGORY',
    # Industry
    'INDUSTRY', 'CLASSIFICATION', 'GICS',
    # Other common right-column headers in Malaysian factsheets
    'PORTFOLIO', 'STATISTICS', 'PROFILE', 'MATURITY', 'DURATION',
}

# Words that commonly appear in holdings table column headers
_HOLDING_COL_WORDS = {
    'holding', 'holdings', 'investment', 'investments',
    'security', 'securities', 'name', 'issuer', 'stock',
    'bond', 'sukuk', 'fund', 'company', 'description',
}

# Words that commonly appear in weight column headers
_WEIGHT_COL_WORDS = {
    'weight', 'weightage', 'nav', 'allocation', 'percentage',
    'proportion', 'pct', '%', 'fund', 'portfolio',
}


# ---------------------------------------------------------------------------
# Shared system instruction
# ---------------------------------------------------------------------------

_SYSTEM = (
    "You are a financial data extraction specialist for Malaysian unit trust "
    "fund factsheets. Extract structured data and return ONLY valid JSON with "
    "no additional text, no markdown fences, no explanation."
)

# ---------------------------------------------------------------------------
# Prompt — text path
# ---------------------------------------------------------------------------

_TEXT_PROMPT = """\
Analyse this Malaysian unit trust fund factsheet text and extract the required data.

CRITICAL — how to read the pre-processed text:
The text contains [WEIGHT: X.XX%] markers. These mark the ACTUAL portfolio
weight for the holding listed immediately above (or on the same line).
- USE ONLY [WEIGHT: X.XX%] values as the portfolio weight.
- IGNORE any % values NOT wrapped in [WEIGHT: ...]. These are bond coupon
  rates embedded in the security name (e.g. "SUSTAINABILITY GII 3/2022 4.662%"
  — the 4.662% here is the bond's coupon rate, NOT a portfolio weight).
- A holding name may span multiple lines. Combine them into one name string.
- The [WEIGHT: X.XX%] line belongs to the holding whose name appears on the
  preceding line(s).

Return ONLY this JSON:
{{
  "fund_name": "<exact fund name as printed>",
  "aum_myr":   <AUM as absolute MYR number, or null if not found>,
  "holdings": [
    {{"rank": 1, "name": "<full holding name>", "weight_pct": <decimal e.g. 0.085 for 8.5%>}},
    {{"rank": 2, "name": "...", "weight_pct": ...}},
    ...up to 5 entries
  ]
}}

Additional rules:
- TOP 5 holdings only, ranked by weight (rank 1 = largest).
- weight_pct MUST be decimal: [WEIGHT: 8.5%] -> 0.085.
- aum_myr must be absolute MYR: "MYR 1,234 million" -> 1234000000,
  "RM 500 juta" -> 500000000, "Fund Size (Million) RM 356.44" -> 356440000.
- If AUM is not on the same page as holdings, search all pages.
- Holdings section may be labelled: "Top Holdings", "Top 5 Investments",
  "Portfolio Holdings", "Top 10 Holdings" (take first 5), etc.
- If no [WEIGHT: ...] markers appear, fall back to the nearest % value
  associated with each holding.

Factsheet text:
{text}
"""

# ---------------------------------------------------------------------------
# Prompt — vision path (sent alongside page images)
# ---------------------------------------------------------------------------

_VISION_PROMPT = """\
These images are pages from a Malaysian unit trust fund factsheet.
Extract the required data by reading the images carefully.

Return ONLY this JSON:
{{
  "fund_name": "<exact fund name as printed>",
  "aum_myr":   <AUM as absolute MYR number, or null if not found>,
  "holdings": [
    {{"rank": 1, "name": "<holding name>", "weight_pct": <decimal e.g. 0.085 for 8.5%>}},
    {{"rank": 2, "name": "...", "weight_pct": ...}},
    ...up to 5 entries
  ]
}}

Rules:
- TOP 5 holdings only, ranked by weight (rank 1 = largest).
- weight_pct MUST be decimal: if the image shows "8.5%" return 0.085.
- Bond/sukuk names may contain coupon rates (e.g. "4.662%", "4.500%") as part
  of the security name. The portfolio WEIGHT is shown in a separate column to
  the right of the name, NOT the coupon rate embedded in the name itself.
- aum_myr must be absolute MYR: "MYR 1,234 million" -> 1234000000,
  "RM 500 juta" -> 500000000.
- Search every page image for AUM if it is not on the same page as holdings.
- Holdings table may be labelled: "Top Holdings", "Top 5 Investments",
  "Portfolio Holdings", "Top 10 Holdings" (take first 5), etc.
- Fund name may appear in the header, footer, or title area of any page.
"""


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def is_text_pdf(pdf_path: str) -> bool:
    """Return True when the PDF contains selectable (non-scanned) text."""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages[:5]:
                if len((page.extract_text() or "").strip()) > 80:
                    return True
        return False
    except Exception:
        return False


def extract_fund_data(pdf_path: str) -> dict:
    """
    Extract fund holdings from a PDF factsheet.

    Uses the text path for digital PDFs, the Gemini Vision OCR path for
    scanned images. Applies a failsafe validator before returning.

    Returns:
        Normalised dict: {fund_name, aum_myr, holdings, source_file}

    Raises:
        ValueError          : No JSON found, or failsafe validation failed.
        json.JSONDecodeError: JSON found but malformed.
        Exception           : Any unrecoverable API or file error.
    """
    if is_text_pdf(pdf_path):
        raw_json = _extract_via_text(pdf_path)
    else:
        print("  [INFO] Scanned PDF detected -- using Gemini Vision OCR...")
        raw_json = _extract_via_vision(pdf_path)

    match = re.search(r"\{[\s\S]*\}", raw_json)
    if not match:
        raise ValueError(
            f"No JSON object found in Gemini response for {Path(pdf_path).name}.\n"
            f"Response preview: {raw_json[:400]}"
        )

    data = json.loads(match.group())
    result = _normalise(data, pdf_path)
    _validate(result, pdf_path)
    return result


# ---------------------------------------------------------------------------
# Gemini call wrapper with exponential backoff
# ---------------------------------------------------------------------------

_RETRY_STATUSES = {"UNAVAILABLE", "RESOURCE_EXHAUSTED"}
_MAX_RETRIES    = 4
_BACKOFF_BASE   = 5   # seconds — doubles each attempt: 5, 10, 20, 40


def _call_gemini(contents, config) -> str:
    """Call Gemini with automatic retry on transient 503/429 errors."""
    for attempt in range(_MAX_RETRIES + 1):
        try:
            response = client.models.generate_content(
                model=MODEL,
                config=config,
                contents=contents,
            )
            return response.text.strip()
        except Exception as exc:
            msg = str(exc)
            # Retry on known transient statuses (503 UNAVAILABLE, 429 RESOURCE_EXHAUSTED)
            is_transient = any(s in msg for s in _RETRY_STATUSES)
            if is_transient and attempt < _MAX_RETRIES:
                wait = _BACKOFF_BASE * (2 ** attempt)
                print(f"  [WARN] Gemini transient error (attempt {attempt + 1}/{_MAX_RETRIES}): "
                      f"{msg[:120]}... retrying in {wait}s")
                time.sleep(wait)
            else:
                raise


# ---------------------------------------------------------------------------
# Text extraction path — geometry-aware structured text
# ---------------------------------------------------------------------------

def _extract_via_text(pdf_path: str) -> str:
    structured = _build_structured_text(pdf_path)
    config = types.GenerateContentConfig(system_instruction=_SYSTEM)
    return _call_gemini(_TEXT_PROMPT.format(text=structured[:25_000]), config)


def _build_structured_text(pdf_path: str) -> str:
    """
    Convert a PDF to annotated text using a three-strategy cascade.

    Strategy 1 — Table extraction (pdfplumber):
      Tries to find a proper tabular holdings section.  Works for most modern
      factsheets regardless of which fund house produced them.  Auto-detects
      the weight column by counting which column contains the most % values —
      no layout assumptions needed.

    Strategy 2 — Geometry-based word extraction:
      Used when the holdings and an adjacent column (sector allocation, etc.)
      appear as flowing text side by side.  Uses x-coordinate clustering to
      separate the weight column from coupon rates embedded in bond names.

    Both strategies tag portfolio weights as [WEIGHT: X.XX%] so the Gemini
    prompt can read an explicit marker rather than guessing from context.
    """
    # Strategy 1: try structured table detection
    table_text = _try_table_extraction(pdf_path)
    if table_text:
        return table_text

    # Strategy 2: geometry-based word-coordinate extraction
    col_right = _detect_col_right_boundary(pdf_path)
    weight_x  = _detect_weight_x_position(pdf_path, col_right)

    pages_text = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            lines = _annotate_page(page, col_right, weight_x)
            if lines:
                pages_text.append(f"=== PAGE {page_num} ===\n" + "\n".join(lines))

    return "\n\n".join(pages_text)


# ---------------------------------------------------------------------------
# Strategy 1 — table extraction
# ---------------------------------------------------------------------------

def _try_table_extraction(pdf_path: str) -> str | None:
    """
    Scan every page for a pdfplumber-detected table that looks like a holdings
    table.  Returns pre-formatted annotated text on success, None on failure
    (signals the caller to fall back to geometry extraction).

    A table is considered a holdings table if:
      - It has >= 3 rows (header + at least 2 holdings)
      - At least one column contains >= 2 standalone percentage values
    """
    with pdfplumber.open(pdf_path) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            for table in (page.extract_tables() or []):
                result = _parse_holdings_table(table, page_num)
                if result:
                    return result
    return None


def _parse_holdings_table(raw_table: list, page_num: int) -> str | None:
    """
    Given a raw pdfplumber table (list of rows, each a list of cell strings),
    determine whether it is a holdings table and return annotated text.

    Column detection strategy:
      - Weight column  = column with the most standalone % values
      - Name column(s) = all other non-empty columns

    Returns None if the table does not look like a holdings table.
    """
    if not raw_table or len(raw_table) < 3:
        return None

    # Normalise all cells: collapse internal whitespace / newlines
    def _clean(cell) -> str:
        return " ".join(str(cell or "").split())

    rows = [[_clean(c) for c in row] for row in raw_table if row]
    if not rows:
        return None

    num_cols = max(len(r) for r in rows)

    # Count how many % values appear in each column (skip the first/header row)
    pct_counts = [0] * num_cols
    for row in rows[1:]:
        for col_idx, cell in enumerate(row):
            if col_idx < num_cols and _PCT_RE.match(cell):
                pct_counts[col_idx] += 1

    weight_col = max(range(num_cols), key=lambda i: pct_counts[i])
    if pct_counts[weight_col] < 2:
        return None   # not enough % values — probably not a holdings table

    # Build annotated lines: name parts + [WEIGHT: X%]
    lines = [f"=== PAGE {page_num} - HOLDINGS TABLE ==="]
    for row in rows[1:]:
        cells = row + [""] * (num_cols - len(row))   # pad short rows
        name_parts = [
            cells[i] for i in range(num_cols)
            if i != weight_col and cells[i]
        ]
        weight_val = cells[weight_col] if weight_col < len(cells) else ""

        if not name_parts:
            continue

        name = " ".join(name_parts)
        if _PCT_RE.match(weight_val):
            lines.append(f"{name} [WEIGHT: {weight_val}]")
        else:
            lines.append(name)   # weight missing for this row (e.g. a sub-header)

    # Only return if we got at least 2 data rows with weights
    weight_rows = sum(1 for l in lines if "[WEIGHT:" in l)
    return "\n".join(lines) if weight_rows >= 2 else None


def _detect_col_right_boundary(pdf_path: str) -> float | None:
    """
    Find the x-coordinate where the holdings column ends by locating the
    header of any adjacent right-hand column (e.g. "SECTOR ALLOCATION").
    Returns None when no adjacent column is detected (single-column layout).
    """
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            for w in page.extract_words():
                if w["text"].upper() in _RIGHT_COL_HEADERS:
                    return w["x0"] - 5   # stop just before the right column
    return None


def _detect_weight_x_position(pdf_path: str, col_right: float | None) -> float | None:
    """
    Find the x-position of genuine portfolio weight values by clustering
    all percentage-token x-coordinates within the holdings column.

    Portfolio weights are right-aligned in their column, so they all share
    the same (or very similar) x-position. Coupon rates embedded in security
    names appear at various x-positions inline with the name text.

    Returns the most common x-bucket (5pt resolution) if seen >= 2 times,
    otherwise None (fall back to untagged text).
    """
    xs: list[int] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            for w in page.extract_words():
                if not _PCT_RE.match(w["text"]):
                    continue
                if col_right is not None and w["x0"] >= col_right:
                    continue   # this % belongs to the excluded right column
                xs.append(round(w["x0"] / 5) * 5)   # bucket to 5pt

    if not xs:
        return None
    most_common_x, count = Counter(xs).most_common(1)[0]
    return float(most_common_x) if count >= 2 else None


def _annotate_page(page, col_right: float | None, weight_x: float | None) -> list[str]:
    """
    Reconstruct a page's text line-by-line from word coordinates.
    Words in the right-hand adjacent column are excluded.
    Percentage tokens at the detected weight x-position are tagged [WEIGHT: X%].
    """
    words = page.extract_words()
    if col_right is not None:
        words = [w for w in words if w["x0"] < col_right]

    # Group words into lines using a 3-point y-bucket
    lines_map: dict[int, list[dict]] = defaultdict(list)
    for w in words:
        bucket = round(w["top"] / 3) * 3
        lines_map[bucket].append(w)

    result: list[str] = []
    for y in sorted(lines_map):
        line_words = sorted(lines_map[y], key=lambda w: w["x0"])
        parts: list[str] = []
        for w in line_words:
            text = w["text"]
            x0   = w["x0"]
            # Tag as [WEIGHT] if: it's a % token AND sits at the weight column x
            if (weight_x is not None
                    and _PCT_RE.match(text)
                    and abs(round(x0 / 5) * 5 - weight_x) <= 5):
                parts.append(f"[WEIGHT: {text}]")
            else:
                parts.append(text)
        result.append(" ".join(parts))

    return result


# ---------------------------------------------------------------------------
# Vision OCR path
# ---------------------------------------------------------------------------

def _extract_via_vision(pdf_path: str) -> str:
    image_parts = _render_pdf_pages(pdf_path)
    if not image_parts:
        raise ValueError(f"Could not render any pages from {Path(pdf_path).name}")

    config = types.GenerateContentConfig(system_instruction=_SYSTEM)
    return _call_gemini(image_parts + [_VISION_PROMPT], config)


def _render_pdf_pages(pdf_path: str) -> list[types.Part]:
    """Render each PDF page to a PNG and return as Gemini Part objects."""
    parts = []
    doc = fitz.open(pdf_path)
    for page_num in range(min(len(doc), MAX_PAGES)):
        pix = doc[page_num].get_pixmap(matrix=fitz.Matrix(2, 2))  # ~144 DPI
        parts.append(types.Part.from_bytes(data=pix.tobytes("png"), mime_type="image/png"))
    doc.close()
    return parts


# ---------------------------------------------------------------------------
# Normalisation
# ---------------------------------------------------------------------------

def _normalise(raw: dict, source_path: str) -> dict:
    holdings = []
    for entry in raw.get("holdings", [])[:5]:
        name = str(entry.get("name") or "Unknown").strip()
        if not name or name.lower() in ("null", "none", ""):
            continue

        weight = float(entry.get("weight_pct") or 0)
        # Defensive: model may return 8.5 instead of 0.085 despite instructions
        if weight > 1.5:
            weight /= 100.0

        holdings.append({
            "rank":       int(entry.get("rank") or len(holdings) + 1),
            "name":       name,
            "weight_pct": round(weight, 6),
        })

    aum_raw = raw.get("aum_myr")
    try:
        aum = float(aum_raw) if aum_raw is not None else None
    except (TypeError, ValueError):
        aum = None

    return {
        "fund_name":   str(raw.get("fund_name") or Path(source_path).stem).strip(),
        "aum_myr":     aum,
        "holdings":    holdings,
        "source_file": Path(source_path).name,
    }


# ---------------------------------------------------------------------------
# Failsafe validator
# ---------------------------------------------------------------------------

def _validate(data: dict, source_path: str) -> None:
    """
    Raise ValueError if the extracted data looks unreasonable.
    Catches hallucinated or garbled model output before it reaches the
    Excel writer.
    """
    issues = []
    fname  = Path(source_path).name

    fund_name = data.get("fund_name", "")
    if not fund_name or len(fund_name) < 3:
        issues.append(f"fund_name missing or too short: '{fund_name}'")

    holdings = data.get("holdings", [])
    if not holdings:
        issues.append("no holdings extracted")
    else:
        for h in holdings:
            w = h.get("weight_pct", 0)
            n = h.get("name", "")
            if w <= 0:
                issues.append(f"'{n}' has zero or negative weight ({w})")
            if w > 1.0:
                issues.append(f"'{n}' weight exceeds 100% ({w:.2%}) -- normalisation may have failed")
            if not n or n.lower() in ("unknown", "null", "n/a", "none", ""):
                issues.append(f"invalid holding name: '{n}'")

        total = sum(h.get("weight_pct", 0) for h in holdings)
        if total < 0.005:
            issues.append(f"total weight suspiciously low ({total:.2%}) -- possible extraction failure")
        if total > 1.05:
            issues.append(f"total weight exceeds 105% ({total:.2%}) -- data likely wrong")

    aum = data.get("aum_myr")
    if aum is not None and aum < 500_000:
        issues.append(f"AUM MYR {aum:,.0f} implausibly small for a Malaysian unit trust")

    if issues:
        raise ValueError(
            f"Failsafe triggered for {fname}:\n"
            + "\n".join(f"  - {i}" for i in issues)
            + "\n  Check the PDF manually or re-run to retry."
        )
