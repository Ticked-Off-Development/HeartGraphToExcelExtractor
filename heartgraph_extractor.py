"""
HeartGraph Screenshot → Excel Extractor

Reads HeartGraph Premium screenshots and extracts heart rate zone data
into an Excel spreadsheet matching Carol's HRM Daily format.

USAGE:
    python heartgraph_extractor.py <screenshot_folder> [output.xlsx]

SCREENSHOT NAMING:
    - Files can be named anything (.png, .jpg, .jpeg)
    - The script reads the date from the screenshot header (e.g., "20 Feb 22:46")
    - Two screenshots per day: one with zone times, one with summary stats
    - Screenshots from the same date are automatically paired

FOLDER STRUCTURE (year-based):
    Because the screenshot header omits the year, images should be placed in
    year-named subfolders so the correct year is used automatically:

        screenshots/
            2025/   ← images taken in 2025
            2026/   ← images taken in 2026

    The script can also be pointed directly at a year folder:
        python heartgraph_extractor.py screenshots/2026

DATE OFFSET:
    - Since tracking starts at 10:45 PM, a screenshot dated "20 Feb"
      corresponds to February 21 in the spreadsheet (next day).

OUTPUT COLUMNS:
    A: Date | B: red (Zone 5) | C: orange (Zone 4) | D: yellow (Zone 3)
    E: green (Zone 2) | F: blue (Zone 1) | G: Max HR | H: Mean 24hr HR
"""

import pytesseract
from PIL import Image
import re
import os
import sys
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# On Windows, Tesseract is typically installed to a fixed location.
# Set the path automatically if it exists so users don't need to add it to PATH manually.
_win_tesseract = Path(r'C:\Program Files\Tesseract-OCR\tesseract.exe')
if sys.platform == 'win32' and _win_tesseract.exists():
    pytesseract.pytesseract.tesseract_cmd = str(_win_tesseract)

# Set to True via --debug flag to print raw OCR text for every crop step.
_DEBUG = False


def _check_tesseract():
    """Verify Tesseract is available and print a helpful message if not."""
    try:
        pytesseract.get_tesseract_version()
    except pytesseract.TesseractNotFoundError:
        print("ERROR: Tesseract OCR is not installed or cannot be found.")
        print()
        print("Install it from: https://github.com/UB-Mannheim/tesseract/wiki")
        print("  (choose the Windows 64-bit installer)")
        print()
        print("After installing, either:")
        print("  • Restart this terminal so PATH is updated, or")
        print("  • Install to the default location:")
        print("    C:\\Program Files\\Tesseract-OCR\\  (detected automatically)")
        sys.exit(1)


def extract_text(image_path):
    """Extract text from a screenshot using OCR."""
    img = Image.open(image_path)
    return pytesseract.image_to_string(img)


def _ocr_crop(image_path, top_frac, bottom_frac, binarize=True, left_frac=0.0, threshold=160):
    """OCR a rectangular region of the image.

    top_frac / bottom_frac: vertical bounds (0 → 1, fraction of image height).
    left_frac: left edge (0 → 1, fraction of image width); right edge is always
        the full image width.  Defaults to 0 (full width).  Pass e.g. 0.60 to
        restrict to the rightmost 40 % — useful for isolating the time column of
        the zone table without ⓘ icon interference.

    binarize=True (default): converts to greyscale then applies a fixed
        threshold (luminance > threshold → white, default 160).  Works well
        when the text sits on a uniform teal grid background (luminance ≳ 190).

    binarize=False: passes raw greyscale to Tesseract and lets it use its own
        adaptive (Otsu) thresholding.  Better when text sits on coloured zone
        bands whose luminance varies widely (red ≈ 120, blue ≈ 130, teal ≈ 195)
        — a fixed threshold turns those bands solid black and masks the text.
    """
    img = Image.open(image_path)
    crop = img.crop((
        int(img.width * left_frac),
        int(img.height * top_frac),
        img.width,
        int(img.height * bottom_frac),
    ))
    gray = crop.convert('L')
    if binarize:
        gray = gray.point(lambda x: 255 if x > threshold else 0)
    return pytesseract.image_to_string(gray)


def extract_session(image_path, year=None):
    """Read the session start from the screenshot header, e.g. "20 Feb 22:46".

    Returns (tracking_date, start_label).  The start label identifies one
    HeartGraph recording, so two screenshots of the same recording can be
    recognised as copies instead of being added together.  Returns
    (None, None) if no date can be read.

    year - if provided, use this year; otherwise fall back to the current
           calendar year (legacy flat-folder behaviour).
    """
    img = Image.open(image_path)
    header = img.crop((0, 0, img.width, int(img.height * 0.12)))
    header_text = pytesseract.image_to_string(header)

    # Fall back to full image if header crop yields nothing useful
    full_text = pytesseract.image_to_string(img)

    date_pattern = r'(\d{1,2})\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+(\d{1,2}):(\d{2})'

    # Try header crop first, then full image
    match = re.search(date_pattern, header_text, re.IGNORECASE)
    if not match:
        match = re.search(date_pattern, full_text, re.IGNORECASE)

    if not match:
        print(f"    Header OCR output: {repr(header_text.strip())}")

    if match:
        day = int(match.group(1))
        month_str = match.group(2)
        hour = int(match.group(3))
        month_map = {
            'jan': 1, 'feb': 2, 'mar': 3, 'apr': 4, 'may': 5, 'jun': 6,
            'jul': 7, 'aug': 8, 'sep': 9, 'oct': 10, 'nov': 11, 'dec': 12,
        }
        month = month_map[month_str.lower()]
        if year is None:
            year = datetime.now().year

        screenshot_date = datetime(year, month, day)

        # Only add +1 day for evening sessions (started at ~10:45 PM).
        # If the session started during the day (e.g., 12:56), the date
        # on the screenshot is already the correct tracking date.
        if hour >= 20:
            actual_date = screenshot_date + timedelta(days=1)
        else:
            actual_date = screenshot_date
        start_label = f"{day:02d} {month_str.title()} {hour:02d}:{match.group(4)}"
        return actual_date, start_label

    return None, None


def extract_date(image_path, year=None):
    """Return only the tracking date for a screenshot (see extract_session)."""
    return extract_session(image_path, year=year)[0]


def _year_from_name(name):
    """Return the year as int if name is a 4-digit year string (19xx or 20xx), else None."""
    m = re.fullmatch(r'((?:19|20)\d{2})', name)
    return int(m.group(1)) if m else None


def extract_zones(text, quiet=False):
    """Extract zone times from the zones screenshot.

    Zones in HeartGraph:
        Zone 5 (red)    → highest HR
        Zone 4 (orange)
        Zone 3 (yellow)
        Zone 2 (green)
        Zone 1 (blue)   → lowest HR

    Returns dict with keys: zone5, zone4, zone3, zone2, zone1
    """
    zones = {}
    lines = text.split('\n')

    def _plausible(t):
        """Return True if t is a plausible zone duration.

        Rejects H:MM:SS times where H > 23.  A 24-hour HeartGraph session
        cannot have more than 23 h 59 min in any single zone.  H > 23 arises
        when the ⓘ info icon is OCR'd as a digit and fused with the leading
        digit of the hour (e.g. ⓘ + "11:08:35" → "41:08:35").
        """
        parts = t.split(':')
        if len(parts) == 3:
            if int(parts[0]) > 23:
                return False
            # Allow SS=60: HeartWatch occasionally displays 60 seconds due to
            # rounding (e.g. "21:09:60").  The excel-serial conversion handles
            # it correctly (same total seconds as 21:10:00).
            if int(parts[1]) > 59 or int(parts[2]) > 60:
                return False
        elif len(parts) == 2:
            if int(parts[1]) > 59:
                return False
        return True

    zone_data = []
    for line in lines:
        line = line.strip()
        if not line:
            continue

        # Strategy 1: line has percentage AND time (e.g., "0.3% 4:48" or "85.1% 12:03:22")
        # Also allow '°' which OCR sometimes substitutes for '%'
        #
        # The [©il]? prefix absorbs the ⓘ info icon when it is OCR'd as a
        # letter ('i', 'l') or copyright symbol ('©') and fused directly with
        # the leading digit of the time, producing e.g. "88.2% i21:09:60".
        # The existing (?:.*?\s+)? handles ⓘ when a space follows it ("© ");
        # [©il]? handles the no-space fused case.
        match = re.search(
            r'(\d{1,3}\.?\d*)\s*[%°]\s+(?:.*?\s+)?[©il]?(\d{1,2}:\d{2}(?::\d{2})?)', line
        )
        if match and _plausible(match.group(2)):
            zone_data.append(match.group(2))
            continue

        # Strategy 2: line contains no letters and ends with a time (H:MM:SS or M:SS).
        # Handles OCR-dropped '%' (e.g. "0.3 4:17") and bare time-only lines.
        #
        # The previous pattern '^[^a-zA-Z]*(\d{1,2}:\d{2}...)' had a backtracking
        # bug: the greedy [^a-zA-Z]* consumed leading digits (e.g. the "1" in
        # "10:12" or "22:3" in "22:38:39"), leaving a shorter tail ("0:12", "8:39")
        # for the capture group.  Fix: check for letters separately, then use a
        # plain end-anchored search so re finds the time from the leftmost digit.
        #
        # Whole-hour clock times (e.g. "3:00", "7:00") are x-axis labels on the
        # heart-rate graph and must be excluded to avoid contaminating zone data.
        # However, the exclusion is conditional: if we have not yet collected all
        # 5 zone times, a "N:00" value may be a legitimate short zone time (e.g.
        # Zone 5 = "2:00" meaning 2 minutes exactly).  Only skip "N:00" once
        # 5 zone times are already in hand — by then, any further "N:00" must be
        # a clock label appearing further down in the OCR (graph x-axis area).
        if not re.search(r'[a-zA-Z]', line):
            m2 = re.search(r'(\d{1,2}:\d{2}(?::\d{2})?)\s*$', line)
            if m2 and _plausible(m2.group(1)):
                t = m2.group(1)
                if re.match(r'^[1-9]\d?:00$', t) and len(zone_data) >= 5:
                    continue  # x-axis clock label; all zones already found
                zone_data.append(t)
                continue

        # Strategy 2b: ⓘ info icon OCR'd as a single non-digit character and
        # fused at the start of an otherwise bare time-only line.  The icon is
        # a circled 'i' that Tesseract may render as 'i', 'l', '©', 'o', 'e',
        # or other glyphs depending on font and binarisation — the original
        # [©il] class missed variants like 'o' (e.g. "o15:32:20"), causing
        # Zone 1 to be dropped when the ⓘ sits adjacent to its time value.
        # Accepting any single non-digit, non-whitespace leading character is
        # safe: in this context only the ⓘ icon can appear before a bare time.
        m2b = re.search(r'^[^\d\s](\d{1,2}:\d{2}(?::\d{2})?)\s*$', line)
        if m2b and _plausible(m2b.group(1)):
            zone_data.append(m2b.group(1))
            continue

        # Strategy 3: line has a zone marker symbol and a time (M:SS or H:MM:SS)
        match = re.search(r'[©@®⑤④③②①\(\)]\s*.*?(\d{1,2}:\d{2}(?::\d{2})?)\s*$', line)
        if match and _plausible(match.group(1)):
            zone_data.append(match.group(1))
            continue

    if len(zone_data) >= 5:
        # Take the first 5 matches - zones are listed top-to-bottom: 5, 4, 3, 2, 1
        zones['zone5'] = zone_data[0]
        zones['zone4'] = zone_data[1]
        zones['zone3'] = zone_data[2]
        zones['zone2'] = zone_data[3]
        zones['zone1'] = zone_data[4]
    elif len(zone_data) > 0 and not quiet:
        # Partial extraction - log what we got for debugging
        print(f"    ⚠ Only found {len(zone_data)} zone values: {zone_data}")

    return zones


_ZONE_KEYS = ['zone5', 'zone4', 'zone3', 'zone2', 'zone1']


def _try_stitch_zones(d1, d2):
    """Attempt to stitch two partial zone dicts into a complete 5-zone dict.

    When one crop misses Zone 5 (e.g. "5:00" filtered as a clock hour before
    the N:00 guard was tightened) and a second crop misses Zone 1 (e.g. the
    ⓘ icon garbles the last row), the two partial ordered lists share a
    3-value overlap that reveals the offset and allows them to be merged:

        d1 values: [Z4, Z3, Z2, Z1]       ← missing Zone 5 at position 0
        d2 values: [Z5, Z4, Z3, Z2]       ← missing Zone 1 at position 4
        overlap  : [Z4, Z3, Z2] (last 3 of d2 == first 3 of d1)
        merged   : [Z5, Z4, Z3, Z2, Z1]  ✓

    Only the common 1-step-offset case (one zone missing at either end) is
    handled; a missing middle zone cannot be recovered this way.  Returns a
    complete zone dict on success, or None if no valid stitching is found.
    """
    r1 = [d1[k] for k in _ZONE_KEYS if k in d1]
    r2 = [d2[k] for k in _ZONE_KEYS if k in d2]
    for a, b in [(r1, r2), (r2, r1)]:
        overlap = len(b) - 1
        if overlap > 0 and len(a) >= overlap and a[:overlap] == b[1:]:
            merged = [b[0]] + a
            if len(merged) == 5:
                return dict(zip(_ZONE_KEYS, merged))
    return None


def _find_hr_ranges(text):
    """Return plausible heart-rate range pairs (lo, hi) found in text.

    The dash may be surrounded only by spaces/tabs, so a pair never spans a
    line break (the real "41 - 91" is always on one line).  Pairs are kept
    only when 20 <= lo < hi <= 220, which rejects inverted junk such as
    "64 - 41" built from garbled Duration digits.  The floor is 20, not 30,
    because overnight recordings can log a minimum in the high 20s.
    """
    pairs = []
    for m in re.finditer(r'(\d{2,3})[ \t]*[-–—][ \t]*(\d{2,3})', text):
        lo, hi = int(m.group(1)), int(m.group(2))
        if 20 <= lo < hi <= 220:
            pairs.append((lo, hi))
    return pairs


def extract_summary(text, stats_only=False):
    """Extract summary stats from the summary screenshot.

    stats_only - set True when text comes from a crop that holds only the
        stats and no graph.  A max HR below 60 (possible in a short recording)
        is then accepted; otherwise it is skipped, and a later fallback could
        pick up a graph axis label such as 95 instead.

    Looks for:
        - Heart rate range: XX - YYY (max HR = YYY, min HR = XX)
        - Mean heart rate: XX.X
    """
    summary = {}
    # min_hr is the lower bound of the recorded heart-rate range.  When
    # available (Format 1 only) it is used as a floor for mean_hr so that
    # Duration time components (e.g. the "32" seconds in "23:59:32") cannot
    # be accepted as mean HR — they are always below the session minimum HR.
    min_hr = None

    # Format 1: "Heart rate range: 44 - 85" (newer) → max HR = 85
    # Forward search handles labels-before-values OCR column order.
    # re.DOTALL + non-greedy .*? bridges the gap when Tesseract emits all
    # labels first and all values second in a two-column layout.
    #
    # Range pairs come from _find_hr_ranges, which only matches a pair that
    # sits on one line and where lo < hi.  A newline-crossing pattern once
    # matched "64\n- 41" (garbled Duration digits + stray dash + real min HR)
    # ahead of the true "41-91", giving max_hr = 41.
    label_m = re.search(r'(?:Heart\s+rate\s+range|rate\s+range)', text, re.IGNORECASE)
    if label_m:
        pairs = _find_hr_ranges(text[label_m.end():])
        if pairs:
            min_hr, summary['max_hr'] = pairs[0]

    # Backward search for Format 1 (values-before-labels column order):
    # Tesseract sometimes reads the right column (values) before the left
    # column (labels), so "46 - 109" appears *before* "Heart rate range:" in
    # the OCR text and the forward search above finds nothing after the label.
    # Look for the range pair "XX - YYY" in the text that precedes the label.
    if 'max_hr' not in summary and label_m:
        # Use the LAST pair before the label — the first may be an unrelated
        # number pair from graph axis labels earlier in the OCR text; the
        # true HR range sits immediately before the label.
        pairs = _find_hr_ranges(text[:label_m.start()])
        if pairs:
            min_hr, summary['max_hr'] = pairs[-1]

    # Format 2: "Maximum heart rate: YYY" (older) → max HR = YYY
    #
    # Uses the same DOTALL + range-check approach as Format 1 to handle all
    # three OCR column orderings:
    #   single-line    "Maximum heart rate: 75\n..."
    #   labels-first   "Maximum heart rate:\nMean heart rate:\n...\n75\n55.8"
    #   values-first   "75\n55.8\n...\nMaximum heart rate:\nMean heart rate:"
    #
    # For labels-first, [:\s]+(\d+) stopped at the 'M' of "Mean" and failed.
    # DOTALL lets .*? cross line-boundaries; taking the first \d{2,3} in the
    # plausible HR range [60–220] skips Duration time components (4, 24, 06)
    # that all fall below 60.
    if 'max_hr' not in summary:
        label_m = re.search(
            r'(?:Maximum\s+heart\s+rate|Max\w*\s+heart\s+rate)',
            text,
            re.IGNORECASE,
        )
        if label_m:
            # Forward: scan text after the label
            after = text[label_m.end():]
            if stats_only:
                # Drop the duration and the mean HR so only whole numbers are left.
                after = re.sub(r'\d{1,2}:\d{2}(?::\d{2})?|\d+[.,]\d+', ' ', after)
            lowest = 30 if stats_only else 60
            for n in re.findall(r'\b(\d{2,3})\b', after):
                if lowest <= int(n) <= 220:
                    summary['max_hr'] = int(n)
                    break

    # Backward search for Format 2 (values-before-labels column order):
    # max HR integer sits before the label; take the first plausible value.
    if 'max_hr' not in summary:
        label_m = re.search(
            r'(?:Maximum\s+heart\s+rate|Max\w*\s+heart\s+rate)',
            text,
            re.IGNORECASE,
        )
        if label_m:
            integers = [int(n) for n in re.findall(r'\b(\d{2,3})\b', text[:label_m.start()])]
            candidates = [v for v in integers if 60 <= v <= 220]
            if candidates:
                summary['max_hr'] = candidates[0]

    # Mean heart rate — four strategies in priority order.
    #
    # Every strategy applies three guards:
    #   • val >= min_hr: mean HR cannot be below the session minimum HR
    #     (physiological law; only applied when min_hr was extracted from the
    #     "Heart rate range: XX – YY" pair).  This is the primary defence
    #     against Duration time components — e.g. the "32" seconds in
    #     "23:59:32" — being accepted as mean HR when the colon separators are
    #     lost to binarisation and the time-stripping regex cannot match them.
    #   • val < max_hr: mean HR must be strictly less than max HR.
    #   • [30–200]: sanity bounds.
    match = re.search(
        r'Mean\s+heart.*?(\d+[.,]\d+)',
        text,
        re.IGNORECASE | re.DOTALL,
    )
    if match:
        val = float(match.group(1).replace(',', '.'))
        if (30 <= val <= 200
                and (min_hr is None or val >= min_hr)
                and ('max_hr' not in summary or val < summary['max_hr'])):
            summary['mean_hr'] = val

    # Strategy 2 (values-before-labels): Tesseract read the right column
    # first, so "59.7" sits before "Mean heart rate:" in the OCR text and
    # the forward search above misses it.  Take the last decimal in the
    # text that precedes the label and is a plausible HR (30–200 bpm).
    if 'mean_hr' not in summary:
        label_m = re.search(r'Mean\s+heart', text, re.IGNORECASE)
        if label_m:
            floats = re.findall(r'\b(\d+[.,]\d+)\b', text[:label_m.start()])
            if floats:
                val = float(floats[-1].replace(',', '.'))
                if (30 <= val <= 200
                        and (min_hr is None or val >= min_hr)
                        and ('max_hr' not in summary or val < summary['max_hr'])):
                    summary['mean_hr'] = val

    # Strategy 3 (decimal dropped, label-first): OCR lost the decimal separator
    # (e.g. "59.7" → "59").  Accept a 2–3 digit whole number on the same OCR
    # line as "Mean heart rate:" that falls in a plausible HR range.
    if 'mean_hr' not in summary:
        match = re.search(
            r'Mean\s+heart\s+rate\s*:?\s*(\d{2,3})\b',
            text,
            re.IGNORECASE,
        )
        if match:
            val = int(match.group(1))
            if (30 <= val <= 200
                    and (min_hr is None or val >= min_hr)
                    and ('max_hr' not in summary or val < summary['max_hr'])):
                summary['mean_hr'] = float(val)

    # Strategy 4 (decimal dropped, values-before-labels): Tesseract read the
    # right column first AND dropped the decimal point, so the integer mean HR
    # sits before the "Mean heart rate:" label and strategies 1–3 all miss it.
    # Take the last plausible integer in the text preceding the label.
    #
    # Exclude HR-range bounds: in a values-first layout the range "48 - 95"
    # also appears before the label.  Excluding only max_hr left the min bound
    # (48) as the last candidate, producing mean_hr == min_hr.  Instead, detect
    # every lo–hi pair in the prefix and exclude both numbers from candidates.
    #
    # Also strip time-format strings (e.g. Duration "23:59:31") before scanning
    # for integer candidates.  Without this, the seconds component "31" in
    # "23:59:31" is the last plausible integer when the actual mean HR decimal
    # ("55.5") is completely lost to binarisation, yielding mean_hr == 31 instead
    # of the correct 55.5.  The time sub-pattern \d{1,2}:\d{2}(?::\d{2})? removes
    # the whole H:MM:SS / M:SS token so none of its digit groups remain as
    # candidates; any standalone mean-HR integer (e.g. "55" from a garbled
    # "55.5" on a separate line) is unaffected.
    if 'mean_hr' not in summary:
        label_m = re.search(r'Mean\s+heart', text, re.IGNORECASE)
        if label_m:
            prefix = text[:label_m.start()]
            range_values = set()
            for lo, hi in re.findall(r'\b(\d{2,3})\s*[-\u2013\u2014]\s*(\d{2,3})\b', prefix):
                range_values.add(int(lo))
                range_values.add(int(hi))
            prefix_no_time = re.sub(r'\d{1,2}:\d{2}(?::\d{2})?', '', prefix)
            integers = [int(n) for n in re.findall(r'\b(\d{2,3})\b', prefix_no_time)]
            candidates = [v for v in integers
                          if 30 <= v <= 200 and v not in range_values
                          and (min_hr is None or v >= min_hr)
                          and ('max_hr' not in summary or v < summary['max_hr'])]
            if candidates:
                summary['mean_hr'] = float(candidates[-1])

    return summary


def _mean_hr_tentative(summary):
    """Return True if mean_hr was found by an integer-only fallback strategy.

    Strategies 1 and 2 require a decimal separator in the OCR text and always
    produce a value with a non-zero fractional part (e.g. 56.8).  Strategies
    3 and 4 capture bare integers and store them as floats (e.g. 113.0, 53.0).

    When mean_hr has no fractional part it likely came from Strategy 3 or 4
    and may be a graph Y-axis label rather than the true mean HR.  In that
    case the non-binarised top strip (Step 1b) — which excludes the graph
    area — should be tried and, if it finds a decimal value, used instead.

    Note: a genuine mean HR of exactly N.0 will also trigger this check, but
    that is harmless: Step 1b will simply confirm the same value or improve it.
    """
    val = summary.get('mean_hr')
    return val is not None and val == float(int(val))


def _drop_invalid_mean(summary):
    """Remove mean_hr when it is >= max_hr (physiologically impossible).

    This guards against a cascade-merge artefact: the narrow binarised crop
    may lose the dash in "40 - 90" (producing "40 90"), so Strategy 4's
    range-exclusion regex never adds 90 to range_values.  If max_hr is also
    absent from that crop's local dict (because the "Heart rate range:" label
    itself was garbled), the guard inside extract_summary passes and 90 is
    stored as mean_hr.  A subsequent cascade step then finds max_hr = 90 and
    merges it in, yielding mean_hr == max_hr — an impossible result.

    Calling this after every cascade merge evicts the bad value before
    len(summary) reaches 2, allowing the cascade to continue and recover the
    correct mean HR from a better source (e.g. the non-binarised top strip).
    """
    if ('mean_hr' in summary and 'max_hr' in summary
            and summary['mean_hr'] >= summary['max_hr']):
        del summary['mean_hr']


# Binarisation levels used to read the stats strip and the zone table.  None
# means "no binarisation" (Tesseract picks its own threshold).
#
# 160 is deliberately NOT here.  At 160 the teal grid lines behind the text
# survive and close up the open side of a 5, so "53.8" is read as "83.8" and
# "56.5" as "66.5".  Those values are below the day's max HR, so no range
# guard can reject them.  At 130-150 the grid disappears and only text is left.
_READ_THRESHOLDS = (130, 140, 150, None)


def extract_duration(text):
    """Return the session duration in seconds, or None if it can't be read."""
    m = re.search(r'\b(\d{1,2}):(\d{2}):(\d{2})\b', text)
    if not m:
        return None
    h, mins, secs = (int(g) for g in m.groups())
    if mins > 59 or secs > 60:
        return None
    return h * 3600 + mins * 60 + secs


def _vote(values):
    """Return (winner, alternatives) for a list of independent OCR reads.

    alternatives holds every other value that was read, most common first.
    It is empty when all the reads agree.
    """
    ranked = [v for v, _ in Counter(values).most_common()]
    return ranked[0], ranked[1:]


def read_summary(image_path):
    """Read the summary stats several ways and keep the majority answer.

    Returns a dict with any of max_hr, mean_hr and duration, plus
    'mean_alternatives' (other mean HR values that were read) and 'mean_reads'
    (how many reads found a mean HR).
    """
    reads = []
    for threshold in _READ_THRESHOLDS:
        text = _ocr_crop(image_path, 0.06, 0.22,
                         binarize=threshold is not None,
                         threshold=threshold or 160)
        result = extract_summary(text, stats_only=True)
        _drop_invalid_mean(result)
        duration = extract_duration(text)
        if duration:
            result['duration'] = duration
        reads.append(result)
        if _DEBUG:
            print(f"    [DEBUG] read @{threshold} → {result}\n      text: {repr(text[:300])}")

    summary = {}
    for key in ('max_hr', 'duration'):
        values = [r[key] for r in reads if key in r]
        if values:
            summary[key] = _vote(values)[0]

    means = [r['mean_hr'] for r in reads if 'mean_hr' in r]
    # A whole number usually means the decimal point was lost, so only use
    # those when no read found a decimal.
    decimals = [v for v in means if v != int(v)]
    means = decimals or means
    if means:
        summary['mean_hr'], summary['mean_alternatives'] = _vote(means)
        summary['mean_reads'] = len(means)
    _drop_invalid_mean(summary)
    return summary


def read_zone_tables(image_path):
    """Return every complete 5-zone table found by the clean reads."""
    tables = []
    for threshold in _READ_THRESHOLDS:
        for left_frac in (0.0, 0.74):
            text = _ocr_crop(image_path, 0.06, 0.30,
                             binarize=threshold is not None,
                             threshold=threshold or 160,
                             left_frac=left_frac)
            zones = extract_zones(text, quiet=True)
            if len(zones) == 5:
                tables.append(zones)
    return tables


def classify_screenshot(text):
    """Determine if a screenshot is a 'zones' or 'summary' type."""
    # --- Summary indicators checked first (unambiguous; absent from zones screens) ---
    if re.search(r'\bDuration\b', text, re.IGNORECASE):
        return 'summary'
    if re.search(r'Heart\s+rate\s+range', text, re.IGNORECASE):
        return 'summary'
    if re.search(r'Maximum\s+heart\s+rate', text, re.IGNORECASE):
        return 'summary'
    if re.search(r'Mean\s+heart', text, re.IGNORECASE):
        return 'summary'

    # --- Zones indicators ---
    # "Zones" (plural) is the page title — unique to the zones screen.
    if re.search(r'\bZones\b', text, re.IGNORECASE):
        return 'zones'
    # "Zone" and "Time" on the same line (compact layout)
    if re.search(r'Zone\s+Time', text, re.IGNORECASE):
        return 'zones'
    # "Zone" and "Time" column headers OCR'd onto separate lines.  Full-image
    # OCR sometimes emits "Zone" before the y-axis labels and "Time" after the
    # x-axis labels, while dropping every '%' and circled zone number — none
    # of the rules below can then match.  Summary screens contain neither word.
    if (re.search(r'\bZone\b', text, re.IGNORECASE)
            and re.search(r'\bTime\b', text, re.IGNORECASE)):
        return 'zones'
    # Circled zone-number characters (⑤④③②①) are unique to the zones table
    if re.search(r'[⑤④③②①]', text):
        return 'zones'
    # "Zone" header present + percentages (OCR split "Zone" / "Time" onto separate lines,
    # and also tolerate '°' which OCR sometimes substitutes for '%')
    pct_count = text.count('%') + text.count('°')
    if re.search(r'\bZone\b', text, re.IGNORECASE) and pct_count >= 3:
        return 'zones'
    # Fallback percentage count (tolerate '°' for '%')
    if pct_count >= 4:
        return 'zones'
    # "Set Reference" / "Zoom" footer buttons appear on both zones and summary screens.
    # All summary keywords have already been checked above, so reaching here means
    # this is almost certainly a zones screen.
    if re.search(r'Set\s+Reference', text, re.IGNORECASE):
        return 'zones'
    if re.search(r'\bZoom\b', text) and re.search(r'\bZone\b', text, re.IGNORECASE):
        return 'zones'
    return 'unknown'


def normalize_time(time_str):
    """Ensure time is in H:MM:SS format for the spreadsheet."""
    parts = time_str.split(':')
    if len(parts) == 2:
        # M:SS → 0:MM:SS
        return f"0:{parts[0].zfill(2)}:{parts[1].zfill(2)}"
    elif len(parts) == 3:
        return f"{parts[0]}:{parts[1].zfill(2)}:{parts[2].zfill(2)}"
    return time_str


def _time_str_to_excel_serial(time_str):
    """Convert a H:MM:SS string to an Excel time serial number (fraction of a day).

    Excel stores times as fractions of 24 hours (e.g. 6 hours = 0.25).
    Writing the numeric value instead of a string lets Excel treat the cell
    as a true duration without the user having to press Enter to re-evaluate.
    """
    parts = time_str.split(':')
    try:
        if len(parts) == 3:
            total_seconds = int(parts[0]) * 3600 + int(parts[1]) * 60 + int(parts[2])
        elif len(parts) == 2:
            total_seconds = int(parts[0]) * 60 + int(parts[1])
        else:
            return None
    except ValueError:
        return None
    return total_seconds / 86400


def _zone_seconds(zones):
    """Total seconds across a zone dict."""
    return sum(time_to_seconds(t) for t in zones.values())


def _pick_zone_table(tables, duration=None):
    """Choose the zone table to trust from several OCR reads.

    The five zone times add up to the session duration, so when the duration
    is known, the table whose total is closest to it wins (ties go to the most
    common read).  Without a duration, the most common read wins.
    """
    ranked = [dict(t) for t, _ in
              Counter(tuple(sorted(t.items())) for t in tables).most_common()]
    if duration:
        # sorted() is stable, so equally close tables stay in vote order.
        ranked = sorted(ranked, key=lambda t: abs(_zone_seconds(t) - duration) // 60)
    return {z: ranked[0][z] for z in _ZONE_KEYS if z in ranked[0]}


def _store_zones(session, zones, tables, filename):
    """Attach a zones screenshot to its session, ignoring repeat copies."""
    if 'zones' in session:
        print(f"  ↺ Same recording as {session['zones_file']}, not added again")
        # A later screenshot of a recording that was still running is longer.
        if _zone_seconds(zones) <= _zone_seconds(session['zones']) + 60:
            return
    session.update(zones=zones, zone_tables=tables, zones_file=filename)


def _store_summary(session, summary, filename):
    """Attach a summary screenshot to its session, ignoring repeat copies."""
    if 'summary' in session:
        print(f"  ↺ Same recording as {session['summary_file']}, not added again")
        if summary.get('duration', 0) <= session['summary'].get('duration', 0) + 60:
            return
    session.update(summary=summary, summary_file=filename)


def _process_folder(folder, year, image_extensions, daily_data):
    """Process all images in a single folder, appending results to daily_data.

    year - int year to use for dates, or None to fall back to current year.
    """
    all_files = sorted(folder.iterdir())
    image_files = sorted([f for f in all_files if f.is_file() and f.suffix.lower() in image_extensions])
    if not image_files:
        print(f"  ⚠ No image files found in: {folder}")
        return

    non_image = [f.name for f in all_files if f.is_file() and f.suffix.lower() not in image_extensions]
    if non_image:
        print(f"  Files found but not matched as images: {non_image}")

    year_label = str(year) if year is not None else "current year"
    print(f"Found {len(image_files)} image files to process (year: {year_label})...")

    for img_path in image_files:
        print(f"\nProcessing: {img_path.name}")

        try:
            text = extract_text(img_path)
            date, start_label = extract_session(img_path, year=year)

            if date is None:
                print(f"  ⚠ Could not extract date, skipping")
                continue

            date_key = date.strftime('%Y-%m-%d')
            screenshot_type = classify_screenshot(text)

            # When full-image OCR can't classify (the large heart-rate graph
            # dominates and buries the small zone-table / stats text), crop
            # just the data region — below the nav bar, above the graph
            # (~8-32 % of image height).  Both the zone table and the summary
            # stats live in that strip, so a single crop covers both types.
            data_region_text = None
            if screenshot_type == 'unknown':
                data_region_text = _ocr_crop(img_path, 0.08, 0.32)
                screenshot_type = classify_screenshot(data_region_text)

            if screenshot_type == 'unknown' and data_region_text is not None:
                # Last-resort: keyword patterns still failed (e.g. "Zone"/"Time"
                # garbled by the grid).  Count time-format values in the data
                # region: a zones screen has 5 (one per zone row) while a
                # summary screen has at most 1 (Duration).  No x-axis labels
                # appear in this narrow crop so false matches aren't a concern.
                time_matches = re.findall(r'\b\d{1,2}:\d{2}(?::\d{2})?\b', data_region_text)
                if len(time_matches) >= 5:
                    screenshot_type = 'zones'

            # Second fallback: the zone table sits directly on the coloured
            # zone-band graph background.  Binarising at a fixed threshold of
            # 160 turns the coloured bands (red ≈ 120, blue ≈ 130) black and
            # masks the overlaid text.  Re-OCR without binarisation so Tesseract
            # can apply its own adaptive (Otsu) threshold to handle the varying
            # background.  Also widen the crop to start at 4 % so the
            # "Zone"/"Time" column headers at ~7.5 % are not clipped.
            no_binary_text = None
            if screenshot_type == 'unknown':
                no_binary_text = _ocr_crop(img_path, 0.04, 0.32, binarize=False)
                screenshot_type = classify_screenshot(no_binary_text)
                if screenshot_type == 'unknown':
                    time_matches = re.findall(
                        r'\b\d{1,2}:\d{2}(?::\d{2})?\b', no_binary_text
                    )
                    if len(time_matches) >= 3:
                        screenshot_type = 'zones'

            # Third fallback: check the footer strip (88–100 %) for
            # "Set Reference" — a button unique to the zones page that sits
            # *below* the coloured zone bands and is reliably readable.
            if screenshot_type == 'unknown':
                footer_text = _ocr_crop(img_path, 0.88, 1.0)
                if re.search(r'Set\s+Reference', footer_text, re.IGNORECASE):
                    screenshot_type = 'zones'

            # Fourth fallback specifically for zones pages whose zone-row
            # statistics sit in the lower half of the screen (~45–85 % of
            # height), well below the narrow 8–32 % strip.
            zones_region_text = None
            if screenshot_type == 'unknown':
                zones_region_text = _ocr_crop(img_path, 0.45, 0.85)
                screenshot_type = classify_screenshot(zones_region_text)
                if screenshot_type == 'unknown':
                    time_matches = re.findall(
                        r'\b\d{1,2}:\d{2}(?::\d{2})?\b', zones_region_text
                    )
                    if len(time_matches) >= 3:
                        screenshot_type = 'zones'

            # Fifth fallback: OCR only the right-hand time column of the zone
            # table (from 74 % of width, excluding the ⓘ icon and the coloured
            # percentage bars).  On some screenshots every wider crop is
            # garbled by the zone bars and grid, yet this narrow column reads
            # cleanly.  Five time values means a zones screen.
            if screenshot_type == 'unknown':
                time_column_text = _ocr_crop(img_path, 0.04, 0.40, binarize=False, left_frac=0.74)
                time_matches = re.findall(
                    r'\b\d{1,2}:\d{2}(?::\d{2})?\b', time_column_text
                )
                if len(time_matches) >= 5:
                    screenshot_type = 'zones'

            print(f"  Date: {date.strftime('%A, %B %d, %Y')} | "
                  f"Session: {start_label} | Type: {screenshot_type}")

            if date_key not in daily_data:
                daily_data[date_key] = {'date': date, 'sessions': {}}
            session = daily_data[date_key]['sessions'].setdefault(start_label, {})

            if screenshot_type == 'zones':
                # Try every text source we collected and keep the best result.
                # Order: non-binarized crop first (handles coloured zone-band
                # backgrounds), then lower-half crop, then binarized crop.
                # If nothing was collected yet, generate a fresh non-binarized
                # crop now.
                candidate_sources = [
                    s for s in [no_binary_text, zones_region_text, data_region_text]
                    if s is not None
                ]
                if not candidate_sources:
                    # Image was classified from the full frame without generating
                    # any crops.  Try both the top strip (zone table above the
                    # graph) and the lower half (zone table below the graph),
                    # since the layout varies across HeartGraph versions.
                    candidate_sources = [
                        _ocr_crop(img_path, 0.04, 0.32, binarize=False),
                        _ocr_crop(img_path, 0.45, 0.85, binarize=False),
                    ]
                zones = {}
                all_zone_partials = []  # every non-empty partial for stitching
                for src in candidate_sources:
                    candidate = extract_zones(src)
                    if candidate:
                        all_zone_partials.append(candidate)
                    if len(candidate) > len(zones):
                        zones = candidate
                    if len(zones) == 5:
                        break
                if len(zones) < 5:
                    # Right-side-only crop: the ⓘ info icon sits at ~72–74 % of
                    # image width; the time column starts at ~76 %.  Cropping
                    # from 74 % excludes the icon while keeping all five zone
                    # times, preventing OCR from fusing ⓘ with the hour digit
                    # (e.g. ⓘ + "11:08:35" → "41:08:35").  Fall back to a
                    # wider 55 % crop if needed.  Try both vertical extents to
                    # cover zone-table-above and -below layouts.
                    for left_frac in [0.74, 0.55]:
                        for top, bot in [(0.04, 0.40), (0.40, 0.88)]:
                            right_text = _ocr_crop(img_path, top, bot, binarize=False, left_frac=left_frac)
                            candidate = extract_zones(right_text)
                            if candidate:
                                all_zone_partials.append(candidate)
                            if len(candidate) > len(zones):
                                zones = candidate
                            if len(zones) == 5:
                                break
                        if len(zones) == 5:
                            break
                if len(zones) < 5:
                    # Last resort: full-image text.
                    zones_from_full = extract_zones(text)
                    if zones_from_full:
                        all_zone_partials.append(zones_from_full)
                    if len(zones_from_full) > len(zones):
                        zones = zones_from_full
                if len(zones) < 5 and len(all_zone_partials) >= 2:
                    # Stitching: two crops each with 4 zones can be merged when
                    # one is missing Zone 5 (first) and the other Zone 1 (last).
                    # Their shared 3-value middle overlap identifies the offset.
                    for i, d1 in enumerate(all_zone_partials):
                        for d2 in all_zone_partials[i + 1:]:
                            stitched = _try_stitch_zones(d1, d2)
                            if stitched:
                                zones = stitched
                                break
                        if len(zones) == 5:
                            break
                # Add the clean reads.  Which table to trust is decided once
                # the matching summary (and its duration) is known.
                tables = read_zone_tables(img_path)
                if len(zones) == 5:
                    tables.append(zones)
                if tables:
                    zones = _pick_zone_table(tables)
                if zones:
                    _store_zones(session, zones, tables or [zones], img_path.name)
                    print(f"  Zones extracted: {zones}")
                else:
                    print(f"  ⚠ Could not parse zone data")

            elif screenshot_type == 'summary':
                # Majority vote across several clean reads.  The older steps
                # below only run to fill in whatever the vote couldn't find.
                voted = read_summary(img_path)
                summary = {k: voted[k] for k in ('max_hr', 'mean_hr') if k in voted}
                extras = {k: v for k, v in voted.items() if k not in summary}

                # Fallback: binarised data-region crop.
                if len(summary) < 2:
                    if data_region_text is None:
                        data_region_text = _ocr_crop(img_path, 0.08, 0.32)
                    for k, v in extract_summary(data_region_text).items():
                        if k not in summary:
                            summary[k] = v
                    _drop_invalid_mean(summary)
                if _DEBUG and data_region_text is not None:
                    print(f"    [DEBUG] step 0 (0.08-0.32 binarized) → {summary}\n      text: {repr(data_region_text[:300])}")

                # If the narrow crop returned only one of {max_hr, mean_hr},
                # try progressively larger sources and *merge* any new values
                # rather than replacing.  The narrow crop is preferred because
                # the full image includes graph Y-axis numbers that can
                # interfere with extraction even after range-guarding.
                if len(summary) < 2:
                    # Step 1: slightly wider crop — catches stats that sit just
                    # outside the 8-32 % band in some UI layouts.
                    wider = _ocr_crop(img_path, 0.06, 0.38)
                    for k, v in extract_summary(wider).items():
                        if k not in summary:
                            summary[k] = v
                    _drop_invalid_mean(summary)
                    if _DEBUG:
                        print(f"    [DEBUG] step 1 (0.06-0.38 binarized) → {summary}\n      text: {repr(wider[:300])}")

                if len(summary) < 2 or _mean_hr_tentative(summary):
                    # Step 1b: non-binarised tight top strip.  The fixed
                    # binarisation threshold (luminance > 160) sits right on
                    # the edge of the app's teal background (~161 luminance),
                    # so some pixels binarise incorrectly and OCR garbles the
                    # value (e.g. "57.5" → "57 5").  Re-cropping without
                    # binarisation lets Tesseract use its own adaptive Otsu
                    # threshold and typically recovers the decimal correctly.
                    # Capping at 0.22 excludes the heart-rate graph (which
                    # begins at ~22 %) so coloured zone bands don't interfere.
                    #
                    # Also triggered when mean_hr looks tentative (a whole
                    # number with no fractional part, implying Strategy 3 or 4
                    # found an integer rather than a decimal).  A graph Y-axis
                    # label sitting inside the 8–32 % binarised crop (e.g. 113
                    # for a session with max_hr 118) can satisfy all numeric
                    # guards yet still be wrong.  The non-binarised top strip
                    # ends at 22 % and never includes Y-axis labels, so a
                    # decimal it finds (e.g. 56.8) is reliable and replaces the
                    # tentative integer.
                    top_stats = _ocr_crop(img_path, 0.06, 0.22, binarize=False)
                    top_result = extract_summary(top_stats)
                    if _DEBUG:
                        print(f"    [DEBUG] step 1b (0.06-0.22 non-binarized) → {top_result}\n      text: {repr(top_stats[:300])}")
                    for k, v in top_result.items():
                        if k not in summary:
                            summary[k] = v
                        elif (k == 'mean_hr'
                              and _mean_hr_tentative(summary)
                              and not _mean_hr_tentative({'mean_hr': v})):
                            # Step 1b found a decimal mean_hr; replace the
                            # tentative integer that came from a binarised crop
                            # which included part of the graph Y-axis area.
                            summary[k] = v
                    _drop_invalid_mean(summary)

                if len(summary) < 2 or _mean_hr_tentative(summary):
                    # Step 1b-alt: same top strip, binarised at a lower
                    # threshold.  At 160 the grid lines behind the values can
                    # survive binarisation and close up digits (e.g. "53.9" →
                    # "83.9", which then fails the mean < max_hr guard), while
                    # the non-binarised strip may drop the value entirely
                    # ("53.9" → "SS").  A threshold of 140 pushes the teal
                    # grid cleanly to white and leaves only the dark text.
                    low_thr_stats = _ocr_crop(img_path, 0.06, 0.22, threshold=140)
                    low_thr_result = extract_summary(low_thr_stats)
                    if _DEBUG:
                        print(f"    [DEBUG] step 1b-alt (0.06-0.22 binarized @140) → {low_thr_result}\n      text: {repr(low_thr_stats[:300])}")
                    for k, v in low_thr_result.items():
                        if k not in summary:
                            summary[k] = v
                        elif (k == 'mean_hr'
                              and _mean_hr_tentative(summary)
                              and not _mean_hr_tentative({'mean_hr': v})):
                            summary[k] = v
                    _drop_invalid_mean(summary)

                if len(summary) < 2:
                    # Step 1c: middle band — covers the gap between the upper
                    # crops (end at 38 %) and the bottom band (starts at 65 %).
                    # On some device screen sizes and app versions the stats
                    # panel sits at roughly 40–65 % of image height, where all
                    # earlier crops miss it.  Non-binarised so the teal
                    # background doesn't interfere with Tesseract's threshold.
                    middle_stats = _ocr_crop(img_path, 0.35, 0.75, binarize=False)
                    for k, v in extract_summary(middle_stats).items():
                        if k not in summary:
                            summary[k] = v
                    _drop_invalid_mean(summary)
                    if _DEBUG:
                        print(f"    [DEBUG] step 1c (0.35-0.75 non-binarized) → {summary}\n      text: {repr(middle_stats[:300])}")

                if len(summary) < 2:
                    # Step 2: bottom stats strip.  The heart-rate graph
                    # occupies roughly the upper 65 % of the summary screen;
                    # the session stats (Maximum / Mean heart rate) sit below
                    # it.  Targeting this band directly avoids the Y-axis
                    # labels (100, 75, 50, 25) and graph-area OCR noise that
                    # contaminate the full-image extraction.
                    bottom_stats = _ocr_crop(img_path, 0.65, 0.95)
                    for k, v in extract_summary(bottom_stats).items():
                        if k not in summary:
                            summary[k] = v
                    _drop_invalid_mean(summary)
                    if _DEBUG:
                        print(f"    [DEBUG] step 2 (0.65-0.95 binarized) → {summary}\n      text: {repr(bottom_stats[:300])}")

                if len(summary) < 2:
                    # Step 3: full-image text as last resort.
                    for k, v in extract_summary(text).items():
                        if k not in summary:
                            summary[k] = v
                    _drop_invalid_mean(summary)
                    if _DEBUG:
                        print(f"    [DEBUG] step 3 (full image) → {summary}\n      text: {repr(text[:300])}")

                if summary:
                    print(f"  Summary extracted: {summary}")
                    _store_summary(session, {**summary, **extras}, img_path.name)
                else:
                    print(f"  ⚠ Could not parse summary data")
            else:
                print(f"  ⚠ Unknown screenshot type")
                if _DEBUG:
                    print(f"    [DEBUG] full image text: {repr(text[:300])}")

        except Exception as e:
            print(f"  ✗ Error: {e}")


def process_screenshots(folder_path):
    """Process screenshots and group by date.

    Supports three layouts:

    1. Year subfolders (recommended):
           screenshots/2025/  screenshots/2026/
       The year is taken from the subfolder name.

    2. Year folder passed directly:
           python heartgraph_extractor.py screenshots/2026
       The year is taken from the folder name.

    3. Flat folder (legacy):
           screenshots/IMG_001.png  …
       The current calendar year is used (may be wrong for old images).
    """
    folder = Path(folder_path)
    image_extensions = {'.png', '.jpg', '.jpeg', '.bmp', '.tiff'}
    daily_data = {}

    # Case 1: folder contains year-named subfolders
    year_subdirs = sorted(
        [d for d in folder.iterdir() if d.is_dir() and _year_from_name(d.name) is not None]
    )
    if year_subdirs:
        for subdir in year_subdirs:
            year = _year_from_name(subdir.name)
            print(f"\n--- Processing year {year} ({subdir.name}/) ---")
            _process_folder(subdir, year, image_extensions, daily_data)
        return daily_data

    # Case 2: the folder itself is a year folder
    folder_year = _year_from_name(folder.name)

    # Case 3 (flat) or Case 2: process images directly in the folder
    _process_folder(folder, folder_year, image_extensions, daily_data)
    return daily_data


def time_to_seconds(time_str):
    """Convert H:MM:SS or M:SS to total seconds."""
    parts = time_str.split(':')
    if len(parts) == 3:
        return int(parts[0]) * 3600 + int(parts[1]) * 60 + int(parts[2])
    elif len(parts) == 2:
        return int(parts[0]) * 60 + int(parts[1])
    return 0


def seconds_to_time(total_seconds):
    """Convert total seconds to H:MM:SS string."""
    h = total_seconds // 3600
    m = (total_seconds % 3600) // 60
    s = total_seconds % 60
    return f"{h}:{m:02d}:{s:02d}"


# Typical heart rate inside each zone, used to estimate what a day's mean HR
# should be from its zone times.  Zones: blue < 50, green 50-70, yellow 70-82,
# orange 82-92, red > 92.  Change these if the zones in HeartGraph change.
_ZONE_TYPICAL_HR = {'zone1': 44, 'zone2': 57, 'zone3': 75, 'zone4': 86, 'zone5': 97}
_MEAN_TOLERANCE = 4.5        # bpm between the mean HR and the zone estimate
_MIN_CHECK_SECONDS = 3600    # recordings shorter than this are too short to estimate
_MAX_DAY_SECONDS = 25.2 * 3600  # allows for the 25-hour day in November


def estimate_mean(zones):
    """Estimate mean HR from zone times, or None if there is no zone time."""
    total = _zone_seconds(zones)
    if not total:
        return None
    return sum(time_to_seconds(t) * _ZONE_TYPICAL_HR[z] for z, t in zones.items()) / total


def _resolve_session(session, issues):
    """Settle one session's zones and mean HR by checking them against each other."""
    summary = session.get('summary', {})
    duration = summary.get('duration')
    zones = session.get('zones')

    if zones and duration:
        zones = _pick_zone_table(session['zone_tables'], duration)
        if len(zones) == 5 and abs(_zone_seconds(zones) - duration) > 120:
            issues.append(
                f"zone times add up to {seconds_to_time(_zone_seconds(zones))} "
                f"but the recording lasted {seconds_to_time(duration)}")

    mean = summary.get('mean_hr')
    expected = None
    if zones and len(zones) == 5 and _zone_seconds(zones) >= _MIN_CHECK_SECONDS:
        expected = estimate_mean(zones)
    if mean is not None and expected is not None and abs(mean - expected) > _MEAN_TOLERANCE:
        # Only swap in a value that was actually read from the screenshot.
        close = [v for v in summary.get('mean_alternatives', [])
                 if abs(v - expected) <= _MEAN_TOLERANCE]
        if close:
            issues.append(f"mean HR read as {mean} and {close[0]}; used {close[0]}, "
                          f"which fits the zone times")
            mean = close[0]
        else:
            issues.append(f"mean HR {mean} doesn't fit the zone times "
                          f"(expected about {expected:.0f})")
    elif mean is not None and summary.get('mean_alternatives') and summary['mean_reads'] < 3:
        issues.append(f"mean HR was hard to read: used {mean}, "
                      f"also read as {summary['mean_alternatives'][0]}")

    return zones, mean, duration


def aggregate_day(data):
    """Combine the sessions for a single day.

    - Zone times: summed across sessions
    - Mean HR: averaged across sessions, weighted by how long each one lasted
    - Max HR: highest value across sessions

    Returns (zones_dict, summary_dict, num_sessions, issues).  issues is a list
    of plain-English notes about anything worth checking by hand.
    """
    sessions = data['sessions']
    issues = []
    zone_totals = {}
    means = []      # (mean_hr, seconds or None)
    max_hrs = []

    for label, session in sessions.items():
        if 'zones' not in session:
            issues.append(f"no zones screenshot for the {label} recording")
        if 'mean_hr' not in session.get('summary', {}):
            issues.append(f"no mean HR for the {label} recording")

        zones, mean, duration = _resolve_session(session, issues)
        if zones:
            if len(zones) < 5:
                issues.append("some zone times could not be read")
            for zone, time_str in zones.items():
                zone_totals[zone] = zone_totals.get(zone, 0) + time_to_seconds(time_str)
        if mean is not None:
            means.append((mean, duration or (_zone_seconds(zones) if zones else None)))
        if 'max_hr' in session.get('summary', {}):
            max_hrs.append(session['summary']['max_hr'])

    zones = {z: seconds_to_time(zone_totals[z]) for z in _ZONE_KEYS if z in zone_totals}

    summary = {}
    if max_hrs:
        summary['max_hr'] = max(max_hrs)
        if zone_totals.get('zone5') and max(max_hrs) < 92:
            issues.append(f"max HR {max(max_hrs)} is too low for a day with time in red")
        elif len(zone_totals) == 5 and not zone_totals['zone5'] and max(max_hrs) > 93:
            issues.append(f"max HR {max(max_hrs)} doesn't fit a day with no time in red")
    if means:
        if len(means) > 1 and all(seconds for _, seconds in means):
            total = sum(seconds for _, seconds in means)
            summary['mean_hr'] = round(sum(m * seconds for m, seconds in means) / total, 1)
        else:
            if len(means) > 1:
                issues.append("mean HR is a plain average because a duration is missing")
            summary['mean_hr'] = round(sum(m for m, _ in means) / len(means), 1)

    total_seconds = sum(zone_totals.values())
    if total_seconds > _MAX_DAY_SECONDS:
        issues.append(f"zone times add up to {total_seconds / 3600:.1f} hours")

    return zones, summary, len(sessions), issues


def _write_check_sheet(wb, issues_by_date):
    """Add a "Check these" sheet listing days that need a look."""
    ws = wb.create_sheet("Check these")
    ws.append(['Date', 'What to check'])
    for cell in ws[1]:
        cell.font = Font(name='Arial', bold=True, size=11)
    for date, issues in issues_by_date:
        for issue in issues:
            ws.append([date.strftime('%A, %B %d, %Y'), issue])
    ws.column_dimensions['A'].width = 32
    ws.column_dimensions['B'].width = 90


def create_excel(daily_data, output_path):
    """Create an Excel workbook matching Carol's HRM Daily format."""
    wb = Workbook()
    ws = wb.active
    ws.title = "HRM Daily"

    # === Header styling ===
    header_font = Font(name='Arial', bold=True, color='008080', size=11)
    date_font = Font(name='Arial', size=11)
    data_font = Font(name='Arial', size=11)

    # Color fills matching the zone columns
    zone_fills = {
        'B': PatternFill('solid', fgColor='FFE0E0'),  # red zone
        'C': PatternFill('solid', fgColor='FFE8CC'),  # orange zone
        'D': PatternFill('solid', fgColor='FFFFCC'),  # yellow zone
        'E': PatternFill('solid', fgColor='CCFFCC'),  # green zone
        'F': PatternFill('solid', fgColor='CCE5FF'),  # blue zone
    }

    # === Title row ===
    ws.merge_cells('A1:H1')
    ws['A1'] = 'HRM Daily'
    ws['A1'].font = Font(name='Arial', bold=True, color='FFFFFF', size=14)
    ws['A1'].fill = PatternFill('solid', fgColor='00B0F0')
    ws['A1'].alignment = Alignment(horizontal='right')

    # === Headers (row 2) ===
    headers = ['Date', 'red', 'orange', 'yellow', 'green', 'blue', 'Max HR\n(bpm)', 'Mean 24 hr\nHR (bpm)']
    header_colors = ['00B0F0', 'FF8080', 'FFB366', 'FFFF80', '80FF80', '80B3FF', '00B0F0', '00B0F0']

    for col_idx, (header, color) in enumerate(zip(headers, header_colors), 1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = PatternFill('solid', fgColor=color)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)

    # === Column widths ===
    ws.column_dimensions['A'].width = 32
    for col in ['B', 'C', 'D', 'E', 'F']:
        ws.column_dimensions[col].width = 14
    ws.column_dimensions['G'].width = 10
    ws.column_dimensions['H'].width = 12

    # === Data rows ===
    sorted_dates = sorted(daily_data.keys())
    if not sorted_dates:
        wb.save(output_path)
        return 0, []

    issues_by_date = []

    # Iterate over every calendar day from first to last so that days with no
    # screenshots get a date row with blank values instead of being omitted.
    first_date = datetime.strptime(sorted_dates[0], '%Y-%m-%d')
    last_date = datetime.strptime(sorted_dates[-1], '%Y-%m-%d')
    total_days = (last_date - first_date).days + 1

    for row_idx, day_offset in enumerate(range(total_days), 3):
        current_date = first_date + timedelta(days=day_offset)
        date_key = current_date.strftime('%Y-%m-%d')

        # Date column — written for every day, data or blank
        cell = ws.cell(row=row_idx, column=1, value=current_date.strftime('%A, %B %d, %Y'))
        cell.font = date_font
        cell.alignment = Alignment(horizontal='right')

        if date_key not in daily_data:
            continue  # leave B-H empty for missing days

        data = daily_data[date_key]
        zones, summary, _, issues = aggregate_day(data)
        if issues:
            issues_by_date.append((data['date'], issues))

        # Zone times (B-F)
        zone_map = {'B': 'zone5', 'C': 'zone4', 'D': 'zone3', 'E': 'zone2', 'F': 'zone1'}
        for col_letter, zone_key in zone_map.items():
            if zone_key in zones:
                time_str = normalize_time(zones[zone_key])
                excel_val = _time_str_to_excel_serial(time_str)
                cell = ws.cell(row=row_idx, column=ord(col_letter) - 64,
                               value=excel_val if excel_val is not None else time_str)
                if excel_val is not None:
                    cell.number_format = 'h:mm:ss'
                cell.font = data_font
                cell.alignment = Alignment(horizontal='center')
                cell.fill = zone_fills[col_letter]

        # Max HR (G)
        if 'max_hr' in summary:
            cell = ws.cell(row=row_idx, column=7, value=summary['max_hr'])
            cell.font = data_font
            cell.alignment = Alignment(horizontal='center')

        # Mean HR (H)
        if 'mean_hr' in summary:
            cell = ws.cell(row=row_idx, column=8, value=summary['mean_hr'])
            cell.font = data_font
            cell.alignment = Alignment(horizontal='center')

    if issues_by_date:
        _write_check_sheet(wb, issues_by_date)

    wb.save(output_path)
    return len(sorted_dates), issues_by_date


def main():
    global _DEBUG
    _check_tesseract()

    args = [a for a in sys.argv[1:] if a != '--debug']
    if len(args) < len(sys.argv) - 1:
        _DEBUG = True

    if not args:
        print("Usage: python heartgraph_extractor.py <screenshot_folder> [output.xlsx] [--debug]")
        print()
        print("  screenshot_folder  - Folder containing HeartGraph screenshots")
        print("  output.xlsx        - Output Excel file (default: heartgraph_data.xlsx)")
        print("  --debug            - Print raw OCR text for every crop step")
        sys.exit(1)

    folder = args[0]
    output = args[1] if len(args) > 1 else 'heartgraph_data.xlsx'

    if not os.path.isdir(folder):
        print(f"Error: '{folder}' is not a valid directory")
        sys.exit(1)

    print("=" * 60)
    print("HeartGraph Screenshot Extractor")
    print("=" * 60)

    daily_data = process_screenshots(folder)

    if not daily_data:
        print("\nNo data extracted. Check that screenshots are valid HeartGraph exports.")
        sys.exit(1)

    # Report multi-session days
    multi_session_days = []
    for date_key in sorted(daily_data.keys()):
        data = daily_data[date_key]
        n = len(data['sessions'])
        if n > 1:
            multi_session_days.append((data['date'], n))

    num_days, issues_by_date = create_excel(daily_data, output)

    print(f"\n{'=' * 60}")
    print(f"✓ Successfully extracted {num_days} day(s) of data")
    if multi_session_days:
        print(f"  ℹ {len(multi_session_days)} day(s) had multiple sessions (zones summed, mean HR weighted by length, max HR = highest):")
        for d, n in multi_session_days:
            print(f"    • {d.strftime('%A, %B %d, %Y')}: {n} sessions")
    if issues_by_date:
        print(f"  ⚠ {len(issues_by_date)} day(s) to check (also listed in the \"Check these\" sheet):")
        for d, issues in issues_by_date:
            for issue in issues:
                print(f"    • {d.strftime('%A, %B %d, %Y')}: {issue}")
    print(f"✓ Saved to: {output}")
    print(f"{'=' * 60}")


if __name__ == '__main__':
    main()
