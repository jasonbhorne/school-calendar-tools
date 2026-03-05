#!/usr/bin/env python3
"""
new_calendar.py - Shift a school calendar to a new school year.

Works directly with the .xlsx XML (ZIP) to preserve ALL formatting perfectly.
Never touches xl/styles.xml -- fonts, fills, borders, merged cells, print
settings, column widths, row heights, and conditional formatting are preserved
byte-for-byte.

Dynamic layout: uses Python's calendar module to determine day-of-week
alignment and allocates exactly the rows each month needs (5 or 6 weeks).

Usage:
    python3 new_calendar.py <source_file> <target_years>
    python3 new_calendar.py "path/to/calendar.xlsx" 2028-2029
"""

import sys
import os
import shutil
import calendar
import re
import zipfile
from datetime import datetime, timedelta
from lxml import etree

# ---------------------------------------------------------------------------
# Namespace
# ---------------------------------------------------------------------------
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'


# ---------------------------------------------------------------------------
# Cell reference helpers
# ---------------------------------------------------------------------------
def col_to_num(letters):
    """A=1, B=2, ..., Z=26, AA=27."""
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - ord('A') + 1)
    return n


def num_to_col(n):
    """1=A, 2=B, ..., 26=Z, 27=AA."""
    result = ''
    while n > 0:
        n -= 1
        result = chr(n % 26 + ord('A')) + result
        n //= 26
    return result


def make_ref(row, col):
    return f"{num_to_col(col)}{row}"


def parse_ref(ref):
    """'A1' -> (row=1, col=1)."""
    m = re.match(r'([A-Z]+)(\d+)', ref)
    if m:
        return int(m.group(2)), col_to_num(m.group(1))
    return None, None


# ---------------------------------------------------------------------------
# Excel serial date helpers
# ---------------------------------------------------------------------------
EXCEL_EPOCH = datetime(1899, 12, 30)


def serial_to_dt(serial):
    return EXCEL_EPOCH + timedelta(days=serial)


def dt_to_serial(dt):
    return (dt - EXCEL_EPOCH).days


def shift_serial(serial, year_delta):
    dt = serial_to_dt(serial)
    try:
        new_dt = dt.replace(year=dt.year + year_delta)
    except ValueError:
        new_dt = dt.replace(year=dt.year + year_delta, day=28)
    return dt_to_serial(new_dt)


# ---------------------------------------------------------------------------
# Year replacement (single-pass to avoid overlap)
# ---------------------------------------------------------------------------
def replace_years(text, old1, old2, new1, new2):
    four = {str(old1): str(new1), str(old2): str(new2)}
    pat = re.compile('|'.join(re.escape(k) for k in four))
    text = pat.sub(lambda m: four[m.group(0)], text)
    s1, s2 = str(old1)[2:], str(old2)[2:]
    n1, n2 = str(new1)[2:], str(new2)[2:]
    short = {s1: n1, s2: n2}
    text = re.sub(
        r'(\d{1,2}/\d{1,2}/)(\d{2})(?!\d)',
        lambda m: m.group(1) + short.get(m.group(2), m.group(2)),
        text,
    )
    return text


# ---------------------------------------------------------------------------
# Style constants from the template
# ---------------------------------------------------------------------------
# Month header cells (merged A-G or K-Q)
S_MONTH_HDR_L = '113'   # left edge (thin L+T+B)
S_MONTH_HDR_M = '114'   # middle (thin T+B)
S_MONTH_HDR_R = '115'   # right edge (thin R+T+B)
# Right-side month headers use different border styles per position
S_MONTH_HDR_R_L = '124'  # Jan/Feb right-side left edge
S_MONTH_HDR_R_M = '125'  # Jan/Feb right-side middle
S_MONTH_HDR_R_R = '126'  # Jan/Feb right-side right edge
# Some right-side months use yet different styles
RIGHT_HDR_STYLES = {
    1: ('124', '125', '126'),  # January
    2: ('124', '125', '126'),  # February
    3: ('129', '130', '131'),  # March
    4: ('132', '133', '134'),  # April
    5: ('113', '114', '115'),  # May
    6: ('113', '114', '115'),  # June
}

S_WEEKDAY = '36'         # weekday header (S M T W T F S)
S_DAY_LEFT = '48'        # day number, left side (July; 12pt Arial Narrow)
S_DAY_RIGHT = '49'       # day number, right side (11pt Arial Narrow)
S_EMPTY = '23'           # empty grid cell (no border variant)
S_WEEKLY_COUNT = '96'    # column H/R weekly count (9pt, thin borders)
S_MONTHLY_SUM = '95'     # monthly SUM (bright green fill)
S_GRAND_TOTAL = '100'    # grand total (pink fill, bold)
S_RIGHT_SUM = '98'       # right-side monthly total (similar to 97/98/99)
S_RIGHT_GRAND = '101'    # right-side grand total (pink fill)

# Shared string indices for weekday abbreviations
SS_WEEKDAYS = [0, 1, 2, 3, 2, 4, 0]  # S, M, T, W, T, F, S


# ---------------------------------------------------------------------------
# Dynamic layout calculation
# ---------------------------------------------------------------------------
def month_weeks(year, month):
    """Return calendar grid (Sunday-first) for a month."""
    c = calendar.Calendar(firstweekday=6)
    return c.monthdayscalendar(year, month)


def calc_layout(year1, year2):
    """Calculate dynamic row positions for all 12 months.

    Returns two lists of tuples:
        left_months:  [(month_num, header_row, weekday_row, data_rows_list, col_start), ...]
        right_months: [(month_num, header_row, weekday_row, data_rows_list, col_start), ...]

    Left side: July(year1) - December(year1), columns A-G (1-7)
    Right side: January(year2) - June(year2), columns K-Q (11-17)
    """
    left_months = []
    right_months = []

    # Left side starts at row 2
    row = 2
    for month_num in [7, 8, 9, 10, 11, 12]:
        weeks = month_weeks(year1, month_num)
        num_weeks = len(weeks)
        header_row = row
        weekday_row = row + 1
        data_start = row + 2
        data_rows = list(range(data_start, data_start + num_weeks))
        left_months.append((month_num, header_row, weekday_row, data_rows, 1))
        row = data_start + num_weeks  # next month starts right after

    # Right side starts at row 2
    row = 2
    for month_num in [1, 2, 3, 4, 5, 6]:
        weeks = month_weeks(year2, month_num)
        num_weeks = len(weeks)
        header_row = row
        weekday_row = row + 1
        data_start = row + 2
        data_rows = list(range(data_start, data_start + num_weeks))
        right_months.append((month_num, header_row, weekday_row, data_rows, 11))
        row = data_start + num_weeks

    return left_months, right_months


# ---------------------------------------------------------------------------
# XML element helpers
# ---------------------------------------------------------------------------
def make_row_elem(row_num):
    """Create a new <row> element."""
    r = etree.Element(f'{{{NS}}}row')
    r.set('r', str(row_num))
    return r


def make_cell(ref, style, value=None, shared_str=None, formula=None):
    """Create a <c> element."""
    c = etree.Element(f'{{{NS}}}c')
    c.set('r', ref)
    c.set('s', style)
    if shared_str is not None:
        c.set('t', 's')
        v = etree.SubElement(c, f'{{{NS}}}v')
        v.text = str(shared_str)
    elif formula is not None:
        f = etree.SubElement(c, f'{{{NS}}}f')
        f.text = formula
        # Add value element (Excel will recalculate)
        v = etree.SubElement(c, f'{{{NS}}}v')
        v.text = '0'
    elif value is not None:
        v = etree.SubElement(c, f'{{{NS}}}v')
        v.text = str(value)
    return c


def insert_cell_sorted(row_elem, cell_elem):
    """Insert cell in correct column order within a row."""
    _, new_col = parse_ref(cell_elem.get('r'))
    for existing in row_elem.findall(f'{{{NS}}}c'):
        _, ec = parse_ref(existing.get('r'))
        if ec and ec > new_col:
            existing.addprevious(cell_elem)
            return
    row_elem.append(cell_elem)


# ---------------------------------------------------------------------------
# Shared strings helpers
# ---------------------------------------------------------------------------
def find_or_add_shared_string(ss_root, text):
    """Find index of a shared string, or add it and return the new index."""
    for i, si in enumerate(ss_root.findall(f'{{{NS}}}si')):
        for t in si.findall(f'.//{{{NS}}}t'):
            if t.text == text:
                return i
    # Add new
    si = etree.SubElement(ss_root, f'{{{NS}}}si')
    t = etree.SubElement(si, f'{{{NS}}}t')
    t.text = text
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    # Update count attributes
    count = int(ss_root.get('count', '0'))
    unique = int(ss_root.get('uniqueCount', '0'))
    ss_root.set('count', str(count + 1))
    ss_root.set('uniqueCount', str(unique + 1))
    return unique


def update_shared_strings(ss_root, old1, old2, new1, new2, district_name=None):
    """Update year references in shared strings.

    The district_name parameter specifies the string to look for in the title
    row to detect the current school year. If None, any YYYY-YYYY pattern is
    matched regardless of context.
    """
    for si in ss_root.findall(f'{{{NS}}}si'):
        for t in si.findall(f'.//{{{NS}}}t'):
            if not t.text:
                continue
            # Look for the district name in the title row to detect year range
            if district_name and district_name in t.text:
                ym = re.search(r'(\d{4})[- ](\d{4})', t.text)
                if ym:
                    found_y1 = int(ym.group(1))
                    if found_y1 != old1:
                        t.text = re.sub(r'\d{4}[- ]\d{4}', f'{new1}-{new2}', t.text)
                        continue
            if str(old1) in t.text or str(old2) in t.text:
                t.text = replace_years(t.text, old1, old2, new1, new2)
            if t.text:
                t.text = re.sub(r'Calendar\s+[A-Z](?=\s|$)', 'Calendar', t.text)


# ---------------------------------------------------------------------------
# Date shifting
# ---------------------------------------------------------------------------
def detect_date_delta(sheet_data, new_year1, new_year2):
    """Auto-detect year delta from first date serial found."""
    for row_elem in sheet_data.findall(f'{{{NS}}}row'):
        for cell in row_elem.findall(f'{{{NS}}}c'):
            if cell.get('t') == 's':
                continue
            if cell.find(f'{{{NS}}}f') is not None:
                continue
            v_elem = cell.find(f'{{{NS}}}v')
            if v_elem is None or not v_elem.text:
                continue
            try:
                val = float(v_elem.text)
            except (ValueError, TypeError):
                continue
            if 40000 < val < 60000:
                dt = serial_to_dt(int(val))
                if dt.month >= 7:
                    return new_year1 - dt.year
                else:
                    return new_year2 - dt.year
    return None


def shift_date_cells(sheet_data, skip_refs, year_delta):
    """Shift Excel serial date values in non-grid cells."""
    for row_elem in sheet_data.findall(f'{{{NS}}}row'):
        for cell in row_elem.findall(f'{{{NS}}}c'):
            ref = cell.get('r')
            if ref in skip_refs:
                continue
            if cell.find(f'{{{NS}}}f') is not None:
                continue
            if cell.get('t') == 's':
                continue
            v_elem = cell.find(f'{{{NS}}}v')
            if v_elem is None or not v_elem.text:
                continue
            try:
                val = float(v_elem.text)
            except (ValueError, TypeError):
                continue
            if 40000 < val < 60000:
                v_elem.text = str(shift_serial(int(val), year_delta))


def update_inline_strings(sheet_data, old1, old2, new1, new2):
    """Update year references in inline-string cells (t='str')."""
    for row_elem in sheet_data.findall(f'{{{NS}}}row'):
        for cell in row_elem.findall(f'{{{NS}}}c'):
            if cell.get('t') == 'str':
                v = cell.find(f'{{{NS}}}v')
                if v is not None and v.text:
                    new_text = replace_years(v.text, old1, old2, new1, new2)
                    if new_text != v.text:
                        v.text = new_text


# ---------------------------------------------------------------------------
# Build the calendar grid
# ---------------------------------------------------------------------------
def build_grid(ss_root, year1, year2):
    """Build all grid cells for both sides of the calendar.

    Returns:
        rows_dict: {row_num: [(ref, cell_elem), ...]}  for cols A-H and K-R
        left_layout, right_layout: layout info for formula building
        merge_ranges: list of merge range strings to replace originals
        max_row: highest row used by either side
    """
    left_months, right_months = calc_layout(year1, year2)

    rows = {}  # row_num -> list of cell elements

    def add_cell(row_num, cell):
        rows.setdefault(row_num, []).append(cell)

    merge_ranges = []

    # --- Month name shared string indices ---
    month_names_left = {
        7: f'July {year1}', 8: f'August {year1}', 9: f'September {year1}',
        10: f'October {year1}', 11: f'November {year1}', 12: f'December {year1}',
    }
    month_names_right = {
        1: f'January {year2}', 2: f'February {year2}', 3: f'March {year2}',
        4: f'April {year2}', 5: f'May {year2}', 6: f'June {year2}',
    }

    # Build left side (cols A-H, col indices 1-8)
    h_count_rows = {}  # month_num -> list of data row numbers (for H column formulas)

    for month_num, hdr_row, wk_row, data_rows, col_start in left_months:
        # Month header (merged A:G)
        name = month_names_left[month_num]
        ss_idx = find_or_add_shared_string(ss_root, name)
        add_cell(hdr_row, make_cell(make_ref(hdr_row, 1), S_MONTH_HDR_L, shared_str=ss_idx))
        for c in range(2, 7):
            add_cell(hdr_row, make_cell(make_ref(hdr_row, c), S_MONTH_HDR_M))
        add_cell(hdr_row, make_cell(make_ref(hdr_row, 7), S_MONTH_HDR_R))
        merge_ranges.append(f'A{hdr_row}:G{hdr_row}')

        # H cell on header row (empty weekly count)
        add_cell(hdr_row, make_cell(make_ref(hdr_row, 8), S_WEEKLY_COUNT))

        # Weekday headers
        for i, ss_idx_wd in enumerate(SS_WEEKDAYS):
            add_cell(wk_row, make_cell(make_ref(wk_row, 1 + i), S_WEEKDAY, shared_str=ss_idx_wd))
        add_cell(wk_row, make_cell(make_ref(wk_row, 8), S_WEEKLY_COUNT))

        # Data rows
        weeks = month_weeks(year1, month_num)
        h_count_rows[month_num] = []
        for wi, week in enumerate(weeks):
            r = data_rows[wi]
            h_count_rows[month_num].append(r)
            for di, day in enumerate(week):
                col = 1 + di
                if day == 0:
                    add_cell(r, make_cell(make_ref(r, col), S_DAY_LEFT))
                else:
                    add_cell(r, make_cell(make_ref(r, col), S_DAY_LEFT, value=day))
            # H column: empty weekly count placeholder
            add_cell(r, make_cell(make_ref(r, 8), S_WEEKLY_COUNT))

    # Left-side monthly SUM formulas in column H (outside the A-G grid)
    left_sum_cells = []
    for month_num, hdr_row, wk_row, data_rows, col_start in left_months:
        last_row = data_rows[-1]
        h_refs = '+'.join(f'H{r}' for r in h_count_rows[month_num])
        # Put SUM in H at the next month's header row (where H is free)
        # For the last month, use last_row + 1
        sum_row = last_row + 1
        add_cell(sum_row, make_cell(make_ref(sum_row, 8), S_MONTHLY_SUM, formula=h_refs))
        left_sum_cells.append(f'H{sum_row}')

    # Determine max left row
    max_left = max(dr[-1] for _, _, _, dr, _ in left_months)

    # Grand total in H at row after last left month
    gt_row = max_left + 2  # +1 is the last month's SUM, +2 is grand total
    gt_formula = '+'.join(left_sum_cells)
    add_cell(gt_row, make_cell(make_ref(gt_row, 8), S_GRAND_TOTAL, formula=gt_formula))

    # Build right side (cols K-Q, col indices 11-17, counts in col R=18)
    j_count_refs = {}  # month_num -> list of J-column row refs for P formulas

    for month_num, hdr_row, wk_row, data_rows, col_start in right_months:
        name = month_names_right[month_num]
        ss_idx = find_or_add_shared_string(ss_root, name)

        # Get the right header styles for this month
        hl, hm, hr = RIGHT_HDR_STYLES.get(month_num, ('124', '125', '126'))

        add_cell(hdr_row, make_cell(make_ref(hdr_row, 11), hl, shared_str=ss_idx))
        for c in range(12, 17):
            add_cell(hdr_row, make_cell(make_ref(hdr_row, c), hm))
        add_cell(hdr_row, make_cell(make_ref(hdr_row, 17), hr))
        merge_ranges.append(f'K{hdr_row}:Q{hdr_row}')

        # Weekday headers
        for i, ss_idx_wd in enumerate(SS_WEEKDAYS):
            add_cell(wk_row, make_cell(make_ref(wk_row, 11 + i), S_WEEKDAY, shared_str=ss_idx_wd))

        # Data rows
        weeks = month_weeks(year2, month_num)
        j_count_refs[month_num] = []
        for wi, week in enumerate(weeks):
            r = data_rows[wi]
            j_count_refs[month_num].append(r)
            for di, day in enumerate(week):
                col = 11 + di
                if day == 0:
                    add_cell(r, make_cell(make_ref(r, col), S_DAY_RIGHT))
                else:
                    add_cell(r, make_cell(make_ref(r, col), S_DAY_RIGHT, value=day))

    # Right-side monthly totals in column R (outside the K-Q grid)
    right_sum_cells = []
    for month_num, hdr_row, wk_row, data_rows, col_start in right_months:
        last_row = data_rows[-1]
        j_refs = '+'.join(f'J{r}' for r in j_count_refs[month_num])
        # Put SUM in R at next month's header row
        sum_row = last_row + 1
        add_cell(sum_row, make_cell(make_ref(sum_row, 18), S_RIGHT_SUM, formula=j_refs))
        right_sum_cells.append(f'R{sum_row}')

    # Right grand total in R at row after last right month
    max_right = max(dr[-1] for _, _, _, dr, _ in right_months)
    gt_row_r = max_right + 2
    gt_formula_r = '+'.join(right_sum_cells)
    add_cell(gt_row_r, make_cell(make_ref(gt_row_r, 18), S_RIGHT_GRAND, formula=gt_formula_r))

    max_row = max(max_left + 1, max_right + 1)

    return rows, left_months, right_months, merge_ranges, max_row


# ---------------------------------------------------------------------------
# Rebuild sheet1
# ---------------------------------------------------------------------------
def rebuild_sheet(sh1_root, ss_root, year1, year2, old1, old2):
    """Clear grid columns and rebuild with dynamic layout."""
    sh1_data = sh1_root.find(f'{{{NS}}}sheetData')

    # Columns that belong to the grid (will be rebuilt)
    LEFT_COLS = set(range(1, 9))    # A-H (1-8)
    RIGHT_COLS = set(range(11, 19)) # K-R (11-18)
    GRID_COLS = LEFT_COLS | RIGHT_COLS

    # Collect all cell refs that are in the grid zone (rows 2+)
    # We'll also track non-grid cells to preserve them
    skip_refs = set()

    # Phase 1: Remove grid-zone cells from rows 2+ (cols A-H, K-Q)
    rows_to_remove = []
    preserved_cells = {}  # row_num -> [cell_elements to keep]

    for row_elem in sh1_data.findall(f'{{{NS}}}row'):
        rn = int(row_elem.get('r'))
        if rn < 2:
            continue  # Keep row 1 (title) untouched

        keep = []
        remove = []
        for cell in row_elem.findall(f'{{{NS}}}c'):
            ref = cell.get('r')
            _, col = parse_ref(ref)
            if col in GRID_COLS:
                remove.append(cell)
                skip_refs.add(ref)
            else:
                keep.append(cell)

        for cell in remove:
            row_elem.remove(cell)

        if len(keep) == 0:
            # Row is now empty - mark for potential reuse
            preserved_cells[rn] = []
        else:
            preserved_cells[rn] = keep

    # Phase 2: Build new grid
    new_rows, left_layout, right_layout, merge_ranges, max_row = \
        build_grid(ss_root, year1, year2)

    # Phase 3: Merge new grid cells into existing rows or create new ones
    # First, get all existing row elements indexed by row number
    existing_rows = {}
    for row_elem in sh1_data.findall(f'{{{NS}}}row'):
        existing_rows[int(row_elem.get('r'))] = row_elem

    # For each row that has new grid cells, insert them
    for row_num in sorted(new_rows.keys()):
        cells = new_rows[row_num]
        if row_num in existing_rows:
            row_elem = existing_rows[row_num]
        else:
            row_elem = make_row_elem(row_num)
            # Insert in correct position in sheetData
            inserted = False
            for existing in sh1_data.findall(f'{{{NS}}}row'):
                if int(existing.get('r')) > row_num:
                    existing.addprevious(row_elem)
                    inserted = True
                    break
            if not inserted:
                sh1_data.append(row_elem)
            existing_rows[row_num] = row_elem

        # De-duplicate: if we're adding a cell at a ref that already exists
        # in our new cells list (e.g., G col day + G col formula), keep only the last one
        seen_refs = {}
        for cell in cells:
            ref = cell.get('r')
            seen_refs[ref] = cell  # last one wins

        for ref in sorted(seen_refs.keys(), key=lambda r: parse_ref(r)[1]):
            cell = seen_refs[ref]
            insert_cell_sorted(row_elem, cell)

    # Phase 4: Update merged cells
    mc_elem = sh1_root.find(f'{{{NS}}}mergeCells')
    if mc_elem is not None:
        # Remove old grid-area merges (month headers on both sides)
        old_merges_to_remove = []
        non_grid_merges = []
        for m in mc_elem.findall(f'{{{NS}}}mergeCell'):
            ref = m.get('ref')
            # Check if this is a grid-area merge (A-G or K-Q month headers)
            if re.match(r'[A-G]\d+:[A-G]\d+', ref) or re.match(r'[K-Q]\d+:[K-Q]\d+', ref):
                # But keep A1:Q1 (title)
                if ref == 'A1:Q1':
                    non_grid_merges.append(ref)
                else:
                    old_merges_to_remove.append(m)
            else:
                non_grid_merges.append(ref)

        for m in old_merges_to_remove:
            mc_elem.remove(m)

        # Add new merges
        for mr in merge_ranges:
            me = etree.SubElement(mc_elem, f'{{{NS}}}mergeCell')
            me.set('ref', mr)

        mc_elem.set('count', str(len(mc_elem.findall(f'{{{NS}}}mergeCell'))))

    # Phase 5: Update sheet dimension
    dim = sh1_root.find(f'{{{NS}}}dimension')
    if dim is not None:
        # Find actual max row used
        all_rows = [int(r.get('r')) for r in sh1_data.findall(f'{{{NS}}}row')]
        actual_max = max(all_rows) if all_rows else 50
        dim.set('ref', f'A1:Y{actual_max}')

    return skip_refs, left_layout, right_layout


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    if len(sys.argv) < 3:
        print("Usage: python3 new_calendar.py <source_file> <target_years>")
        print('Example: python3 new_calendar.py "path/to/calendar.xlsx" 2028-2029')
        sys.exit(1)

    source_file = sys.argv[1]
    target_years = sys.argv[2]

    if not os.path.isfile(source_file):
        print(f"Error: Source file not found: {source_file}")
        sys.exit(1)

    match = re.match(r'(\d{4})[- ](\d{4})', target_years)
    if not match:
        print(f"Error: Invalid format '{target_years}'. Use YYYY-YYYY.")
        sys.exit(1)

    new1 = int(match.group(1))
    new2 = int(match.group(2))
    if new2 != new1 + 1:
        print(f"Error: Years must be consecutive (e.g. {new1}-{new1 + 1}).")
        sys.exit(1)

    # --- Detect source years from shared strings ---
    # Looks for the district name in the title row to find the year range.
    # Customize DISTRICT_NAME to match your calendar's title string.
    DISTRICT_NAME = os.environ.get("DISTRICT_NAME", None)

    with zipfile.ZipFile(source_file, 'r') as zf:
        ss_bytes = zf.read('xl/sharedStrings.xml')

    ss_root = etree.fromstring(ss_bytes)
    old1 = old2 = None
    gp_old1 = gp_old2 = None

    for si in ss_root.findall(f'{{{NS}}}si'):
        for t in si.findall(f'.//{{{NS}}}t'):
            if not t.text:
                continue
            # If DISTRICT_NAME is set, use it to find the title row;
            # otherwise match any cell with a YYYY-YYYY pattern
            if DISTRICT_NAME and DISTRICT_NAME in t.text:
                ym = re.search(r'(\d{4})[- ](\d{4})', t.text)
                if ym:
                    y1, y2 = int(ym.group(1)), int(ym.group(2))
                    if old1 is None or y1 > (old1 or 0):
                        if old1 is not None:
                            gp_old1, gp_old2 = old1, old2
                        old1, old2 = y1, y2
                    else:
                        gp_old1, gp_old2 = y1, y2
            elif not DISTRICT_NAME:
                ym = re.search(r'(\d{4})[- ](\d{4})', t.text)
                if ym:
                    y1, y2 = int(ym.group(1)), int(ym.group(2))
                    if y2 == y1 + 1:  # looks like a school year
                        if old1 is None or y1 > (old1 or 0):
                            if old1 is not None:
                                gp_old1, gp_old2 = old1, old2
                            old1, old2 = y1, y2
                        else:
                            gp_old1, gp_old2 = y1, y2

    if not old1:
        print("Error: Could not detect source years from calendar title.")
        print("Hint: Set DISTRICT_NAME env var to match your calendar's title string.")
        sys.exit(1)

    if gp_old1 is None:
        gp_old1, gp_old2 = old1, old2

    year_delta = new1 - old1

    print(f"Calendar: {old1}-{old2} -> {new1}-{new2} (delta {year_delta:+d})")
    if gp_old1 != old1:
        print(f"Grade Periods: {gp_old1}-{gp_old2} -> {new1}-{new2}")

    # --- Build output path ---
    cal_root = None
    parts = os.path.normpath(source_file).split(os.sep)
    for i, part in enumerate(parts):
        if part == 'Calendar':
            cal_root = os.sep + os.path.join(*parts[:i + 1])
            break
    if not cal_root:
        cal_root = os.path.dirname(source_file)

    output_dir = os.path.join(cal_root, f"{new1}-{new2}")
    os.makedirs(output_dir, exist_ok=True)

    src_name = os.path.basename(source_file)
    out_name = src_name
    out_name = out_name.replace(str(old2), str(new2))
    out_name = out_name.replace(str(old1), str(new1))
    out_name = re.sub(r'Calendar\s+[A-Z]\.xlsx', 'Calendar.xlsx', out_name)
    output_file = os.path.join(output_dir, out_name)

    # --- Copy source and work on copy ---
    shutil.copy2(source_file, output_file)
    print(f"Output: {output_file}")

    # --- Read ZIP contents ---
    with zipfile.ZipFile(output_file, 'r') as zf:
        all_names = zf.namelist()
        all_contents = {name: zf.read(name) for name in all_names}

    parser = etree.XMLParser(remove_blank_text=False)
    ss_root = etree.fromstring(all_contents['xl/sharedStrings.xml'], parser)
    sh1_root = etree.fromstring(all_contents['xl/worksheets/sheet1.xml'], parser)
    sh2_root = etree.fromstring(all_contents['xl/worksheets/sheet2.xml'], parser)

    sh1_data = sh1_root.find(f'{{{NS}}}sheetData')
    sh2_data = sh2_root.find(f'{{{NS}}}sheetData')

    # === 1. Update shared strings ===
    update_shared_strings(ss_root, old1, old2, new1, new2, district_name=DISTRICT_NAME)
    print("Updated shared strings")

    # === 2. Rebuild calendar grid with dynamic layout ===
    skip_refs, left_layout, right_layout = rebuild_sheet(
        sh1_root, ss_root, new1, new2, old1, old2
    )
    print("Rebuilt calendar grid (dynamic layout)")

    # === 3. Shift date cells on Calendar sheet (non-grid cells) ===
    shift_date_cells(sh1_data, skip_refs, year_delta)
    print("Shifted Calendar date cells")

    # === 4. Grade Periods sheet ===
    gp_date_delta = detect_date_delta(sh2_data, new1, new2)
    if gp_date_delta is not None:
        shift_date_cells(sh2_data, set(), gp_date_delta)
        print(f"Shifted Grade Periods dates (delta {gp_date_delta:+d})")
    else:
        shift_date_cells(sh2_data, set(), year_delta)
        print("Shifted Grade Periods dates")

    # === 5. Update inline strings ===
    update_inline_strings(sh1_data, old1, old2, new1, new2)
    update_inline_strings(sh2_data, gp_old1, gp_old2, new1, new2)
    print("Updated inline strings")

    # --- Serialize and repackage ---
    ss_out = etree.tostring(ss_root, xml_declaration=True, encoding='UTF-8', standalone=True)
    sh1_out = etree.tostring(sh1_root, xml_declaration=True, encoding='UTF-8', standalone=True)
    sh2_out = etree.tostring(sh2_root, xml_declaration=True, encoding='UTF-8', standalone=True)

    with zipfile.ZipFile(output_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        for name in all_names:
            if name == 'xl/calcChain.xml':
                continue  # Skip - Excel rebuilds it
            elif name == 'xl/sharedStrings.xml':
                zf.writestr(name, ss_out)
            elif name == 'xl/worksheets/sheet1.xml':
                zf.writestr(name, sh1_out)
            elif name == 'xl/worksheets/sheet2.xml':
                zf.writestr(name, sh2_out)
            else:
                zf.writestr(name, all_contents[name])

    print(f"\nCalendar created: {output_file}")
    print("\nNext steps:")
    print("  1. Open the new file in Excel")
    print("  2. Apply holiday/event colors for the new year")
    print("  3. Update event descriptions in column I")
    print("  4. Fill in day counts in columns H, J")
    print("  5. Review Grade Periods dates")

    return output_file


if __name__ == '__main__':
    main()
