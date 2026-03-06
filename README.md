# School Calendar Tools

Tools that reduce school calendar production from a multi-day manual process to a single command. The calendar shifter preserves all Excel formatting (merged cells, colors, borders, print areas) that standard libraries destroy, and the weekly calendar generator turns macOS Calendar events into a formatted Word document automatically.

Built for macOS.

## The Problem with openpyxl and School Calendars

School district calendars in Excel are heavily formatted: merged cells, custom fonts, colored day cells, border patterns, print areas, and multiple sheets (calendar + grade periods). When you open one of these files with openpyxl and save it, the formatting breaks. Specifically, `font.family` values that openpyxl doesn't handle cause crashes or silent data corruption.

The solution: skip openpyxl entirely and work directly with the Excel file's XML.

## new_calendar.py

Shifts a school calendar Excel file to a new school year by manipulating the underlying ZIP/XML structure.

### How It Works

Excel .xlsx files are ZIP archives containing XML files. This script:

1. **Reads the ZIP** contents without modifying `xl/styles.xml` (preserving all formatting)
2. **Parses shared strings** (`xl/sharedStrings.xml`) to find and update year references
3. **Rebuilds the calendar grid** using Python's `calendar` module for correct day-of-week alignment
4. **Dynamically allocates rows** (5 or 6 weeks per month depending on the year)
5. **Shifts date serial numbers** in non-grid cells (events, grade period boundaries)
6. **Preserves everything else**: fonts, fills, borders, merged cells, print settings, column widths, conditional formatting

### Usage

```bash
python3 new_calendar.py "School Calendar 2025-2026.xlsx" 2026-2027
```

The script auto-detects the source years from the spreadsheet title, calculates the delta, and produces a new file with the correct calendar grid.

You can optionally set `DISTRICT_NAME` as an environment variable to help the script find the title row. If your calendar title contains something like "SPRINGFIELD CITY SCHOOLS 2025-2026", set:

```bash
DISTRICT_NAME="SPRINGFIELD" python3 new_calendar.py "Calendar.xlsx" 2026-2027
```

Without `DISTRICT_NAME`, the script matches any cell containing a consecutive year range (e.g., 2025-2026).

### Key Design Decisions

- **lxml, not openpyxl**: Direct XML manipulation avoids the font.family crash
- **Dynamic layout**: Uses `calendar.Calendar(firstweekday=6)` (Sunday-first) to compute exact row counts
- **Style preservation**: References existing style indices from the template rather than creating new styles
- **calcChain.xml removal**: Excel rebuilds the formula chain on first open, so we skip it

## weekly_calendar.py

Generates a Word document with the upcoming week's calendar events from macOS Calendar.app.

### How It Works

1. Runs an AppleScript to query Calendar.app for events in the next 7 days
2. Parses the AppleScript output (pipe-delimited format)
3. Groups events by day
4. Generates a formatted Word document using python-docx

### Usage

```bash
python3 weekly_calendar.py
```

Output: `Weekly Calendar YYYY-MM-DD.docx` in the output directory.

Set `OUTPUT_DIR` to control where the file is saved (defaults to `~/Documents`):

```bash
OUTPUT_DIR=~/Desktop python3 weekly_calendar.py
```

## Impact

- **Calendar production reduced from days to seconds**: what previously required manually rebuilding a 12-month grid with correct day alignment now runs as a single command
- **Zero formatting loss**: every font, color, border, merged cell, and print setting survives the year shift, eliminating hours of manual reformatting
- **Any district can use it**: the script auto-detects year references and works with any Excel calendar layout, not just one specific template
- **Weekly calendar automation** eliminates the Monday morning routine of manually compiling the week's events

## Requirements

- macOS (Calendar.app access for weekly_calendar.py)
- Python 3.8+
- lxml (for new_calendar.py)
- python-docx (for weekly_calendar.py)

## License

MIT
