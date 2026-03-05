#!/usr/bin/env python3
"""Generate a Word document with the upcoming week's calendar events."""

import subprocess
import os
from datetime import datetime, timedelta
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

OUTPUT_DIR = os.environ.get("OUTPUT_DIR", os.path.expanduser("~/Documents"))

APPLESCRIPT = '''
set today to current date
set time of today to 0
set endDate to today + (7 * days)
set output to ""

tell application "Calendar"
    repeat with cal in calendars
        set calName to name of cal
        set evts to (every event of cal whose start date ≥ today and start date < endDate)
        repeat with evt in evts
            set evtName to summary of evt
            set evtStart to start date of evt
            set evtEnd to end date of evt
            set allDay to allday event of evt
            set evtLoc to "—"
            try
                set evtLoc to location of evt
                if evtLoc is missing value then set evtLoc to "—"
            end try
            set evtNotes to "—"
            try
                set evtNotes to description of evt
                if evtNotes is missing value then set evtNotes to "—"
            end try
            set output to output & calName & "|||" & evtName & "|||" & evtStart & "|||" & evtEnd & "|||" & allDay & "|||" & evtLoc & "|||" & evtNotes & linefeed
        end repeat
    end repeat
end tell

return output
'''

SKIP_CALENDARS = {"Birthdays", "Siri Suggestions"}

def get_events():
    result = subprocess.run(
        ["osascript", "-e", APPLESCRIPT],
        capture_output=True, text=True, timeout=60
    )
    if result.returncode != 0:
        raise RuntimeError(f"AppleScript error: {result.stderr}")

    events = []
    for line in result.stdout.strip().split("\n"):
        if not line.strip():
            continue
        parts = line.split("|||")
        if len(parts) < 7:
            continue
        cal, name, start_str, end_str, allday, location, notes = [p.strip() for p in parts]

        if cal in SKIP_CALENDARS:
            continue

        # Parse dates - AppleScript format: "Monday, February 16, 2026 at 12:00:00 AM"
        for fmt in [
            "%A, %B %d, %Y at %I:%M:%S %p",
            "%A, %B %d, %Y at %H:%M:%S",
        ]:
            try:
                start_dt = datetime.strptime(start_str, fmt)
                end_dt = datetime.strptime(end_str, fmt)
                break
            except ValueError:
                continue
        else:
            continue

        is_allday = allday.strip().lower() == "true"
        events.append({
            "calendar": cal,
            "name": name,
            "start": start_dt,
            "end": end_dt,
            "allday": is_allday,
            "location": location,
            "notes": notes,
        })

    events.sort(key=lambda e: e["start"])
    return events


def group_by_day(events):
    days = {}
    for evt in events:
        day_key = evt["start"].date()
        days.setdefault(day_key, []).append(evt)
    return days


def build_doc(events):
    doc = Document()

    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    today = datetime.now().date()
    week_end = today + timedelta(days=6)
    title = doc.add_heading(
        f"Week of {today.strftime('%B %d')} – {week_end.strftime('%B %d, %Y')}", level=0
    )
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    generated = doc.add_paragraph(f"Generated {datetime.now().strftime('%A, %B %d, %Y at %I:%M %p')}")
    generated.alignment = WD_ALIGN_PARAGRAPH.CENTER
    generated.runs[0].font.size = Pt(9)
    generated.runs[0].font.color.rgb = RGBColor(128, 128, 128)

    days = group_by_day(events)

    for i in range(7):
        day_date = today + timedelta(days=i)
        day_label = day_date.strftime("%A, %B %d")

        heading = doc.add_heading(day_label, level=2)
        heading.runs[0].font.color.rgb = RGBColor(0, 51, 102)

        day_events = days.get(day_date, [])

        if not day_events:
            p = doc.add_paragraph("No events scheduled.")
            p.runs[0].font.italic = True
            p.runs[0].font.color.rgb = RGBColor(128, 128, 128)
            continue

        for evt in day_events:
            if evt["allday"]:
                time_str = "All Day"
            else:
                time_str = f"{evt['start'].strftime('%-I:%M %p')} – {evt['end'].strftime('%-I:%M %p')}"

            p = doc.add_paragraph()
            time_run = p.add_run(f"{time_str}  ")
            time_run.bold = True
            time_run.font.size = Pt(11)

            name_run = p.add_run(evt["name"])
            name_run.font.size = Pt(11)

            if evt["calendar"] not in ("Calendar",):
                cal_run = p.add_run(f"  [{evt['calendar']}]")
                cal_run.font.size = Pt(9)
                cal_run.font.color.rgb = RGBColor(128, 128, 128)

            if evt["location"] != "—":
                loc_text = evt["location"]
                # Clean up Teams meeting locations
                if "Microsoft Teams Meeting" in loc_text:
                    loc_text = loc_text.replace("Microsoft Teams Meeting; ", "").replace("Microsoft Teams Meeting", "Teams Meeting")
                    if not loc_text.strip():
                        loc_text = "Teams Meeting"
                loc_p = doc.add_paragraph()
                loc_p.paragraph_format.space_before = Pt(0)
                loc_p.paragraph_format.space_after = Pt(2)
                loc_p.paragraph_format.left_indent = Inches(0.25)
                loc_run = loc_p.add_run(f"Location: {loc_text}")
                loc_run.font.size = Pt(10)
                loc_run.font.color.rgb = RGBColor(100, 100, 100)

    return doc


def main():
    print("Fetching calendar events...")
    events = get_events()
    print(f"Found {len(events)} events.")

    doc = build_doc(events)

    today = datetime.now().date()
    filename = f"Weekly Calendar {today.strftime('%Y-%m-%d')}.docx"
    filepath = os.path.join(OUTPUT_DIR, filename)
    doc.save(filepath)
    print(f"Saved to {filepath}")


if __name__ == "__main__":
    main()
