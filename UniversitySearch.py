#!/usr/bin/env python3
"""
College Tracker
---------------
Auto-generates a formatted Excel comparison sheet for US universities.
All data is fetched from Claude AI in a single API call.

Setup:
  1. Get your Anthropic API key at: https://console.anthropic.com/
  2. Set it below (or as environment variable ANTHROPIC_API_KEY)
  3. Edit the UNIVERSITIES list
  4. Run: python college_tracker.py

Output: college_tracker.xlsx
"""

import os, json, time, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── CONFIG ────────────────────────────────────────────────────────────────────

ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY", "THE KEY SHOULD BE PASTED HERE")

UNIVERSITIES = [
    "Northwestern University",
    "Caltech",
    "UChicago",
    "UC Berkeley",
    "UPenn",
    "UCLA",
    "Rice University",
    "Vanderbilt University",
    "Notre Dame",
    "UNC Chapel Hill",
    "University of Virginia",
    "University of Rochester",
    "University of Miami",
    # Add or remove universities here ↑
]

OUTPUT_FILE = "college_tracker.xlsx"

# ── CLAUDE API ────────────────────────────────────────────────────────────────

CLAUDE_PROMPT = """Return ONLY a JSON array — one object per university, in the same order as the input list. No explanation, no markdown fences, just the raw JSON array.

Universities: {universities}

Each object must have exactly these keys:
{{"university":"name as given","acceptance_rate":"e.g. 7.2% or N/A","sat_range":"e.g. 1510-1580 or N/A","act_range":"e.g. 34-36 or N/A","tuition":"e.g. $63,456 or N/A","enrollment":"e.g. 11,500 or N/A","need_blind_international":"Yes|No|Partial","meets_100pct_need":"Yes|No","merit_scholarships_intl":"Yes|No|Limited","merit_scholarship_name":"name or N/A","ed_deadline":"e.g. Nov 1 or N/A","ea_deadline":"e.g. Nov 1 or N/A","rd_deadline":"e.g. Jan 1","num_supplements":0,"cs_usnews_rank":"e.g. #4 or N/A","ai_ml_strengths":"one sentence","intl_aid_note":"one sentence","questbridge":"Yes|No"}}"""


def extract_json(text: str):
    text = text.strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        pass
    for start_char, end_char in [("[", "]"), ("{", "}")]:
        start = text.find(start_char)
        end   = text.rfind(end_char) + 1
        if start != -1 and end > start:
            try:
                return json.loads(text[start:end])
            except json.JSONDecodeError:
                pass
    return None


def fetch_all_claude_data(university_names: list) -> dict:
    import anthropic
    client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)
    prompt = CLAUDE_PROMPT.format(universities=", ".join(university_names))

    for attempt in range(3):
        try:
            print("  → Claude (single batch call for all universities)...")
            response = client.messages.create(
                model="claude-sonnet-4-6",
                max_tokens=5000,
                messages=[{"role": "user", "content": prompt}]
            )
            raw = "".join(
                block.text for block in response.content if hasattr(block, "text")
            )
            result = extract_json(raw)
            if isinstance(result, list):
                return {item["university"]: item for item in result if "university" in item}
            elif isinstance(result, dict):
                return {result.get("university", university_names[0]): result}
            else:
                print("  ⚠ Could not parse Claude batch response")
                return {}
        except Exception as e:
            if "429" in str(e) and attempt < 2:
                wait = 30 * (attempt + 1)
                print(f"  ⏳ Rate limited, waiting {wait}s...")
                time.sleep(wait)
            else:
                print(f"  ⚠ Claude error: {e}")
                return {}
    return {}


# ── EXCEL BUILDER ─────────────────────────────────────────────────────────────

C_DARK_BLUE  = "1E3A5F"
C_LIGHT_BLUE = "D6E4F0"
C_GREEN      = "D4EDDA"
C_RED        = "FADBD8"
C_YELLOW     = "FEF9E7"
C_WHITE      = "FFFFFF"

HEADERS = [
    ("University",                    30),
    ("Acceptance Rate",               16),
    ("SAT Range (25–75)",             18),
    ("ACT Range (25–75)",             18),
    ("Annual Tuition (OOS)",          20),
    ("Enrollment",                    12),
    ("Need-Blind (Intl)?",            18),
    ("Meets 100% Need?",              17),
    ("Merit Scholarships (Intl)?",    24),
    ("Merit Scholarship Name",        24),
    ("QuestBridge Partner?",          20),
    ("Intl Aid Note",                 40),
    ("ED Deadline",                   14),
    ("EA Deadline",                   14),
    ("RD Deadline",                   14),
    ("# Supplemental Essays",         22),
    ("CS/AI US News Rank",            20),
    ("AI/ML Program Strengths",       50),
]


def cell_style(ws, row, col, value,
               bold=False, bg=None, font_color="000000",
               wrap=False, h_align="center", border=True):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name="Arial", bold=bold, color=font_color, size=10)
    cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=wrap)
    if bg:
        cell.fill = PatternFill("solid", start_color=bg)
    if border:
        thin = Side(style="thin", color="CCCCCC")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    return cell


def row_bg(row_idx):
    return C_LIGHT_BLUE if row_idx % 2 == 0 else C_WHITE


def aid_color(val: str):
    v = (val or "").lower()
    if "yes" in v:                        return C_GREEN
    if "no" in v:                         return C_RED
    if "partial" in v or "limited" in v:  return C_YELLOW
    return None


def build_excel(data: list, output_path: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "College Comparison"
    ws.freeze_panes = "B2"

    # Header row
    for col, (name, width) in enumerate(HEADERS, start=1):
        cell_style(ws, 1, col, name, bold=True, bg=C_DARK_BLUE,
                   font_color=C_WHITE, h_align="center")
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[1].height = 36

    # Data rows
    for row_idx, d in enumerate(data, start=2):
        cl  = d.get("claude", {})
        bg  = row_bg(row_idx)

        def c(col, value, wrap=False, h_align="left", bg_override=None):
            cell_style(ws, row_idx, col, value,
                       bg=bg_override or bg, wrap=wrap, h_align=h_align)

        need_blind = cl.get("need_blind_international", "N/A")
        meets_100  = cl.get("meets_100pct_need", "N/A")
        merit      = cl.get("merit_scholarships_intl", "N/A")

        c(1,  d["name"],                                    h_align="left")
        c(2,  cl.get("acceptance_rate", "N/A"),             h_align="center")
        c(3,  cl.get("sat_range", "N/A"),                   h_align="center")
        c(4,  cl.get("act_range", "N/A"),                   h_align="center")
        c(5,  cl.get("tuition", "N/A"),                     h_align="center")
        c(6,  cl.get("enrollment", "N/A"),                  h_align="center")
        c(7,  need_blind, h_align="center",                 bg_override=aid_color(need_blind) or bg)
        c(8,  meets_100,  h_align="center",                 bg_override=aid_color(meets_100) or bg)
        c(9,  merit,      h_align="center",                 bg_override=aid_color(merit) or bg)
        c(10, cl.get("merit_scholarship_name", "N/A"),      h_align="left")
        c(11, cl.get("questbridge", "N/A"),                 h_align="center")
        c(12, cl.get("intl_aid_note", "N/A"),               wrap=True, h_align="left")
        c(13, cl.get("ed_deadline", "N/A"),                 h_align="center")
        c(14, cl.get("ea_deadline", "N/A"),                 h_align="center")
        c(15, cl.get("rd_deadline", "N/A"),                 h_align="center")
        c(16, str(cl.get("num_supplements", "N/A")),        h_align="center")
        c(17, cl.get("cs_usnews_rank", "N/A"),              h_align="center")
        c(18, cl.get("ai_ml_strengths", "N/A"),             wrap=True, h_align="left")

        ws.row_dimensions[row_idx].height = 52

    # Legend sheet
    lg = wb.create_sheet("Legend & Notes")
    lg["A1"].value = "Legend & Notes"
    lg["A1"].font = Font(bold=True, size=14, name="Arial")
    legend = [
        ("COLOR LEGEND", None),
        ("Green",   "= Yes / Favorable"),
        ("Red",     "= No / Unfavorable"),
        ("Yellow",  "= Partial / Limited"),
        ("", None),
        ("COLUMN NOTES", None),
        ("Need-Blind (Intl)?",        "Whether applying for aid affects your admission decision as an international student."),
        ("Meets 100% Need?",          "If admitted, does the school cover your full demonstrated financial need?"),
        ("Merit Scholarships (Intl)", "Whether named merit-based scholarships exist for international undergrads."),
        ("QuestBridge",               "Program connecting high-achieving low-income students with top colleges. Separate application."),
        ("SAT Range",                 "25th-75th percentile composite of enrolled students."),
        ("CS/AI US News Rank",        "US News & World Report CS graduate program ranking (best proxy for undergrad quality)."),
        ("# Supplemental Essays",     "Essays beyond the Common App personal statement."),
    ]
    for i, (label, note) in enumerate(legend, start=3):
        lg.cell(row=i, column=1, value=label).font = Font(bold=True, name="Arial", size=10)
        if note:
            cell = lg.cell(row=i, column=2, value=note)
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(wrap_text=True)
    lg.column_dimensions["A"].width = 28
    lg.column_dimensions["B"].width = 70

    wb.save(output_path)
    print(f"\n✅ Saved: {output_path}")


# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    if ANTHROPIC_API_KEY == "YOUR_ANTHROPIC_KEY_HERE":
        print("⚠ No Anthropic API key set. Get one at https://console.anthropic.com/")
        sys.exit(1)

    claude_data = fetch_all_claude_data(UNIVERSITIES)

    all_data = []
    for name in UNIVERSITIES:
        cl = claude_data.get(name) or {}
        all_data.append({"name": name, "claude": cl})

    print("\nBuilding Excel file...")
    build_excel(all_data, OUTPUT_FILE)
    print(f"Done! Open {OUTPUT_FILE} to view your college tracker.")


if __name__ == "__main__":
    main()