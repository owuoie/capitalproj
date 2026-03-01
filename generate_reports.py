#!/usr/bin/env python3
"""Generate classroom improvement request reports.

Reads the raw CSV of faculty submissions, produces:
  1. An Excel workbook with raw data, normalized items, and summaries
  2. A PDF report for reading/distribution

Usage:
    python generate_reports.py
"""

import csv
import os
from collections import defaultdict
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    Image,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
    PageBreak,
    KeepTogether,
    HRFlowable,
)

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(
    BASE_DIR, "data", "classroom-improvement-requests-spring-2026-as-of-2026-02-26.csv"
)
PDF_PATH = os.path.join(
    BASE_DIR,
    "reports",
    "classroom-improvement-requests-spring-2026-as-of-2026-02-26.pdf",
)
CAPITAL_XLSX_PATH = os.path.join(
    BASE_DIR,
    "reports",
    "classroom-capital-projects-spring-2026.xlsx",
)
WORK_TICKETS_XLSX_PATH = os.path.join(
    BASE_DIR,
    "reports",
    "classroom-work-tickets-spring-2026.xlsx",
)
DEPT_CAPITAL_XLSX_PATH = os.path.join(
    BASE_DIR,
    "reports",
    "departmental-capital-projects-spring-2026.xlsx",
)
DEPT_WORK_TICKETS_XLSX_PATH = os.path.join(
    BASE_DIR,
    "reports",
    "departmental-work-tickets-spring-2026.xlsx",
)
MD_PATH = os.path.join(
    BASE_DIR,
    "reports",
    "classroom-improvement-requests-spring-2026-as-of-2026-02-26.md",
)
HTML_PATH = os.path.join(
    BASE_DIR,
    "reports",
    "classroom-improvement-requests-spring-2026-as-of-2026-02-26.html",
)
LOGO_PATH = os.path.join(BASE_DIR, "assets", "owu-logo-red.png")

# ---------------------------------------------------------------------------
# Categories
# ---------------------------------------------------------------------------
CATEGORIES = [
    "AV/Technology",
    "Clocks",
    "Furniture & Seating",
    "Whiteboards & Boards",
    "Blinds & Windows",
    "Flooring & Carpet",
    "HVAC",
    "Ceiling, Walls & Paint",
    "Plumbing & Water",
    "Lighting & Electrical",
    "Room Layout & Design",
    "Security & Safety",
    "Accessibility",
    "Computers & Equipment",
    "Other",
]

# ---------------------------------------------------------------------------
# Building code mapping
# ---------------------------------------------------------------------------
BUILDING_CODES = {
    "HWCC": "Hamilton-Williams",
    "SCSC": "Science Center",
    "STUR": "Sturges",
    "CORN": "Corns",
    "SQ": "Simpson Querry",
    "EDG": "Edgar",
    "UNIV": "University",
    "MERR": "Merrick",
    "SANB": "Sanborn Hall",
    "CHAP": "Chappelear Drama Center",
    "ELL": "Elliott",
}

# ---------------------------------------------------------------------------
# OWU Brand Colors
# ---------------------------------------------------------------------------
OWU_BLACK = "#1E1E1E"
OWU_RED = "#A71930"
OWU_RED_BRIGHT = "#D52B1E"
OWU_GRAY = "#777777"
OWU_GRAY_LIGHT = "#E9EAEA"

# ---------------------------------------------------------------------------
# Hand-curated normalized data
# ---------------------------------------------------------------------------
NORMALIZED_ITEMS = [
    # === HWCC 312 ===
    {"building_name": "Hamilton-Williams", "building_code": "HWCC", "room": "312", "category": "Other", "description": "No specific improvement identified ('Why would I teach here?')", "submitter": "Dale Brugh", "date": "2026-01-21", "notes": "Non-actionable entry"},

    # === SCSC 351 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "351", "category": "Other", "description": "Noting the computer lab (351) is now available on the form", "submitter": "Dale Brugh", "date": "2026-01-21", "notes": "Informational only, not an improvement request"},

    # === STUR 108 ===
    {"building_name": "Sturges", "building_code": "STUR", "room": "108", "category": "Blinds & Windows", "description": "Window blinds are broken (cannot raise/lower largest south-facing blind) and do not block sunlight well enough for projections", "submitter": "Stephanie Merkel", "date": "2026-01-21", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "108", "category": "Furniture & Seating", "description": "Desks are 30+ years old, smallish for laptops, some cracking, students find them uncomfortable and too small. No left-handed desks", "submitter": "Stephanie Merkel", "date": "2026-01-21", "notes": ""},

    # === SCSC 176 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "176", "category": "AV/Technology", "description": "AV cord from wall to laptop won't stay connected; screws don't work. Does not project red color. Only AV adapter available; Epsilon wireless software is obscure and not posted in room", "submitter": "Chris Modica", "date": "2026-01-21", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "176", "category": "AV/Technology", "description": "Projector still uses serial port with integrated headphone cable; pins break easily. Need HDMI upgrade. Multiple adapters needed across department", "submitter": "Shala Hankison", "date": "2026-01-21", "notes": ""},

    # === CORN 303 ===
    {"building_name": "Corns", "building_code": "CORN", "room": "303", "category": "HVAC", "description": "Air system runs constantly and is very loud; hard for students in back to hear. Fan mode likely stuck on", "submitter": "Chris Modica", "date": "2026-01-21", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "303", "category": "HVAC", "description": "Heating/cooling unit noise makes it hard for front-row students to hear instructor", "submitter": "Maurica Jo Ingles", "date": "2026-01-26", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "303", "category": "Computers & Equipment", "description": "Instructor needs Apple laptop with Adobe Creative Suite and AirPlay for wireless screen sharing. Desktop PC forces instructor to remain seated behind monitor", "submitter": "Maurica Jo Ingles", "date": "2026-01-26", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "303", "category": "AV/Technology", "description": "Need louder speaker and classroom speaker system so students can hear audio/video and instructor voice during demonstrations", "submitter": "Maurica Jo Ingles", "date": "2026-01-26", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "303", "category": "Clocks", "description": "Clock has stopped working (may just need battery)", "submitter": "Michael Stevenson", "date": "2026-02-02", "notes": ""},

    # === SCSC 161 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "161", "category": "AV/Technology", "description": "HDMI cord stopped working. VGA cord available as alternative", "submitter": "Chelsea Vadnie", "date": "2026-01-21", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "161", "category": "Furniture & Seating", "description": "Many original hinged chairs are loose, squeaky (need lubrication), or have fallen off hinges. Mixed seating situation for 48 seats. Need complete seating solution", "submitter": "Brad Trees", "date": "2026-01-30", "notes": ""},

    # === SQ 124, 125, 126 ===
    {"building_name": "Simpson Querry", "building_code": "SQ", "room": "124", "category": "Whiteboards & Boards", "description": "White board needed on the East wall (beside the TV)", "submitter": "Wendi Kay", "date": "2026-01-21", "notes": ""},
    {"building_name": "Simpson Querry", "building_code": "SQ", "room": "125", "category": "Whiteboards & Boards", "description": "White board needed on the East wall (beside the TV)", "submitter": "Wendi Kay", "date": "2026-01-21", "notes": ""},
    {"building_name": "Simpson Querry", "building_code": "SQ", "room": "126", "category": "Whiteboards & Boards", "description": "White board needed on the East wall (beside the TV)", "submitter": "Wendi Kay", "date": "2026-01-21", "notes": ""},

    # === SCSC 385 (submitted as 389) ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "385", "category": "Clocks", "description": "Clock has shown wildly incorrect time for about 30 years", "submitter": "Harold Wiebe", "date": "2026-01-21", "notes": "Submitted as Room 389 but submitter states it's actually 385 (385 wasn't on the dropdown)"},

    # === SCSC 377 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "377", "category": "Clocks", "description": "Broken clock in back of classroom", "submitter": "Benjamin Douglas", "date": "2026-01-21", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "377", "category": "Whiteboards & Boards", "description": "Dry erase board needs new erasers", "submitter": "Benjamin Douglas", "date": "2026-01-21", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "377", "category": "AV/Technology", "description": "Projector remote does not activate or get any response from the projector", "submitter": "Benjamin Douglas", "date": "2026-01-21", "notes": ""},

    # === EDG 121 ===
    {"building_name": "Edgar", "building_code": "EDG", "room": "121", "category": "AV/Technology", "description": "Computer connection at podium located halfway back into classroom; must stand among students to operate. Clicker doesn't always work", "submitter": "Benjamin Douglas", "date": "2026-01-21", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "121", "category": "Flooring & Carpet", "description": "Carpet needs to be stretched; bunched at front of room, tripping hazard", "submitter": "Sarah Kaka", "date": "2026-02-09", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "121", "category": "Whiteboards & Boards", "description": "Want whiteboards around walls (like Edgar 128). Chalkboards covered by large projection screen. Would like whiteboard on side wall", "submitter": "Sarah Kaka", "date": "2026-02-09", "notes": "Also requested by Bona Kang"},
    {"building_name": "Edgar", "building_code": "EDG", "room": "121", "category": "Whiteboards & Boards", "description": "Add about 4 whiteboards around walls (remove bulletin board if needed). Projection screen covers almost entire chalkboard", "submitter": "Bona Kang", "date": "2026-01-30", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "121", "category": "Furniture & Seating", "description": "Need more space for instructor to move through chairs (40+ chairs). Would eventually like modular group tables/chairs like Edgar 128", "submitter": "Bona Kang", "date": "2026-01-30", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "121", "category": "Clocks", "description": "Room may not have a clock; wants analog clocks in every classroom", "submitter": "Bona Kang", "date": "2026-01-30", "notes": ""},

    # === UNIV 207 ===
    {"building_name": "University", "building_code": "UNIV", "room": "207", "category": "Lighting & Electrical", "description": "Only one light switch; need ability to turn front lights off while leaving classroom lights on (glare on screen)", "submitter": "Tine Rassalle", "date": "2026-01-22", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "207", "category": "Blinds & Windows", "description": "Blinds are flimsy and need replacement", "submitter": "Tine Rassalle", "date": "2026-01-22", "notes": "Also noted by Colvin"},
    {"building_name": "University", "building_code": "UNIV", "room": "207", "category": "Lighting & Electrical", "description": "Only two outlets in entire room; students need outlets for laptops", "submitter": "Tine Rassalle", "date": "2026-01-22", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "207", "category": "Blinds & Windows", "description": "Windows in bad shape (building-wide issue). Need new blinds", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": "Building-wide window issue"},
    {"building_name": "University", "building_code": "UNIV", "room": "207", "category": "Furniture & Seating", "description": "Replace student desks with modern functional chairs with wheels", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === UNIV 314 ===
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "Clocks", "description": "No clock in room", "submitter": "Tine Rassalle", "date": "2026-01-22", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "Ceiling, Walls & Paint", "description": "Paint is peeling, carpet is old. Needs complete refresh", "submitter": "Tine Rassalle", "date": "2026-01-22", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "AV/Technology", "description": "Replace roll-down projection screen with 65-75 inch monitor. Implement AirPlay screen mirroring", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "Other", "description": "Remove transparency projector, old fan, table top podium. Empty cabinets of old books", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "Flooring & Carpet", "description": "Replace carpet", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "Furniture & Seating", "description": "Replace student desks with modern movable chairs. Replace instructor desk (old and heavy) with lighter modern one", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "Whiteboards & Boards", "description": "More whiteboards instead of chalkboards", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "314", "category": "Accessibility", "description": "University Hall needs to be accessible for 2nd and 3rd floor classrooms. Stairwell ramp is broken", "submitter": "Bona Kang", "date": "2026-01-30", "notes": "Building-wide accessibility issue"},

    # === STUR 109 ===
    {"building_name": "Sturges", "building_code": "STUR", "room": "109", "category": "Clocks", "description": "Working clock needed", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "109", "category": "Whiteboards & Boards", "description": "Bulletin board needed. Maybe a whiteboard (likes chalkboards but some prefer whiteboards; perhaps one of each)", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "109", "category": "Furniture & Seating", "description": "A couple of left-hand desks needed", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "109", "category": "AV/Technology", "description": "Longer cable (including anti-theft cable) needed on computer", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "109", "category": "Blinds & Windows", "description": "Blinds on east window do not close properly", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},

    # === STUR 005 ===
    {"building_name": "Sturges", "building_code": "STUR", "room": "005", "category": "Clocks", "description": "Working clock needed", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "005", "category": "Whiteboards & Boards", "description": "Bulletin board needed. Whiteboard to supplement chalkboards (prefers keeping chalkboards)", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "005", "category": "Flooring & Carpet", "description": "Repair floor in back of room near east wall, then recarpet", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "005", "category": "Other", "description": "Put identifying numbers above the northeast entrance door", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "005", "category": "Furniture & Seating", "description": "Repair a few desks and remove the excess one", "submitter": "r blake michael", "date": "2026-01-22", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "005", "category": "Other", "description": "Wants to meet in person to discuss rooms 005, 009, and 109", "submitter": "randall blake MICHAEL", "date": "2026-02-06", "notes": "Not a specific improvement request"},

    # === SCSC 244 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "244", "category": "Clocks", "description": "Clock was never correct last semester", "submitter": "Dave Markwardt", "date": "2026-01-22", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "244", "category": "AV/Technology", "description": "Projector screen won't stay down (secured with string/rope and carabiner). Projector covers most of chalkboard", "submitter": "Dave Markwardt", "date": "2026-01-22", "notes": "Also reported by Suria and Tomcho"},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "244", "category": "Furniture & Seating", "description": "Tables are super heavy and not intended to be moved. Need lighter wheeled tables like Merrick classrooms for flexible teaching styles", "submitter": "Dave Markwardt", "date": "2026-01-22", "notes": "Same issue in 2 other 2nd-floor SCSC classrooms (ENVS/PSYC area)"},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "244", "category": "AV/Technology", "description": "Need HDMI with sound transmission. Currently VGA with external speakers only", "submitter": "Andrea Suria", "date": "2026-01-26", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "244", "category": "Furniture & Seating", "description": "Broken chairs", "submitter": "Kayce Tomcho", "date": "2026-01-29", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "244", "category": "Lighting & Electrical", "description": "Not enough outlets for student use", "submitter": "Kayce Tomcho", "date": "2026-01-29", "notes": ""},

    # === SCSC 261 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "261", "category": "Clocks", "description": "Clock in this room is wrong", "submitter": "Ashley Hejmanowski", "date": "2026-01-22", "notes": ""},

    # === SCSC 361 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "361", "category": "Clocks", "description": "Clock in this lab is wrong", "submitter": "Ashley Hejmanowski", "date": "2026-01-22", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "361", "category": "Other", "description": "Loose cove molding on left side of large hood in back", "submitter": "Ashley Hejmanowski", "date": "2026-01-22", "notes": ""},

    # === MERR 201 ===
    {"building_name": "Merrick", "building_code": "MERR", "room": "201", "category": "Furniture & Seating", "description": "Seating makes it difficult for students to take notes. Need moveable desks like room 203", "submitter": "Ashley Biser", "date": "2026-01-23", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "201", "category": "Clocks", "description": "Working clocks needed", "submitter": "Ashley Biser", "date": "2026-01-23", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "201", "category": "Furniture & Seating", "description": "Change couch/lounge seats into more traditional desks or tables", "submitter": "brianna mack", "date": "2026-01-26", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "201", "category": "Furniture & Seating", "description": "Replace modular sofa/seat furniture with rolling seats with desks. Current furniture is hard to move and wastes space", "submitter": "Susan Gunasti", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "201", "category": "Clocks", "description": "Add a clock", "submitter": "Susan Gunasti", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "201", "category": "Ceiling, Walls & Paint", "description": "Mold on ceiling, some of which is black. Check for water leak", "submitter": "Susan Gunasti", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "201", "category": "Furniture & Seating", "description": "Different seating needed; couches/armchairs with spindly desks are not functional. Regular desks would be better", "submitter": "Franchesca Nestor", "date": "2026-01-27", "notes": ""},

    # === MERR 202 ===
    {"building_name": "Merrick", "building_code": "MERR", "room": "202", "category": "Clocks", "description": "Needs a working clock that keeps correct time", "submitter": "Ashley Biser", "date": "2026-01-23", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "202", "category": "Clocks", "description": "Clock that works for more than 2 seconds and keeps correct time", "submitter": "Susan Gunasti", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "202", "category": "Ceiling, Walls & Paint", "description": "Drop ceiling bracket has come apart and could potentially fall. Some tiles appear moldy", "submitter": "Ashley R. Kennard", "date": "2026-02-01", "notes": ""},

    # === MERR 203 ===
    {"building_name": "Merrick", "building_code": "MERR", "room": "203", "category": "AV/Technology", "description": "Screen too small; students at far end can't read even very large text. Need larger screen or additional screen at opposite end", "submitter": "Lusie Cuskey", "date": "2026-01-27", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "203", "category": "Clocks", "description": "Add a clock", "submitter": "Susan Gunasti", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "203", "category": "Furniture & Seating", "description": "Add tables; fix furniture layout. Students sit along perimeter with dead space in center; too far from front to see", "submitter": "Susan Gunasti", "date": "2026-01-30", "notes": ""},

    # === MERR 204 ===
    {"building_name": "Merrick", "building_code": "MERR", "room": "204", "category": "Clocks", "description": "Clock that keeps accurate time needed", "submitter": "Susan Gunasti", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "204", "category": "Clocks", "description": "Install clock on wall (window or opposite side)", "submitter": "Bona Kang", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "204", "category": "Furniture & Seating", "description": "Change default table arrangement to small groups (5 groups of 4-6). Current conference format not ideal for pedagogy", "submitter": "Bona Kang", "date": "2026-01-30", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "204", "category": "AV/Technology", "description": "TVs hung too low; hard to see from back of long room. Had 4 synced TVs, now has 2 unsynced TVs and 2 holes in wall. Restore 4 synced TVs", "submitter": "Bona Kang", "date": "2026-01-30", "notes": "Also reported by Kennard"},
    {"building_name": "Merrick", "building_code": "MERR", "room": "204", "category": "AV/Technology", "description": "Used to have 4 synced TVs, now 2 holes and 2 unsynced TVs. Need 4 synced TVs again", "submitter": "Ashley R. Kennard", "date": "2026-01-31", "notes": ""},
    {"building_name": "Merrick", "building_code": "MERR", "room": "204", "category": "Blinds & Windows", "description": "One blind on far end stuck in one position", "submitter": "Bona Kang", "date": "2026-01-30", "notes": ""},

    # === SCSC 389 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "389", "category": "AV/Technology", "description": "HDMI cable not securely attached to wall connection; easily pulled out accidentally", "submitter": "Nicole Kelbick", "date": "2026-01-23", "notes": "Submitter is new, confirmed room 389 (above Hobson Library)"},

    # === SCSC 164 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "164", "category": "AV/Technology", "description": "New projector needed; current one has very poor resolution and ghost image. Needs HDMI cable (currently only VGA)", "submitter": "Laura Tuhela-Reuning", "date": "2026-01-23", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "164", "category": "AV/Technology", "description": "Need HDMI connection to projector; currently only old VGA connection", "submitter": "Barbara Andereck", "date": "2026-02-04", "notes": ""},

    # === STUR 009 ===
    {"building_name": "Sturges", "building_code": "STUR", "room": "009", "category": "Ceiling, Walls & Paint", "description": "Replacement of 12 ceiling tiles badly water-damaged from prior leak", "submitter": "Patricia DeMarco & Zack Long", "date": "2026-01-26", "notes": ""},
    {"building_name": "Sturges", "building_code": "STUR", "room": "009", "category": "Flooring & Carpet", "description": "Replacement of 6 carpet squares for dark visible stain that doesn't steam clean", "submitter": "Patricia DeMarco & Zack Long", "date": "2026-01-26", "notes": "Same carpet squares can be purchased"},
    {"building_name": "Sturges", "building_code": "STUR", "room": "009", "category": "Room Layout & Design", "description": "Extremely poorly planned layout. Projector aimed at wrong screen (blocked by electronic peninsula). Peninsula poorly placed with indistinguishable switches, USB/door conflict, short mouse cord. Room needs deep revision", "submitter": "randall blake MICHAEL", "date": "2026-02-06", "notes": ""},

    # === UNIV 218 ===
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "HVAC", "description": "Need A/C or fans that students can hear over", "submitter": "brianna mack", "date": "2026-01-26", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "Other", "description": "World maps are very dated; need new ones", "submitter": "Franchesca Nestor", "date": "2026-01-27", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "Blinds & Windows", "description": "Broken window needs replacement", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "HVAC", "description": "Room needs air conditioning", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "Whiteboards & Boards", "description": "Replace chalk boards with white boards", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "Furniture & Seating", "description": "Replace student desks with movable chairs. Replace teacher desk (old and heavy) with lighter modern one", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "Flooring & Carpet", "description": "New carpet needed", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "Blinds & Windows", "description": "New window blinds needed", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "Other", "description": "Remove transparency projector. New screen needed", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "218", "category": "AV/Technology", "description": "Projector awful: fuzzy double-vision effect, not big or bright enough for the room", "submitter": "Danielle Hamill", "date": "2026-02-18", "notes": "From when she taught there last semester"},

    # === SCSC 151 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "151", "category": "Furniture & Seating", "description": "One swivel chair detached from floor/desk in first row (sitting in corner)", "submitter": "Andrea Suria", "date": "2026-01-26", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "151", "category": "AV/Technology", "description": "Need HDMI instead of VGA, or at least VGA to USB-C / VGA-HDMI adapters provided in room", "submitter": "Kayce Tomcho", "date": "2026-01-29", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "151", "category": "Furniture & Seating", "description": "Some chairs and outlets broken. Students dislike chairs connected to neighbors but like the workspace", "submitter": "Kayce Tomcho", "date": "2026-01-29", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "151", "category": "Whiteboards & Boards", "description": "Chalkboards are fine but whiteboards would be better", "submitter": "Kayce Tomcho", "date": "2026-01-29", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "151", "category": "Furniture & Seating", "description": "Several broken chairs (not attached to bench or too wobbly to sit on)", "submitter": "Danielle Hamill", "date": "2026-02-18", "notes": ""},

    # === SCSC 349 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "349", "category": "Plumbing & Water", "description": "Ceilings frequently leak/flood; leaks at least once a year not always linked to weather. Large unexplained downpour Dec 2025. Building-wide issue", "submitter": "Andrea Suria", "date": "2026-01-26", "notes": "Building-wide Science Center ceiling leak issue"},

    # === UNIV 220 ===
    {"building_name": "University", "building_code": "UNIV", "room": "220", "category": "HVAC", "description": "Cooling doesn't work and is too loud to hear over", "submitter": "Franchesca Nestor", "date": "2026-01-27", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "220", "category": "AV/Technology", "description": "Update audio (only external speakers currently)", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "220", "category": "Blinds & Windows", "description": "Replace broken blinds. New window blinds (not blue)", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "220", "category": "Flooring & Carpet", "description": "Replace carpet (and in hall outside rooms)", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "220", "category": "Furniture & Seating", "description": "Replace student desks with movable chairs", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "220", "category": "Other", "description": "Remove transparency projector", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "220", "category": "Whiteboards & Boards", "description": "Replace chalk boards with whiteboards", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === SCSC 236 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "236", "category": "AV/Technology", "description": "HDMI connections instead of VGA hookups needed. Applies to every classroom in Science Center", "submitter": "Franchesca Nestor", "date": "2026-01-27", "notes": "Building-wide request for all SCSC classrooms"},

    # === ELL 304 ===
    {"building_name": "Elliott", "building_code": "ELL", "room": "304", "category": "Room Layout & Design", "description": "Remove 'fence thing' that prevents alternative room setups. Doesn't appear structurally necessary", "submitter": "Franchesca Nestor", "date": "2026-01-27", "notes": ""},

    # === EDG 128 ===
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Blinds & Windows", "description": "Blinds stick and are difficult to adjust", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Lighting & Electrical", "description": "Safety lights never turn off; can't darken room for teaching films or slide decks", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Blinds & Windows", "description": "Limited natural light due to darkened glass; need solution to better utilize natural light", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Flooring & Carpet", "description": "Carpet is pieced together; okay for now but could become tripping hazard", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "AV/Technology", "description": "No ceiling speakers to project sound evenly when viewing videos", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Lighting & Electrical", "description": "Need student charging station rather than just couple outlets. Also need charging station in closet for AV equipment", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "HVAC", "description": "Heat unit warm to touch but fans only kick for 10-15 seconds at a time, doesn't heat the space", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": "Likely same issue with A/C"},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Room Layout & Design", "description": "L-shape makes some of room unusable for teaching (not everyone can see smartboard or rest of class)", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": ""},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Other", "description": "Need Mac lab, education library, and 5-6 breakout rooms for micro-teaching (displaced from Phillips)", "submitter": "Michele Nobel", "date": "2026-01-27", "notes": "Department-wide request, not room-specific"},
    {"building_name": "Edgar", "building_code": "EDG", "room": "128", "category": "Blinds & Windows", "description": "Blinds need replacing; no longer go up and down easily, wastes class time", "submitter": "Sarah Kaka", "date": "2026-02-09", "notes": ""},

    # === CHAP 008 ===
    {"building_name": "Chappelear Drama Center", "building_code": "CHAP", "room": "008", "category": "Flooring & Carpet", "description": "Need non-carpet flooring with spring/give (rubber or sprung wood like dance studios) for movement and dance courses. Carpet is sanitary and safety concern", "submitter": "Lusie Cuskey", "date": "2026-01-27", "notes": ""},
    {"building_name": "Chappelear Drama Center", "building_code": "CHAP", "room": "008", "category": "AV/Technology", "description": "Need permanently installed projector and projection screen (currently requires separate cart and screen)", "submitter": "Lusie Cuskey", "date": "2026-01-27", "notes": ""},

    # === CHAP STTH ===
    {"building_name": "Chappelear Drama Center", "building_code": "CHAP", "room": "STTH", "category": "AV/Technology", "description": "Need permanently installed projector with speakers and projection screen (currently requires cart)", "submitter": "Lusie Cuskey", "date": "2026-01-27", "notes": "Studio Theatre"},

    # === Jemison Hall (submitted as SANB PRES) ===
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "Jemison Hall", "category": "Computers & Equipment", "description": "New LED follow spot needed (~$3,000-$4,000). Current one is 50-70 years old. Used as primary front light in productions", "submitter": "Jason Hiester", "date": "2026-01-27", "notes": "Submitted as SANB PRES; Jemison not on dropdown"},

    # === UNIV Gray Chapel ===
    {"building_name": "University", "building_code": "UNIV", "room": "Gray Chapel", "category": "Furniture & Seating", "description": "New choir risers needed (~$30K). Current 10 risers are 40-50 years old, bent, and unsafe. Need 12 new ones", "submitter": "Jason Hiester", "date": "2026-01-27", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "Gray Chapel", "category": "Lighting & Electrical", "description": "Lighting panel is decades old; lights flicker or won't turn on without repeated attempts. Panel and possibly wiring need inspection and update", "submitter": "Richard Edwards", "date": "2026-01-30", "notes": "Daren Lehman concurs panel is unreliable"},

    # === SCSC 249 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "249", "category": "Other", "description": "Lab bench tops need refinished", "submitter": "Barb Wiehe", "date": "2026-01-28", "notes": ""},

    # === SCSC 251 / Common Areas ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "251", "category": "Furniture & Seating", "description": "Common area furniture (outside room and many locations) is stained and sun-faded past replacement. Includes Bus Bench. Students use these spaces heavily", "submitter": "Barb Wiehe", "date": "2026-01-28", "notes": "Common areas, not just room 251"},

    # === UNIV 203B ===
    {"building_name": "University", "building_code": "UNIV", "room": "203B", "category": "Blinds & Windows", "description": "Windows in bad shape. Need new window blinds", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": "Building-wide window issue"},
    {"building_name": "University", "building_code": "UNIV", "room": "203B", "category": "Furniture & Seating", "description": "Replace student desks with modern functional chairs with wheels. Replace heavy teacher desk with lighter modern one. Remove empty cabinets/TV cabinet with old TV", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === UNIV 208 ===
    {"building_name": "University", "building_code": "UNIV", "room": "208", "category": "Blinds & Windows", "description": "Windows in bad shape. Need new window blinds", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": "Building-wide window issue"},
    {"building_name": "University", "building_code": "UNIV", "room": "208", "category": "Furniture & Seating", "description": "Replace student desks with modern functional chairs with wheels", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === UNIV 213 ===
    {"building_name": "University", "building_code": "UNIV", "room": "213", "category": "Flooring & Carpet", "description": "New carpet needed (several spills have left ugly stains)", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === UNIV 302A ===
    {"building_name": "University", "building_code": "UNIV", "room": "302A", "category": "Flooring & Carpet", "description": "Replace carpet", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "302A", "category": "Furniture & Seating", "description": "Replace student desks with modern movable chairs", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "302A", "category": "Blinds & Windows", "description": "Windows and blinds need replacement/repair", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "302A", "category": "Other", "description": "Remove old screen (TV screen now used; old screen no longer needed)", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === UNIV 302B ===
    {"building_name": "University", "building_code": "UNIV", "room": "302B", "category": "Furniture & Seating", "description": "Replace student desks with modern movable chairs", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "302B", "category": "Blinds & Windows", "description": "Windows and blinds need replacement/repair", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "302B", "category": "Flooring & Carpet", "description": "Replace carpet", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === UNIV 316 ===
    {"building_name": "University", "building_code": "UNIV", "room": "316", "category": "AV/Technology", "description": "Repair or replace connector between computer and projector", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "316", "category": "Furniture & Seating", "description": "Replace student desks for more modern and functional", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},
    {"building_name": "University", "building_code": "UNIV", "room": "316", "category": "Flooring & Carpet", "description": "Replace carpet", "submitter": "Andrea Colvin", "date": "2026-01-29", "notes": ""},

    # === SCSC 163 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "163", "category": "Furniture & Seating", "description": "Desks too small; students don't have enough room to work", "submitter": "Kayce Tomcho", "date": "2026-01-29", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "163", "category": "Lighting & Electrical", "description": "More outlets needed for student use", "submitter": "Kayce Tomcho", "date": "2026-01-29", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "163", "category": "Other", "description": "Internet doesn't work inside the room (works fine just outside the door)", "submitter": "Kheya Datta", "date": "2026-01-30", "notes": "WiFi dead zone"},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "163", "category": "Plumbing & Water", "description": "Sink dribbles and gurgles; likely draining slowly or dripping", "submitter": "Kheya Datta", "date": "2026-01-30", "notes": "Also reported by Alex Bzdafka"},

    # === SCSC 205 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "205", "category": "Lighting & Electrical", "description": "Primary light switch (dimmer) has been broken for years. Needs replaced/repaired", "submitter": "Dustin Reichard", "date": "2026-02-04", "notes": ""},

    # === SCSC 201 (submitted as 205 by Moore) ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "201", "category": "Flooring & Carpet", "description": "Office carpet is old and stained; needs new carpet/flooring", "submitter": "Angela Moore", "date": "2026-02-05", "notes": "Submitted as Room 205 but actually room 201 (her office, not a classroom)"},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "2nd Floor", "category": "Other", "description": "Hydration station on the 2nd floor of SCSC building", "submitter": "Angela Moore", "date": "2026-02-05", "notes": "Common area request"},

    # === SCSC 157 (submitted as 151) ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "157", "category": "Ceiling, Walls & Paint", "description": "Replace missing ceiling tiles and replace water-stained ceiling tiles. Repaint wall where pandemic sign damaged paint", "submitter": "Laura Tuhela-Reuning", "date": "2026-01-30", "notes": "Submitted as Room 151 but actually room 157 (157 wasn't on dropdown)"},

    # === SCSC 207 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "207", "category": "Other", "description": "Microwave requested; already used as ENVS department lounge and commuter hangout spot", "submitter": "Kheya datta", "date": "2026-02-03", "notes": "Lounge area, not classroom request"},

    # === SANB PRES (Presser) ===
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "PRES", "category": "Plumbing & Water", "description": "Roof/ceiling drainage needs urgent improvement. Heavy rain and snowmelt regularly leak through walls and ceiling onto floor and over electrical panels. Facilities notified many times", "submitter": "Richard Edwards", "date": "2026-01-30", "notes": "Safety concern - water over electrical panels"},
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "PRES", "category": "AV/Technology", "description": "Digital display too low for students in rehearsal to read during band/orchestra setup. Raise to ~8 feet above floor (higher than conductor's head level)", "submitter": "Richard Edwards", "date": "2026-01-30", "notes": ""},

    # === SANB 201 ===
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "201", "category": "Furniture & Seating", "description": "Currently seats 8 comfortably but classes go up to 12. Need 2 additional matching tables with 4 chairs", "submitter": "Richard Edwards", "date": "2026-01-30", "notes": ""},
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "201", "category": "Blinds & Windows", "description": "Blinds broken and fallen from mounts. Window frames weathered/rotten wood. Need new blinds and window frame replacement", "submitter": "Richard Edwards", "date": "2026-01-30", "notes": ""},

    # === Jemison Auditorium (submitted as SANB 013) ===
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "Jemison Auditorium", "category": "Ceiling, Walls & Paint", "description": "Paint peeling, covered in dust and scattered mildew. Walls cleaned over summer but paint now heavily scratched and peeling. Needs professional painting", "submitter": "Richard Edwards", "date": "2026-01-30", "notes": "Submitted as SANB 013 but actually Jemison Auditorium (not listed on form)"},

    # === SANB 313 ===
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "313", "category": "HVAC", "description": "Window AC units are decades old, noisy, and no longer sufficiently cool the room. Need replacement for choir rehearsals in August-September", "submitter": "Richard Edwards", "date": "2026-01-30", "notes": "Kohn choral rehearsal room"},

    # === SANB 013 ===
    {"building_name": "Sanborn Hall", "building_code": "SANB", "room": "013", "category": "AV/Technology", "description": "TV mounted directly on top of whiteboards rendering them unusable. Want TV moved to ceiling corner. Need IS and Facilities to advise on feasibility given TV size and low ceiling", "submitter": "Frank Chiou", "date": "2026-02-03", "notes": ""},

    # === ELL 011 ===
    {"building_name": "Elliott", "building_code": "ELL", "room": "011", "category": "Computers & Equipment", "description": "Computer lab needs at least 17 computers, preferably laptops", "submitter": "Ashley R. Kennard", "date": "2026-01-31", "notes": ""},
    {"building_name": "Elliott", "building_code": "ELL", "room": "011", "category": "Furniture & Seating", "description": "Needs mobile chairs/desks so students can move around and collaborate", "submitter": "Ashley R. Kennard", "date": "2026-01-31", "notes": ""},

    # === CORN 312 ===
    {"building_name": "Corns", "building_code": "CORN", "room": "312", "category": "Furniture & Seating", "description": "Similar tables but on wheels. Chairs on wheels", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "312", "category": "Lighting & Electrical", "description": "Brighter lighting needed; room is dingy", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "312", "category": "AV/Technology", "description": "Better A/V cables; current cables are hazard and lack professionalism", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "312", "category": "Room Layout & Design", "description": "Remove stage, closet, and sound room. Install folding wall N-S to optionally divide into two ~25-seat rooms. New tables and chairs on wheels", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": "More extensive renovation request"},

    # === CORN 209 ===
    {"building_name": "Corns", "building_code": "CORN", "room": "209", "category": "Blinds & Windows", "description": "Blinds next to teaching station don't fully operate", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "209", "category": "Furniture & Seating", "description": "Similar tables but on wheels. Chairs on wheels", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "209", "category": "AV/Technology", "description": "Better A/V cables; current cables are hazard and lack professionalism", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},

    # === CORN 202 ===
    {"building_name": "Corns", "building_code": "CORN", "room": "202", "category": "Whiteboards & Boards", "description": "Replace chalkboard on right side with whiteboard", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "202", "category": "Furniture & Seating", "description": "Similar tables but on wheels. Chairs on wheels", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "202", "category": "AV/Technology", "description": "Better A/V connection; current cables are hazard and unprofessional", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},

    # === CORN 203 ===
    {"building_name": "Corns", "building_code": "CORN", "room": "203", "category": "Whiteboards & Boards", "description": "Replace chalk board with white board", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},
    {"building_name": "Corns", "building_code": "CORN", "room": "203", "category": "AV/Technology", "description": "Move screen and projector to left side leaving more continuous whiteboard on right", "submitter": "Glenn Bryan", "date": "2026-02-03", "notes": ""},

    # === SCSC 305 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "305", "category": "AV/Technology", "description": "Connection to projector cuts in and out despite new HDMI cord", "submitter": "Chelsea Vadnie", "date": "2026-02-18", "notes": ""},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "305", "category": "Plumbing & Water", "description": "DI water dispenser not functional. Sink closest to door leaks and sprays on back wall and equipment", "submitter": "Chelsea Vadnie", "date": "2026-02-18", "notes": ""},

    # === SCSC 311 ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "311", "category": "Security & Safety", "description": "Keypad entry stopped working; room can never lock. Contains equipment and reagents. Also same problem in SCSC 306", "submitter": "Danielle Hamill", "date": "2026-02-18", "notes": "SCSC 306 has same problem but wasn't on dropdown"},
    {"building_name": "Science Center", "building_code": "SCSC", "room": "311", "category": "Other", "description": "Benchtops in back half of room (sun-exposed) have lost protective coating. Hard to clean. Same problem in other sun-facing labs", "submitter": "Danielle Hamill", "date": "2026-02-18", "notes": "Affects multiple sun-exposed labs"},

    # === SCSC 306 (mentioned in 311 submission) ===
    {"building_name": "Science Center", "building_code": "SCSC", "room": "306", "category": "Security & Safety", "description": "Keypad entry broken; room can't lock (same issue as room 311)", "submitter": "Danielle Hamill", "date": "2026-02-18", "notes": "Mentioned in SCSC 311 submission; 306 not on dropdown"},
]

# ---------------------------------------------------------------------------
# Data quality notes for the PDF
# ---------------------------------------------------------------------------
DATA_QUALITY_NOTES = [
    "Rooms not on form dropdown: Multiple submitters picked an incorrect room because their actual room was missing from the dropdown list. Corrected rooms: SCSC 389 \u2192 385 (Harold Wiebe), SCSC 151 \u2192 157 (Laura Tuhela-Reuning), SCSC 205 \u2192 201 office (Angela Moore), SANB PRES \u2192 Jemison Hall (Jason Hiester), SANB 013 \u2192 Jemison Auditorium (Richard Edwards). SCSC 306 was mentioned in a 311 submission because 306 wasn't on the dropdown.",
    "Building-wide comments: Several submissions describe issues affecting entire buildings rather than single rooms. Andrea Colvin noted University Hall windows are building-wide. Franchesca Nestor requested HDMI across all Science Center classrooms. Andrea Suria reported Science Center ceiling leaks as building-wide. Bona Kang raised University Hall accessibility for 2nd/3rd floors.",
    "Multiple submissions for same room: Some rooms received submissions from multiple faculty members confirming the same issues. MERR 201 had 4+ submitters about seating. SCSC 244 had multiple submitters about the projector screen and heavy tables. SCSC 163 had multiple entries about the sink.",
    "Ambiguous or non-actionable entries: 'Why would I teach here?' (HWCC 312) contains no specific request. SCSC 351 is informational only (noting form update). STUR 005 includes a request to meet in person rather than a specific improvement.",
    "Offices and non-classroom spaces: Angela Moore's submission for SCSC 205 is actually her office (room 201). SCSC 207 microwave request is for a department lounge. SCSC 251 furniture request covers common areas throughout the building.",
    "Scope varies widely: Requests range from minor fixes (clock battery, new erasers) to major capital projects ($30K choir risers, building accessibility, room renovations with folding walls).",
]

# ---------------------------------------------------------------------------
# Item classification: work tickets vs capital projects
# ---------------------------------------------------------------------------
# Each of the 177 normalized items is classified as:
#   EXCLUDED  – non-actionable, informational, or non-classroom
#   WORK_TICKET – routine maintenance fixable via a Facilities work order
#   CAPITAL – requires capital funding, planning, or aggregated improvements
#
# Principle: if Facilities can handle it with a phone call and <$2K, it's a
# work ticket.  Small non-routine improvements (e.g. VGA→HDMI) are aggregated
# into capital projects to reach meaningful project scale.

EXCLUDED_INDICES = {
    0,    # HWCC 312 – non-actionable ("Why would I teach here?")
    1,    # SCSC 351 – informational (noting form update)
    49,   # STUR 005 – "wants to meet in person" (not improvement request)
    147,  # SCSC 201 – office carpet (not a classroom)
}

WORK_TICKET_INDICES = {
    # --- Clocks (battery/install, ~$50-200 each) ---
    10,   # CORN 303 clock battery
    16,   # SCSC 385 clock wrong for ~30 years
    17,   # SCSC 377 broken clock
    25,   # EDG 121 clock
    31,   # UNIV 314 no clock
    39,   # STUR 109 clock
    44,   # STUR 005 clock
    50,   # SCSC 244 clock
    56,   # SCSC 261 clock
    57,   # SCSC 361 clock
    60,   # MERR 201 clock
    63,   # MERR 201 clock (2nd submitter)
    66,   # MERR 202 clock
    67,   # MERR 202 clock (2nd submitter)
    70,   # MERR 203 clock
    72,   # MERR 204 clock
    73,   # MERR 204 clock (2nd submitter)

    # --- Simple cable/AV fixes ---
    11,   # SCSC 161 HDMI cord stopped working (replace cable)
    19,   # SCSC 377 projector remote dead (replace remote/battery)
    42,   # STUR 109 longer cable needed
    78,   # SCSC 389 HDMI cable loosely attached (secure cable)
    95,   # SCSC 151 need adapters (HDMI/USB-C, ~$50)
    139,  # UNIV 316 AV connector repair

    # --- Whiteboard / board additions ---
    13,   # SQ 124 whiteboard addition
    14,   # SQ 125 whiteboard addition
    15,   # SQ 126 whiteboard addition
    18,   # SCSC 377 whiteboard erasers
    40,   # STUR 109 bulletin/whiteboard
    45,   # STUR 005 bulletin/whiteboard

    # --- Simple blind adjustments (single blind, not building-wide) ---
    2,    # STUR 108 blind repair (one south-facing blind)
    43,   # STUR 109 east window blind
    77,   # MERR 204 one stuck blind

    # --- Simple furniture fixes (repair, add a few, rearrange) ---
    41,   # STUR 109 add a couple left-hand desks
    48,   # STUR 005 repair a few desks, remove excess
    54,   # SCSC 244 replace a few broken chairs
    71,   # MERR 203 rearrange furniture layout
    74,   # MERR 204 rearrange table arrangement
    94,   # SCSC 151 reattach one detached swivel chair
    153,  # SANB 201 add 2 tables + 4 chairs

    # --- Equipment removal / cleanup ---
    34,   # UNIV 314 remove transparency projector, old fan, podium, books
    85,   # UNIV 218 dated world maps
    92,   # UNIV 218 remove transparency projector + new screen
    105,  # UNIV 220 remove transparency projector
    135,  # UNIV 302A remove old screen

    # --- Minor repairs / maintenance ---
    21,   # EDG 121 carpet stretching (tripping hazard – SAFETY)
    47,   # STUR 005 door number signage
    51,   # SCSC 244 projector screen mechanism (string/carabiner fix)
    58,   # SCSC 361 loose cove molding on hood
    68,   # MERR 202 ceiling bracket come apart + moldy tiles – SAFETY
    81,   # STUR 009 replace 12 water-damaged ceiling tiles
    82,   # STUR 009 replace 6 stained carpet squares
    86,   # UNIV 218 broken window replacement
    146,  # SCSC 205 broken dimmer switch
    149,  # SCSC 157 replace ceiling tiles + repaint wall
    154,  # SANB 201 blinds broken + window frames weathered/rotten

    # --- WiFi / plumbing / small facilities fixes ---
    144,  # SCSC 163 WiFi dead zone (IT access point adjustment)
    145,  # SCSC 163 sink dribbles/gurgles

    # --- Non-classroom amenity requests ---
    108,  # ELL 304 remove fence thing
    148,  # SCSC 2nd Floor hydration station
    150,  # SCSC 207 microwave for lounge

    # --- Small AV / display repositioning ---
    152,  # SANB Presser raise digital display (~$1K)
    157,  # SANB 013 relocate TV from whiteboards to ceiling corner
}

# Work tickets with safety implications (flag for priority handling)
SAFETY_WORK_TICKETS = {
    21,   # EDG 121 carpet bunched at front, tripping hazard
    68,   # MERR 202 ceiling bracket could fall on students
    86,   # UNIV 218 broken window
    94,   # SCSC 151 detached chair
}

# ---------------------------------------------------------------------------
# Capital project request batches
# ---------------------------------------------------------------------------
# 33 capital projects covering 111 of the 177 normalized items.
# 62 items are routed as work tickets; 4 are excluded.

CAPITAL_PROJECTS = [
    # =================================================================
    # University Hall  (39 capital items → 10 projects)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV 218 Classroom Renovation",
        "purpose": (
            "Complete renovation of University 218 addressing HVAC, furniture, "
            "flooring, AV, blinds, and board upgrades. Room has no air "
            "conditioning, non-functional projector, outdated furniture, and "
            "worn carpet. Multiple faculty confirm the room is in poor "
            "condition."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 218\n"
            "Capital items: 7 (HVAC/AC installation [2 reports], new window "
            "blinds, carpet replacement, student and teacher desk replacement, "
            "chalkboard-to-whiteboard conversion, projector replacement "
            "[fuzzy double-vision])\n"
            "Work tickets filed separately: broken window, dated world maps, "
            "overhead projector removal\n"
            "Submitters: brianna mack, Andrea Colvin, Danielle Hamill"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV 314 Classroom Renovation",
        "purpose": (
            "Renovation of University 314 addressing peeling paint, worn "
            "carpet, AV modernization, furniture replacement, and whiteboard "
            "conversion. Room needs a complete refresh including replacement "
            "of projection screen with large monitor and AirPlay capability."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 314\n"
            "Capital items: 5 (peeling paint and general refresh, AV upgrade "
            "[65-75\" monitor with AirPlay], carpet replacement, student and "
            "teacher desk replacement, whiteboard conversion)\n"
            "Work tickets filed separately: clock installation, removal of "
            "old equipment (transparency projector, fan, podium, books)\n"
            "Submitters: Tine Rassalle, Andrea Colvin"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV 207 Electrical & Renovation",
        "purpose": (
            "Electrical and general renovation of University 207. Room has "
            "only one light switch zone causing screen glare, only two "
            "outlets for student laptops, deteriorating blinds and windows "
            "(building-wide issue), and outdated furniture."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 207\n"
            "Capital items: 5 (light switch zoning for separate front/"
            "classroom control, additional electrical outlets, blind "
            "replacement [2 reports], student desk replacement with mobile "
            "chairs)\n"
            "Submitters: Tine Rassalle, Andrea Colvin"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV 220 Classroom Renovation",
        "purpose": (
            "Renovation of University 220 addressing non-functional cooling "
            "system, outdated audio, damaged blinds, worn carpet, old "
            "furniture, and chalkboards. Cooling system is too loud to hear "
            "over when running."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 220\n"
            "Capital items: 6 (HVAC repair [non-functional and too loud], "
            "audio system upgrade, blind replacement, carpet replacement, "
            "student desk replacement, chalkboard-to-whiteboard conversion)\n"
            "Work ticket filed separately: overhead projector removal\n"
            "Submitters: Franchesca Nestor, Andrea Colvin"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV Building-Wide Furniture Replacement",
        "purpose": (
            "Replace student desks and instructor furniture in five "
            "University Hall classrooms with modern chairs with wheels. "
            "Submitter describes current furniture as not functional."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 203B, 208, 302A, 302B, 316\n"
            "Capital items: 5 (student desk replacement with mobile chairs "
            "in all 5 rooms, teacher desk replacement in 203B)\n"
            "Work tickets filed separately: removal of old screen (302A), "
            "AV connector repair (316), cabinet removal (203B)\n"
            "Submitter: Andrea Colvin"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV Building-Wide Window & Blinds Repair",
        "purpose": (
            "Replace deteriorating window blinds and repair window frames "
            "across four University Hall classrooms. Submitter describes "
            "windows as in bad shape."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 203B, 208, 302A, 302B\n"
            "Capital items: 4 (window blind replacement and window frame "
            "repair in all 4 rooms)\n"
            "Submitter: Andrea Colvin"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV Building-Wide Carpet Replacement",
        "purpose": (
            "Replace worn and stained carpet in four University Hall "
            "classrooms. Submitter reports spills have left ugly stains."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 213, 302A, 302B, 316\n"
            "Capital items: 4 (carpet replacement in all 4 rooms)\n"
            "Submitter: Andrea Colvin"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV Gray Chapel Choir Risers",
        "purpose": (
            "Replace 40-50 year old choir risers in Gray Chapel. Current 10 "
            "risers are bent and unsafe. Need 12 new risers for choral "
            "performances and rehearsals."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV Gray Chapel\n"
            "Capital items: 1 (12 new choir risers to replace 10 bent/"
            "unsafe risers, 40-50 years old)\n"
            "Submitter: Jason Hiester\n"
            "Estimated cost: ~$30,000 (submitter estimate)"
        ),
        "written_estimate": "Yes",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV Gray Chapel Lighting Panel",
        "purpose": (
            "Replace decades-old lighting control panel in Gray Chapel. "
            "Lights flicker or fail to turn on without repeated attempts. "
            "Panel and possibly wiring need inspection and update."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV Gray Chapel\n"
            "Capital items: 1 (lighting panel replacement/repair, potential "
            "wiring inspection and update)\n"
            "Submitters: Richard Edwards (Daren Lehman concurs panel is "
            "unreliable)"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "UNIV Accessibility Upgrade",
        "purpose": (
            "Make University Hall 2nd and 3rd floor classrooms accessible. "
            "Stairwell ramp is broken. Building currently lacks adequate "
            "access for students with mobility limitations."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV stairwell ramp (access path to 2nd and 3rd "
            "floor classrooms)\n"
            "Capital items: 1 (repair or replacement of broken stairwell "
            "ramp, assessment of accessibility options for upper floors)\n"
            "Submitter: Bona Kang"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Science Center  (22 capital items → 9 projects)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Building-Wide AV/HDMI Upgrade",
        "purpose": (
            "Upgrade Science Center classrooms from legacy VGA to HDMI "
            "connectivity and replace failing projectors. Multiple rooms "
            "have non-functional or degraded AV systems. One faculty member "
            "requested HDMI across all Science Center classrooms."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 176, 164, 236, 305 (plus Franchesca Nestor "
            "requested HDMI in all SCSC classrooms — remaining VGA-only "
            "rooms need facilities audit to identify)\n"
            "Capital items: 6 (VGA-to-HDMI upgrades [176, 164, 236], "
            "projector replacement for ghost image [164], intermittent "
            "projector connection repair [305], AV cord/adapter system "
            "replacement [176])\n"
            "Work tickets filed separately: SCSC 377 remote, 389 loose "
            "cable, 161 cable, 151 adapters\n"
            "Submitters: Chris Modica, Shala Hankison, Laura Tuhela-Reuning, "
            "Barbara Andereck, Franchesca Nestor, Chelsea Vadnie"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC 244 Furniture & Electrical",
        "purpose": (
            "Replace immovable heavy tables in Science Center 244 with "
            "wheeled tables for flexible teaching, upgrade AV to HDMI with "
            "sound, and add electrical outlets for student laptops."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 244\n"
            "Capital items: 3 (replace super-heavy tables with wheeled "
            "tables [same issue in other 2nd-floor SCSC rooms], HDMI "
            "upgrade with sound transmission, additional electrical outlets)\n"
            "Work tickets filed separately: clock, projector screen "
            "mechanism, broken chair replacement\n"
            "Submitters: Dave Markwardt, Andrea Suria, Kayce Tomcho"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC 151 Seating Overhaul",
        "purpose": (
            "Overhaul seating in Science Center 151 lecture hall. Multiple "
            "chairs are broken beyond use or have broken outlets. Connected "
            "seating design causes neighbor disruption. Includes whiteboard "
            "conversion."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 151\n"
            "Capital items: 3 (broken chairs and outlets [2 reports — "
            "students dislike connected design], chalkboard-to-whiteboard "
            "conversion)\n"
            "Work tickets filed separately: reattach one detached swivel "
            "chair, provide HDMI/USB-C adapters\n"
            "Submitters: Kayce Tomcho, Danielle Hamill"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC 161 Seating Replacement",
        "purpose": (
            "Replace original hinged lecture seating in Science Center 161. "
            "Many of the 48 seats are loose, squeaky, or have fallen off "
            "hinges. Mixed seating situation requires a complete seating "
            "solution."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 161\n"
            "Capital items: 1 (complete replacement of 48-seat hinged chair "
            "system — chairs loose, squeaky, falling off hinges)\n"
            "Work ticket filed separately: HDMI cable replacement\n"
            "Submitter: Brad Trees"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Lab Benchtop Refinishing",
        "purpose": (
            "Refinish laboratory benchtops in Science Center labs. Protective "
            "coating has degraded from sun exposure, making surfaces difficult "
            "to clean and maintain. Affects multiple sun-facing labs."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 249, 311 (submitters report same problem in "
            "other sun-facing labs — specific room numbers need "
            "facilities walkthrough to identify)\n"
            "Capital items: 2 (benchtop refinishing in 249, restoration of "
            "sun-damaged protective coating in 311 back half)\n"
            "Submitters: Barb Wiehe, Danielle Hamill"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Ceiling & Plumbing Infrastructure",
        "purpose": (
            "Address Science Center building infrastructure including chronic "
            "ceiling leaks and plumbing failures. Building experiences regular "
            "flooding events not always linked to weather, including a large "
            "unexplained downpour in December 2025."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 349, 305\n"
            "Capital items: 2 (building-wide ceiling leak remediation "
            "[floods at least yearly], sink leak spraying on equipment and "
            "non-functional DI water dispenser [305])\n"
            "Work tickets filed separately: ceiling tile replacement (157), "
            "broken dimmer (205), loose molding (361)\n"
            "Submitters: Andrea Suria, Chelsea Vadnie"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC 163 Classroom Improvements",
        "purpose": (
            "Improve Science Center 163 by replacing undersized desks and "
            "adding electrical outlets for student laptops."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 163\n"
            "Capital items: 2 (desk replacement [too small for student "
            "work], additional electrical outlets)\n"
            "Work tickets filed separately: WiFi dead zone (IT access "
            "point), sink repair\n"
            "Submitters: Kayce Tomcho, Kheya Datta"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Lab Security Keypads",
        "purpose": (
            "Repair or replace non-functional keypad entry systems on "
            "Science Center 311 and 306. Rooms containing laboratory "
            "equipment and chemical reagents cannot be locked."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 311, 306\n"
            "Capital items: 2 (keypad entry system repair/replacement for "
            "both labs — neither room can currently lock)\n"
            "Submitter: Danielle Hamill"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Common Area Furniture",
        "purpose": (
            "Replace stained and sun-faded furniture in Science Center "
            "common areas including study spaces and the Bus Bench. Students "
            "use these spaces heavily between classes."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 251 area, Bus Bench, Atrium, student lounge "
            "spaces (complete list of affected common areas needs "
            "facilities walkthrough)\n"
            "Capital items: 1 (replacement of all stained and sun-faded "
            "common area furniture)\n"
            "Submitter: Barb Wiehe"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Merrick  (8 capital items → 2 projects)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "MERR 201 Furniture & Ceiling Remediation",
        "purpose": (
            "Replace non-functional modular sofa/lounge seating in Merrick "
            "201 with traditional desks and address ceiling mold. Four "
            "faculty independently report students cannot take notes on "
            "current furniture. Ceiling has black mold spots indicating "
            "possible water leak."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: MERR 201\n"
            "Capital items: 5 (furniture replacement — remove modular sofa/"
            "lounge seats and replace with rolling desks/chairs [4 faculty "
            "reports], ceiling mold investigation and remediation including "
            "black mold)\n"
            "Work tickets filed separately: clock installation (2 reports)\n"
            "Submitters: Ashley Biser, brianna mack, Susan Gunasti, "
            "Franchesca Nestor"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "MERR AV/Display Restoration",
        "purpose": (
            "Restore display systems in Merrick 204 and improve visibility "
            "in Merrick 203. Room 204 previously had 4 synced TVs; now has "
            "2 unsynced TVs and 2 wall holes. Room 203 screen is too small "
            "for students at the far end to read."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: MERR 203, 204\n"
            "Capital items: 3 (restore 4 synced TVs in 204 [currently 2 "
            "unsynced TVs + 2 wall holes; 2 reports], larger or additional "
            "display screen for 203)\n"
            "Work tickets filed separately: clocks (203, 204), furniture "
            "rearrangement (203, 204), blind repair (204), ceiling bracket "
            "(202), clocks (201, 202)\n"
            "Submitters: Bona Kang, Ashley R. Kennard, Lusie Cuskey"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Edgar  (14 capital items → 2 projects)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "EDG 121 Classroom Renovation",
        "purpose": (
            "Renovate Edgar 121 addressing poorly located AV podium "
            "(instructor must stand among students to operate), need for "
            "whiteboards because projection screen covers entire chalkboard, "
            "and overcrowded seating for 40+ students."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: EDG 121\n"
            "Capital items: 4 (AV podium relocation to front of room, "
            "whiteboard installation around walls [2 reports — projection "
            "screen covers chalkboard], furniture replacement with modular "
            "tables/chairs)\n"
            "Work tickets filed separately: carpet stretching (tripping "
            "hazard — safety priority), clock installation\n"
            "Submitters: Benjamin Douglas, Sarah Kaka, Bona Kang"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "EDG 128 Multi-System Renovation",
        "purpose": (
            "Multi-system renovation of Edgar 128 addressing HVAC "
            "malfunction, problematic blinds and darkened glass limiting "
            "natural light, lighting that cannot be dimmed for media, "
            "pieced-together carpet, lack of ceiling speakers, insufficient "
            "outlets, and L-shaped layout limiting teaching visibility."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: EDG 128\n"
            "Capital items: 10 (HVAC repair [fans cycle only 10-15 sec], "
            "blind replacement [3 reports], lighting modification [safety "
            "lights always on], student and equipment charging stations, "
            "carpet replacement, ceiling speaker installation, L-shaped "
            "layout assessment, Mac lab/breakout rooms [department displaced "
            "from Phillips])\n"
            "Submitters: Michele Nobel, Sarah Kaka"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Sturges  (3 capital items → 1 project)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "Sturges Classroom Furniture & Layout",
        "purpose": (
            "Replace 30+ year old furniture in Sturges 108, repair floor "
            "and recarpet Sturges 005, and redesign poorly planned layout "
            "in Sturges 009 (projector aimed at wrong screen, peninsula "
            "blocking usability)."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: STUR 005, 009, 108\n"
            "Capital items: 3 (108 desk replacement [30+ years old, too "
            "small for laptops, no left-handed desks], 005 floor repair "
            "and recarpeting, 009 room layout redesign [projector aimed at "
            "wrong screen, peninsula poorly placed, USB/door conflict])\n"
            "Work tickets filed separately: clocks (005, 109), bulletin/"
            "whiteboards (005, 109), blind repairs (108, 109), left-hand "
            "desks (109), AV cable (109), desk repair (005), door numbers "
            "(005), ceiling tiles (009), carpet squares (009)\n"
            "Submitters: Stephanie Merkel, r blake michael, Patricia "
            "DeMarco & Zack Long"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Corns  (16 capital items → 3 projects)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "CORN 303 HVAC & AV",
        "purpose": (
            "Address Corns 303 HVAC noise making instruction inaudible and "
            "upgrade AV system. Air handler runs constantly at high volume; "
            "students in back cannot hear instructor. Need classroom speaker "
            "system and instructor mobility solution."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: CORN 303\n"
            "Capital items: 4 (HVAC noise remediation [2 reports — fan "
            "likely stuck on], classroom speaker system for audio/video and "
            "instructor amplification, instructor laptop with Adobe Creative "
            "Suite and AirPlay)\n"
            "Work ticket filed separately: clock battery\n"
            "Submitters: Chris Modica, Maurica Jo Ingles"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "CORN 312 Major Renovation",
        "purpose": (
            "Major renovation of Corns 312 including removal of stage, "
            "closet, and sound room; installation of north-south folding "
            "wall to optionally divide into two ~25-seat rooms; new mobile "
            "furniture; improved lighting; and AV cable management."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: CORN 312\n"
            "Capital items: 4 (stage/closet/sound room removal with N-S "
            "folding wall installation, wheeled tables and chairs, brighter "
            "lighting, AV cable replacement [current cables are hazard])\n"
            "Submitter: Glenn Bryan"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "CORN 202/203/209 Classroom Modernization",
        "purpose": (
            "Modernize three Corns classrooms with mobile furniture, "
            "improved AV connections, whiteboard conversion, blind repair, "
            "and projector/screen relocation."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: CORN 202, 203, 209\n"
            "Capital items: 8 (wheeled tables and chairs [202, 209], AV "
            "cable replacement [202, 203, 209], chalkboard-to-whiteboard "
            "conversion [202, 203], blind repair [209], projector/screen "
            "relocation [203])\n"
            "Submitter: Glenn Bryan"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Chappelear Drama Center  (3 capital items → 2 projects)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "CHAP 008 Dance Floor Installation",
        "purpose": (
            "Install sprung wood or rubber flooring in Chappelear 008 for "
            "movement and dance courses. Current carpet is a sanitary "
            "concern (sweat, bare feet) and safety hazard (no give for "
            "jumps and falls)."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: CHAP 008\n"
            "Capital items: 1 (removal of carpet and installation of "
            "non-carpet flooring with spring/give for movement and dance "
            "courses)\n"
            "Submitter: Lusie Cuskey"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "CHAP AV Package",
        "purpose": (
            "Install permanent projector and projection screen systems in "
            "Chappelear 008 and Studio Theatre. Both currently require a "
            "separate cart and portable screen setup each use, consuming "
            "class time and creating reliability issues."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: CHAP 008, Studio Theatre\n"
            "Capital items: 2 (permanent ceiling-mounted projector with "
            "speakers and projection screen in both spaces)\n"
            "Submitter: Lusie Cuskey"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Sanborn Hall  (4 capital items → 3 projects)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SANB Presser Drainage/Roof Repair",
        "purpose": (
            "Urgent repair of Presser Hall roof/ceiling drainage system. "
            "Heavy rain and snowmelt regularly leak through walls and "
            "ceiling onto floor and over electrical panels. Safety concern "
            "with water contacting electrical infrastructure. Facilities "
            "has been notified many times."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SANB Presser Hall\n"
            "Capital items: 1 (roof/ceiling drainage improvement to stop "
            "chronic leaking onto floor and electrical panels)\n"
            "Work ticket filed separately: raise digital display for "
            "rehearsal visibility\n"
            "Submitter: Richard Edwards"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SANB Jemison Performance Space",
        "purpose": (
            "Professional painting of Jemison Auditorium and replacement of "
            "50-70 year old follow spot. Paint is peeling with scattered "
            "mildew. Follow spot is used as primary front light in "
            "productions and is beyond serviceable life."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SANB Jemison Auditorium, Jemison Hall\n"
            "Capital items: 2 (professional interior painting of auditorium "
            "[walls scratched, peeling, mildew], new LED follow spot "
            "~$3,000-$4,000 [current one is 50-70 years old])\n"
            "Submitters: Richard Edwards, Jason Hiester"
        ),
        "written_estimate": "Yes",
        "source": "classroom",
    },
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "SANB 313 HVAC Replacement",
        "purpose": (
            "Replace decades-old window AC units in Sanborn 313 (Kohn "
            "choral rehearsal room). Units are noisy and no longer "
            "sufficiently cool the room for choir rehearsals in August "
            "and September."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SANB 313 (Kohn choral rehearsal room)\n"
            "Capital items: 1 (replacement of window AC units with "
            "adequate cooling system)\n"
            "Work tickets filed separately: room 201 furniture and blinds/"
            "windows, room 013 TV relocation\n"
            "Submitter: Richard Edwards"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },

    # =================================================================
    # Elliott  (2 capital items → 1 project)
    # =================================================================
    {
        "timestamp": "2/26/2026",
        "department": "Provost's Office",
        "submitter": "Dale Brugh",
        "project_name": "ELL 011 Computer Lab Setup",
        "purpose": (
            "Establish computer lab in Elliott 011 with at least 17 laptops "
            "and mobile collaborative furniture. Supports instruction "
            "requiring student computer access and group work."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: ELL 011\n"
            "Capital items: 2 (at least 17 computers [preferably laptops], "
            "mobile chairs/desks for collaboration)\n"
            "Submitter: Ashley R. Kennard"
        ),
        "written_estimate": "No",
        "source": "classroom",
    },
]

# ---------------------------------------------------------------------------
# Departmental (non-classroom) requests
# ---------------------------------------------------------------------------
# Source: 8 department CSV submissions (data/departmental-capital-requests-
# spring-2026.csv).  48 items total from World Languages & Cultures,
# Philosophy & Religion, Psychology, Physics & Astronomy, Math & CS,
# Environment & Sustainability, Biological Sciences, and Education.
#
# Each item is classified as:
#   CLASSROOM  – classroom item (may duplicate existing NORMALIZED_ITEMS)
#   NON_CLASSROOM – office, lab, hallway, exterior, life safety, etc.
# and as:
#   DUPLICATE – already captured in classroom data
#   WORK_TICKET – routine maintenance
#   CAPITAL – requires capital funding

DEPARTMENTAL_ITEMS = [
    # --- World Languages and Cultures (UNIV) ---
    # 0
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "2nd Floor Hallway", "category": "Hallway",
     "description": "Light in front of UNIV 212 works intermittently. Hallway is very dark. Better lighting needed.",
     "date": "2026-01-29", "is_classroom": False},
    # 1
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "3rd Floor Bathroom", "category": "Bathroom",
     "description": "Remove urinal — bathroom is now all-gender.",
     "date": "2026-01-29", "is_classroom": False},
    # 2
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "210", "category": "Office",
     "description": "Office needs new carpet, wall repair/repaint, and window repair or insulation (cold air streams in during winter).",
     "date": "2026-01-29", "is_classroom": False},
    # 3
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "212B", "category": "Office",
     "description": "Clean windows. Replace window blinds. Repair crumbling walls.",
     "date": "2026-01-29", "is_classroom": False},
    # 4
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "301", "category": "Office",
     "description": "Fix radiators.",
     "date": "2026-01-29", "is_classroom": False},
    # 5
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "310G", "category": "Office",
     "description": "Repair crumbling walls. Replace/repair/insulate windows.",
     "date": "2026-01-29", "is_classroom": False},
    # 6
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "310B", "category": "Office",
     "description": "Remove foam from windows. Fix broken windows. Clean/replace blinds. Replace A/C unit. Clean window sills.",
     "date": "2026-01-29", "is_classroom": False},
    # 7
    {"department": "World Languages and Cultures", "building_code": "UNIV",
     "room": "310A-G", "category": "Office",
     "description": "Repair or replace flooring. Empty and clean closet. Fix crumbling ceiling in closet.",
     "date": "2026-01-29", "is_classroom": False},

    # --- Philosophy and Religion (STUR) ---
    # 8
    {"department": "Philosophy and Religion", "building_code": "STUR",
     "room": "314", "category": "Office",
     "description": "Ceiling moisture — either a leak or condensation at HVAC vent causing buildup.",
     "date": "2026-02-15", "is_classroom": False},

    # --- Psychology (SCSC) ---
    # 9 — DUPLICATE of classroom SCSC 176 AV
    {"department": "Psychology", "building_code": "SCSC",
     "room": "176", "category": "Classroom",
     "description": "AV cord doesn't stay connected; doesn't project red; only AV adapter available; Epsilon wireless software obscure.",
     "date": "", "is_classroom": True},
    # 10
    {"department": "Psychology", "building_code": "SCSC",
     "room": "277", "category": "Classroom",
     "description": "Clock is broken.",
     "date": "", "is_classroom": True},
    # 11
    {"department": "Psychology", "building_code": "SCSC",
     "room": "277", "category": "Classroom",
     "description": "Projector does not respond to remote.",
     "date": "", "is_classroom": True},
    # 12
    {"department": "Psychology", "building_code": "SCSC",
     "room": "Multiple labs", "category": "Lab/Studio",
     "description": "Add card swipe access to Bailey, Cashen, DiLillo, and Douglas Lab spaces.",
     "date": "", "is_classroom": False},
    # 13
    {"department": "Psychology", "building_code": "SCSC",
     "room": "377", "category": "Classroom",
     "description": "Add mirrors at back of classroom to monitor student computer screens during lab work.",
     "date": "", "is_classroom": True},
    # 14
    {"department": "Psychology", "building_code": "SCSC",
     "room": "2nd Floor", "category": "Office",
     "description": "Water fountains on 2nd floor of SCSC are not in operation.",
     "date": "", "is_classroom": False},
    # 15
    {"department": "Psychology", "building_code": "SCSC",
     "room": "Parking Lot", "category": "Exterior",
     "description": "Repaint parking lot lines — people park where they shouldn't, reducing available spaces.",
     "date": "", "is_classroom": False},

    # --- Physics and Astronomy (SCSC) ---
    # 16 — DUPLICATE of classroom SCSC 161 clock work ticket
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "161", "category": "Classroom",
     "description": "Wall clock running about five minutes slow.",
     "date": "2026-01-22", "is_classroom": True},
    # 17
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "136", "category": "Lab/Studio",
     "description": "Projector screen obsolete and stuck; quoted $5,300-$11,000 for comparable replacement (May 2025). Further repairs impossible due to age and lack of parts.",
     "date": "2026-01-22", "is_classroom": False},
    # 18
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "130, 136, 143, 146, 149", "category": "Lab/Studio",
     "description": "Omni door locks dying across labs. Replacement locks don't meet needs. Need Trilogy T3 DL3200 or card access system for all lab doors.",
     "date": "2026-01-22", "is_classroom": False},
    # 19
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "143", "category": "Lab/Studio",
     "description": "Sections of baseboard molding missing (particularly by main entry door).",
     "date": "2026-01-22", "is_classroom": False},
    # 20
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "149", "category": "Lab/Studio",
     "description": "Tap water leaking — was leaking last semester.",
     "date": "2026-01-22", "is_classroom": False},
    # 21
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "130, 136, 149", "category": "Lab/Studio",
     "description": "Light motion sensors positioned poorly — must reach halfway into room before lights turn on. Dangerous at fume hood when lights go out in windowless lab. Need repositioned sensors near entry doors plus secondary sensors deeper in room.",
     "date": "2026-01-23", "is_classroom": False},
    # 22
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "149", "category": "Lab/Studio",
     "description": "Motion sensor ON interval too short (~15 min). Lights go out while working at fume hood in windowless room — safety hazard.",
     "date": "2026-01-23", "is_classroom": False},
    # 23
    {"department": "Physics and Astronomy", "building_code": "SCSC",
     "room": "143", "category": "Lab/Studio",
     "description": "Wall clock running about seven minutes slow.",
     "date": "2026-01-30", "is_classroom": False},

    # --- Math and Computer Science (SCSC) ---
    # 24
    {"department": "Math and Computer Science", "building_code": "SCSC",
     "room": "393", "category": "Classroom",
     "description": "Chalkboard separated from wall in center of board.",
     "date": "", "is_classroom": True},
    # 25
    {"department": "Math and Computer Science", "building_code": "SCSC",
     "room": "Hall", "category": "Students",
     "description": "Want water dispenser like ones in main SCSC building.",
     "date": "", "is_classroom": False},
    # 26
    {"department": "Math and Computer Science", "building_code": "SCSC",
     "room": "385", "category": "Classroom",
     "description": "HDMI port is damaged and disconnected from wall. Needs repair.",
     "date": "", "is_classroom": True},

    # --- Environment and Sustainability (SCSC) ---
    # 27
    {"department": "Environment and Sustainability", "building_code": "SCSC",
     "room": "Outside 211", "category": "Common Area",
     "description": "Replace water fountain with automatic refill station.",
     "date": "2026-02-09", "is_classroom": False},

    # --- Biological Sciences (SCSC + Greenhouse) ---
    # 28 — DUPLICATE of Psychology parking lot lines (#15)
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "Greenhouse Parking Lot", "category": "Exterior",
     "description": "Repaint parking lot lines — nearly all erased, people parking in wrong spots.",
     "date": "2026-01-21", "is_classroom": False},
    # 29
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "Student Lounge Spaces", "category": "Students",
     "description": "Upgrade student furniture in Atrium and lounge spaces. Helps with admissions tour curb appeal and serves students.",
     "date": "2026-01-21", "is_classroom": False},
    # 30 — DUPLICATE of classroom SCSC 157 ceiling tile work ticket
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "157", "category": "Lab/Studio",
     "description": "Replace broken, stained, and missing ceiling tiles from SEM room.",
     "date": "2026-01-26", "is_classroom": False},
    # 31
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "Greenhouse", "category": "Lab/Studio",
     "description": "Large repair project: shade/heat retention and vent louvres motor replacement.",
     "date": "2026-01-28", "is_classroom": False},
    # 32
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "Greenhouse", "category": "Lab/Studio",
     "description": "Wadsworth Envirostep computer controls need upgraded to Seed system. Current controls becoming obsolete.",
     "date": "2026-01-28", "is_classroom": False},
    # 33
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "Building Wide", "category": "Life Safety",
     "description": "Replace or repair all broken water fountains (which is most of them).",
     "date": "2026-01-28", "is_classroom": False},
    # 34
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "318", "category": "Life Safety",
     "description": "Need OSHA compliant eyewash installed.",
     "date": "2026-02-16", "is_classroom": False},
    # 35
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "342", "category": "Life Safety",
     "description": "Need OSHA compliant eyewash installed.",
     "date": "2026-02-16", "is_classroom": False},
    # 36
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "348", "category": "Life Safety",
     "description": "Need OSHA compliant eyewash installed.",
     "date": "2026-02-16", "is_classroom": False},
    # 37 — corroborates existing SCSC benchtop classroom project
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "Multiple Rooms", "category": "Lab/Studio",
     "description": "Resurface bench tops. Little to no protective coating remains especially near windows. Hard to clean and prone to stains.",
     "date": "", "is_classroom": False},
    # 38 — extends existing SCSC 306/311 lock classroom project
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "306, 307, 311, 327+", "category": "Lab/Studio",
     "description": "Keypads don't work — doors unable to lock ever (306, 311) or unable to open without key (307, 327).",
     "date": "2026-02-16", "is_classroom": False},
    # 39
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "153", "category": "Office",
     "description": "No air from ceiling vent since fall 2025. Room too warm, stuffy, high humidity.",
     "date": "2026-02-19", "is_classroom": False},
    # 40
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "155", "category": "Lab/Studio",
     "description": "Lab supposed to be 65°F for expensive equipment but never below 72°F since fall 2025. Equipment life seriously compromised.",
     "date": "2026-02-19", "is_classroom": False},
    # 41 — DUPLICATE of classroom SCSC 244 screen work ticket
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "244", "category": "Classroom",
     "description": "Projector screen does not stay down by itself. Needs replaced.",
     "date": "2026-02-19", "is_classroom": True},
    # 42
    {"department": "Biological Sciences", "building_code": "SCSC",
     "room": "Building Wide", "category": "Lab/Studio",
     "description": "Most/all scientific-grade glassware dishwashers are original to building opening and very few still operational. All should be replaced.",
     "date": "2026-02-19", "is_classroom": False},

    # --- Education (Edgar) ---
    # 43
    {"department": "Education", "building_code": "EDG",
     "room": "124", "category": "Office",
     "description": "Window blinds do not go down — need replacement.",
     "date": "2026-02-09", "is_classroom": False},
    # 44
    {"department": "Education", "building_code": "EDG",
     "room": "110", "category": "Office",
     "description": "Light sensor too far from desk — light turns off every 30 minutes while working. Need sensor moved or sensitivity expanded.",
     "date": "2026-02-10", "is_classroom": False},
    # 45
    {"department": "Education", "building_code": "EDG",
     "room": "125", "category": "Office",
     "description": "Window blinds do not go down — need replacement.",
     "date": "2026-02-10", "is_classroom": False},
    # 46
    {"department": "Education", "building_code": "EDG",
     "room": "108", "category": "Office",
     "description": "Window blinds do not go down — need replacement.",
     "date": "2026-02-10", "is_classroom": False},
    # 47
    {"department": "Education", "building_code": "EDG",
     "room": "Bridges/Outdoors", "category": "Exterior",
     "description": "Both bridges connecting Edgar to main campus need repair. One closed completely, other has plywood covering missing/damaged planks. Safety hazard. Main bridge should be priority — small bridge empties into parking lot where students nearly hit by cars. Phillips closure increased Edgar foot traffic significantly.",
     "date": "", "is_classroom": False},
]

# Classification of departmental items (indices into DEPARTMENTAL_ITEMS)
DEPT_DUPLICATE_INDICES = {
    9,    # SCSC 176 AV — already in classroom NORMALIZED_ITEMS
    16,   # SCSC 161 clock — already a classroom work ticket
    28,   # Parking lot lines — duplicate of #15
    30,   # SCSC 157 ceiling tiles — already a classroom work ticket
    41,   # SCSC 244 screen — already a classroom work ticket
}

DEPT_WORK_TICKET_INDICES = {
    # Classroom work tickets (new rooms not in existing data)
    10,   # SCSC 277 broken clock
    11,   # SCSC 277 projector remote
    13,   # SCSC 377 mirrors (niche, ~$500)
    24,   # SCSC 393 chalkboard separated from wall
    26,   # SCSC 385 HDMI port damaged

    # Non-classroom work tickets
    1,    # UNIV 3rd floor bathroom urinal removal
    3,    # UNIV 212B office — clean windows, blinds, walls
    4,    # UNIV 301 — fix radiators
    8,    # STUR 314 — ceiling moisture at HVAC vent
    14,   # SCSC 2nd floor — water fountains not working
    15,   # SCSC parking lot — repaint lines
    19,   # SCSC 143 — baseboard molding missing
    20,   # SCSC 149 — tap water leaking
    23,   # SCSC 143 — clock 7 minutes slow
    25,   # SCSC Hall — water dispenser
    27,   # SCSC Outside 211 — water fountain
    34,   # SCSC 318 — eyewash ($400) SAFETY/OSHA
    35,   # SCSC 342 — eyewash ($400) SAFETY/OSHA
    36,   # SCSC 348 — eyewash ($400) SAFETY/OSHA
    43,   # EDG 124 — office blind replacement
    44,   # EDG 110 — office light sensor
    45,   # EDG 125 — office blind replacement
    46,   # EDG 108 — office blind replacement
}

DEPT_SAFETY_WORK_TICKETS = {
    34,   # SCSC 318 eyewash — OSHA compliance
    35,   # SCSC 342 eyewash — OSHA compliance
    36,   # SCSC 348 eyewash — OSHA compliance
}

# Non-classroom capital projects from departmental submissions.
# Capital indices: {0, 2, 5, 6, 7, 12, 17, 18, 21, 22, 29, 31, 32,
#                   33, 37, 38, 39, 40, 42, 47}  (20 items)

DEPARTMENTAL_CAPITAL_PROJECTS = [
    # =================================================================
    # University Hall — offices & common areas
    # =================================================================
    {
        "timestamp": "2/27/2026",
        "department": "World Languages and Cultures",
        "submitter": "Dale Brugh",
        "project_name": "UNIV Office & Hallway Renovation",
        "purpose": (
            "Renovate University Hall offices and common areas. Multiple "
            "offices have crumbling walls, broken/poorly insulated windows, "
            "and worn flooring. 2nd floor hallway lighting is inadequate. "
            "Building-wide deterioration mirrors classroom conditions."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: UNIV 210, 310A-G, 310B, 310G, 2nd Floor Hallway\n"
            "Capital items: 5 (210 office — carpet, walls, window "
            "insulation; 310A-G — flooring, closet ceiling; 310B — broken "
            "windows, A/C unit, blinds; 310G — crumbling walls, windows; "
            "hallway lighting upgrade)\n"
            "Work tickets filed separately: 212B cleaning/blinds/walls, "
            "301 radiators, 3rd floor bathroom urinal removal\n"
            "Source: World Languages and Cultures department"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },

    # =================================================================
    # Science Center — labs, infrastructure, greenhouse
    # =================================================================
    {
        "timestamp": "2/27/2026",
        "department": "Multiple (Physics, Biology, Psychology)",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Lab Door Lock & Access System Upgrade",
        "purpose": (
            "Replace dying Omni door locks and upgrade to card access "
            "system across Science Center labs. Physics and Biology "
            "report lock failures affecting lab security and student "
            "access. Psychology requests adding card swipe access to "
            "their lab spaces. Extends classroom project covering "
            "rooms 306 and 311."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 130, 136, 143, 146, 149 (Physics); 306, 307, "
            "311, 327 and possibly others (Biology); Bailey, Cashen, "
            "DiLillo, Douglas labs (Psychology — room numbers for "
            "these four labs need to be confirmed with Psychology "
            "department)\n"
            "Capital items: 3 submissions covering 13+ lab spaces\n"
            "Note: Extends classroom project 'SCSC Lab Security Keypads' "
            "(rooms 311, 306). Physics specified Trilogy T3 DL3200 model "
            "or card access system as solution. Locksmith (Toby) prefers "
            "card access.\n"
            "Source: Physics and Astronomy, Biological Sciences, "
            "Psychology departments"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Physics and Astronomy",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Lab Light Motion Sensor Safety Upgrade",
        "purpose": (
            "Reposition and reprogram light motion sensors in Science "
            "Center labs. Current sensors are poorly positioned — lights "
            "turn off while students work at fume hoods in windowless "
            "rooms. Safety hazard."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 130, 136, 149\n"
            "Capital items: 2 (reposition sensors near entry doors + add "
            "secondary sensors deeper in rooms; reprogram ON duration "
            "from ~15 min to longer interval)\n"
            "Note: Safety issue — lights go out while students work at "
            "fume hoods in windowless labs.\n"
            "Source: Physics and Astronomy department"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Physics and Astronomy",
        "submitter": "Dale Brugh",
        "project_name": "SCSC 136 Lab Projector Screen Replacement",
        "purpose": (
            "Replace obsolete projector screen in Science Center 136 lab. "
            "Screen became stuck 2 years ago; told repairs impossible due "
            "to age and lack of parts."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 136\n"
            "Capital items: 1 (projector screen replacement — current "
            "screen obsolete, no replacement parts available)\n"
            "Written quote obtained May 2025: $5,300-$11,000 for "
            "comparable screen\n"
            "Source: Physics and Astronomy department\n"
            "Estimated cost: $5,300-$11,000"
        ),
        "written_estimate": "Yes",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Biological Sciences",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Greenhouse Systems Upgrade",
        "purpose": (
            "Major repair and upgrade of Science Center greenhouse "
            "systems including shade/heat retention, vent louvres motor "
            "replacement, and computer control system upgrade from "
            "obsolete Wadsworth Envirostep to Seed system."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC Greenhouse\n"
            "Capital items: 2 (vents, shade/heat retention, and louvre "
            "motor replacement [$125,000]; computer control system "
            "upgrade to Seed [$50,000])\n"
            "Source: Biological Sciences department\n"
            "Estimated cost: $175,000"
        ),
        "written_estimate": "Yes",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Biological Sciences",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Building-Wide Water Fountain Replacement",
        "purpose": (
            "Replace or repair all broken water fountains throughout "
            "Science Center. Most fountains are non-operational. "
            "Multiple departments report the issue."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC building-wide — known broken locations: "
            "2nd floor, outside room 211, Math/CS hall wing. Complete "
            "fountain inventory needed from facilities.\n"
            "Capital items: 1 (building-wide fountain replacement — "
            "most fountains non-operational per Biology)\n"
            "Note: Also reported by Psychology (2nd floor), Environment "
            "& Sustainability (outside 211), and Math/CS (hall) as "
            "individual work tickets.\n"
            "Source: Biological Sciences department (with corroboration "
            "from 3 other departments)"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Biological Sciences",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Lab Ventilation & Climate Control",
        "purpose": (
            "Repair ventilation in Science Center 153 (office, no "
            "airflow since fall 2025) and 155 (lab not reaching required "
            "65°F — expensive equipment life compromised at current 72°F+)."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC 153, 155\n"
            "Capital items: 2 (153 — ceiling vent not producing air "
            "since fall 2025, warm/stuffy/humid; 155 — lab temperature "
            "never below 72°F since fall 2025, supposed to be 65°F for "
            "equipment protection)\n"
            "Note: Room 155 issue threatens expensive research "
            "equipment.\n"
            "Source: Biological Sciences department"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Biological Sciences",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Lab Glassware Dishwasher Replacement",
        "purpose": (
            "Replace all scientific-grade glassware dishwashers in "
            "Science Center. Most or all are original to building "
            "opening and very few are still operational."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC building-wide (specific labs with dishwashers "
            "not identified in submission — facilities inventory "
            "needed to determine which units remain operational)\n"
            "Capital items: 1 (replace all non-operational "
            "scientific-grade glassware dishwashers — most/all are "
            "original to building and very few still work)\n"
            "Source: Biological Sciences department"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Biological Sciences",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Student Common Area Furniture Upgrade",
        "purpose": (
            "Upgrade student furniture in Science Center Atrium and "
            "lounge spaces. Current furniture is worn. Improvements "
            "support student study and admissions tour presentation."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC Atrium, 251 area, Bus Bench, student lounge "
            "spaces\n"
            "Capital items: 1 (new chairs and tables for student "
            "study areas)\n"
            "Note: Corroborates classroom project 'SCSC Common Area "
            "Furniture' submitted by Barb Wiehe through classroom "
            "improvement form.\n"
            "Source: Biological Sciences department"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },
    {
        "timestamp": "2/27/2026",
        "department": "Biological Sciences",
        "submitter": "Dale Brugh",
        "project_name": "SCSC Lab Benchtop Resurfacing (Expanded Scope)",
        "purpose": (
            "Resurface lab bench tops across multiple Science Center "
            "rooms. Protective coating gone, especially near windows. "
            "Surfaces hard to clean and prone to stains."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Rooms: SCSC labs beyond 249 and 311 (specific additional "
            "room numbers not identified in submission — submitter "
            "reports issue in all labs with bench tops near windows; "
            "facilities walkthrough needed for complete list)\n"
            "Capital items: 1 (building-wide lab benchtop resurfacing)\n"
            "Note: Extends classroom project 'SCSC Lab Benchtop "
            "Refinishing' (rooms 249, 311) to broader scope across "
            "all affected labs.\n"
            "Source: Biological Sciences department"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },

    # =================================================================
    # Edgar — exterior
    # =================================================================
    {
        "timestamp": "2/27/2026",
        "department": "Education",
        "submitter": "Dale Brugh",
        "project_name": "Edgar Bridge Repair (Safety)",
        "purpose": (
            "Repair both pedestrian bridges connecting Edgar to main "
            "campus. One bridge is closed completely; the other has "
            "plywood covering missing/damaged planks. Safety hazard. "
            "Phillips closure has increased Edgar foot traffic "
            "significantly."
        ),
        "impact": "",
        "student_benefit": "",
        "ability": "",
        "restricted_fund": "Not identified",
        "additional_info": (
            "Location: Bridges adjacent to Edgar Hall\n"
            "Capital items: 1 (repair/replace both bridges — one "
            "closed, one with plywood patches)\n"
            "Note: Main bridge should be priority. Small bridge empties "
            "into parking lot — students report near-misses with cars. "
            "Phillips closure increased foot traffic to Edgar "
            "significantly, making narrow bridge inadequate.\n"
            "Source: Education department"
        ),
        "written_estimate": "No",
        "source": "departmental",
    },
]


# Excel generation
# ===================================================================
def read_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        reader = csv.reader(f)
        return list(reader)


def _apply_header_style(ws, ncols):
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="A71930", end_color="A71930", fill_type="solid")
    thin_border = Border(
        bottom=Side(style="thin", color="A71930"),
    )
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = thin_border


def _auto_width(ws, max_width=60):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                cell_len = len(str(cell.value or ""))
                if cell_len > max_len:
                    max_len = cell_len
            except Exception:
                pass
        adjusted = min(max_len + 3, max_width)
        ws.column_dimensions[col_letter].width = max(adjusted, 10)


def build_excel(csv_rows, normalized, xlsx_path):
    wb = Workbook()

    # --- Sheet 1: Raw Submissions ---
    ws_raw = wb.active
    ws_raw.title = "Raw Submissions"
    for row in csv_rows:
        ws_raw.append(row)
    _apply_header_style(ws_raw, len(csv_rows[0]))
    # Wrap text on the improvement column (col 6)
    for row_idx in range(2, ws_raw.max_row + 1):
        ws_raw.cell(row=row_idx, column=6).alignment = Alignment(wrap_text=True, vertical="top")
    _auto_width(ws_raw)
    # Override improvement column width
    ws_raw.column_dimensions["F"].width = 80
    ws_raw.auto_filter.ref = ws_raw.dimensions

    # --- Sheet 2: Normalized Items (11-column capital project format) ---
    ws_norm = wb.create_sheet("Normalized Items")
    cap_headers = [
        "Timestamp",
        "Department name",
        "Submitter name",
        "Project name",
        "Purpose",
        "Impact of Inaction (1-5)",
        "Student Benefit (1-5)",
        "Ability to Accomplish (1-5)",
        "Restricted fund",
        "Additional info/cost estimate",
        "Written estimate (yes/no)",
    ]
    ws_norm.append(cap_headers)
    for item in normalized:
        additional = (
            f"Room: {item['building_code']} {item['room']}\n"
            f"Category: {item['category']}\n"
            f"Submitter: {item['submitter']}"
        )
        if item.get("notes"):
            additional += f"\nNotes: {item['notes']}"
        ws_norm.append([
            item["date"],
            "Provost's Office",
            "Dale Brugh",
            f"{item['building_code']} {item['room']} — {item['category']}",
            item["description"],
            "",
            "",
            "",
            "Not identified",
            additional,
            "No",
        ])
    _apply_header_style(ws_norm, len(cap_headers))
    wrap_align = Alignment(wrap_text=True, vertical="top")
    for row_idx in range(2, ws_norm.max_row + 1):
        ws_norm.cell(row=row_idx, column=5).alignment = wrap_align
        ws_norm.cell(row=row_idx, column=10).alignment = wrap_align
    ws_norm.column_dimensions["A"].width = 12
    ws_norm.column_dimensions["B"].width = 18
    ws_norm.column_dimensions["C"].width = 15
    ws_norm.column_dimensions["D"].width = 45
    ws_norm.column_dimensions["E"].width = 60
    ws_norm.column_dimensions["F"].width = 12
    ws_norm.column_dimensions["G"].width = 12
    ws_norm.column_dimensions["H"].width = 12
    ws_norm.column_dimensions["I"].width = 15
    ws_norm.column_dimensions["J"].width = 80
    ws_norm.column_dimensions["K"].width = 14
    ws_norm.auto_filter.ref = ws_norm.dimensions

    # --- Sheet 3: Summary by Type ---
    ws_type = wb.create_sheet("Summary by Type")
    ws_type.append(["Category", "Count", "Buildings"])
    cat_counts = defaultdict(int)
    cat_buildings = defaultdict(set)
    for item in normalized:
        cat_counts[item["category"]] += 1
        cat_buildings[item["category"]].add(item["building_name"])
    for cat in CATEGORIES:
        count = cat_counts.get(cat, 0)
        buildings = ", ".join(sorted(cat_buildings.get(cat, set())))
        ws_type.append([cat, count, buildings])
    ws_type.append([])
    ws_type.append(["Total", sum(cat_counts.values()), ""])
    _apply_header_style(ws_type, 3)
    _auto_width(ws_type)
    ws_type.column_dimensions["C"].width = 80
    ws_type.auto_filter.ref = f"A1:C{len(CATEGORIES) + 1}"

    # --- Sheet 4: Summary by Building ---
    ws_bldg = wb.create_sheet("Summary by Building")
    ws_bldg.append(["Building", "Code", "Count", "Categories"])
    bldg_counts = defaultdict(int)
    bldg_cats = defaultdict(set)
    for item in normalized:
        key = item["building_name"]
        bldg_counts[key] += 1
        bldg_cats[key].add(item["category"])
    for code in sorted(BUILDING_CODES.keys()):
        name = BUILDING_CODES[code]
        count = bldg_counts.get(name, 0)
        cats = ", ".join(sorted(bldg_cats.get(name, set())))
        ws_bldg.append([name, code, count, cats])
    ws_bldg.append([])
    ws_bldg.append(["Total", "", sum(bldg_counts.values()), ""])
    _apply_header_style(ws_bldg, 4)
    _auto_width(ws_bldg)
    ws_bldg.column_dimensions["D"].width = 80
    ws_bldg.auto_filter.ref = f"A1:D{len(BUILDING_CODES) + 1}"

    wb.save(xlsx_path)
    print(f"  Excel saved: {xlsx_path}")


# ===================================================================
# PDF generation
# ===================================================================
def _pdf_footer(canvas, doc, is_cover=False):
    """Draw footer on every page: thin red rule, OIE line, page number."""
    if is_cover:
        return
    canvas.saveState()
    page_width, _ = letter
    left = 0.75 * inch
    right = page_width - 0.75 * inch
    y = 0.55 * inch
    # Thin red rule
    canvas.setStrokeColor(colors.HexColor(OWU_RED))
    canvas.setLineWidth(0.5)
    canvas.line(left, y, right, y)
    # Footer text
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.HexColor("#666666"))
    canvas.drawString(left, y - 12,
                      "Office of Institutional Effectiveness  |  Ohio Wesleyan University")
    canvas.drawRightString(right, y - 12, f"Page {doc.page}")
    canvas.restoreState()


def _on_cover_page(canvas, doc):
    """Cover page: no footer."""
    _pdf_footer(canvas, doc, is_cover=True)


def _on_later_pages(canvas, doc):
    """Content pages: footer with rule, OIE, page number."""
    _pdf_footer(canvas, doc, is_cover=False)


def build_pdf(normalized, pdf_path):
    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=letter,
        topMargin=0.75 * inch,
        bottomMargin=0.85 * inch,
        leftMargin=0.75 * inch,
        rightMargin=0.75 * inch,
    )
    styles = getSampleStyleSheet()
    story = []

    # ------------------------------------------------------------------
    # Styles
    # ------------------------------------------------------------------
    title_style = ParagraphStyle(
        "CustomTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=24,
        leading=30,
        spaceAfter=4,
        alignment=1,
        textColor=colors.HexColor(OWU_RED),
    )
    subtitle_style = ParagraphStyle(
        "CustomSubtitle",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=16,
        spaceAfter=4,
        alignment=1,
        textColor=colors.HexColor(OWU_BLACK),
    )
    cover_meta_style = ParagraphStyle(
        "CoverMeta",
        parent=styles["Normal"],
        fontSize=10,
        alignment=1,
        spaceAfter=3,
        textColor=colors.HexColor("#666666"),
    )
    heading_style = ParagraphStyle(
        "CustomHeading",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=16,
        spaceBefore=20,
        spaceAfter=4,
        textColor=colors.HexColor(OWU_RED),
    )
    subheading_style = ParagraphStyle(
        "CustomSubheading",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=12,
        spaceBefore=14,
        spaceAfter=3,
        textColor=colors.HexColor(OWU_BLACK),
    )
    body_style = ParagraphStyle(
        "CustomBody",
        parent=styles["Normal"],
        fontSize=10,
        spaceAfter=6,
        leading=14,
    )
    bullet_style = ParagraphStyle(
        "CustomBullet",
        parent=styles["Normal"],
        fontSize=9.5,
        leftIndent=20,
        spaceAfter=4,
        leading=13,
    )
    note_style = ParagraphStyle(
        "NoteStyle",
        parent=styles["Normal"],
        fontSize=9.5,
        leftIndent=14,
        spaceAfter=8,
        leading=13,
        textColor=colors.HexColor("#333333"),
    )
    small_style = ParagraphStyle(
        "SmallText",
        parent=styles["Normal"],
        fontSize=9,
        textColor=colors.HexColor("#888888"),
        spaceAfter=4,
        leftIndent=2,
    )
    room_header_style = ParagraphStyle(
        "RoomHeader",
        parent=body_style,
        fontName="Helvetica-Bold",
        leftIndent=10,
        spaceBefore=8,
        spaceAfter=2,
        fontSize=10,
        textColor=colors.HexColor("#444444"),
    )

    # ------------------------------------------------------------------
    # Computed stats
    # ------------------------------------------------------------------
    total_items = len(normalized)
    unique_submitters = len({item["submitter"].strip().lower() for item in normalized})
    unique_buildings = len({item["building_name"] for item in normalized})
    unique_rooms = len({(item["building_code"], item["room"]) for item in normalized})
    unique_cats = len({item["category"] for item in normalized})

    cat_counts = defaultdict(int)
    for item in normalized:
        cat_counts[item["category"]] += 1
    active_cats = [c for c in CATEGORIES if cat_counts.get(c, 0) > 0]

    # ==================================================================
    # Cover page
    # ==================================================================
    # OWU logo
    if os.path.exists(LOGO_PATH):
        logo = Image(LOGO_PATH, width=1.5 * inch, height=1.5 * inch)
        logo.hAlign = "CENTER"
        story.append(Spacer(1, 0.6 * inch))
        story.append(logo)
        story.append(Spacer(1, 0.3 * inch))
    else:
        story.append(Spacer(1, 1.5 * inch))

    story.append(Paragraph("Classroom Improvement Requests", title_style))
    story.append(Paragraph("Spring 2026", subtitle_style))
    story.append(Spacer(1, 0.35 * inch))

    # Red accent rule under title block
    story.append(HRFlowable(
        width="40%", thickness=2, color=colors.HexColor(OWU_RED),
        spaceAfter=0.3 * inch, hAlign="CENTER",
    ))

    # OIE attribution
    oie_style = ParagraphStyle(
        "OIE", parent=styles["Normal"], fontSize=11, alignment=1,
        textColor=colors.HexColor(OWU_BLACK), spaceAfter=2,
    )
    story.append(Paragraph("Office of Institutional Effectiveness", oie_style))
    story.append(Paragraph("Ohio Wesleyan University", ParagraphStyle(
        "OWU", parent=oie_style, fontSize=10, textColor=colors.HexColor("#666666"),
        spaceAfter=20,
    )))

    story.append(Paragraph("Report generated: February 26, 2026", cover_meta_style))
    story.append(Paragraph("Data sources:", cover_meta_style))
    story.append(Paragraph("Classroom Improvement Request Form", cover_meta_style))
    story.append(Paragraph("Capital Improvement Expenses Spreadsheet", cover_meta_style))
    story.append(Spacer(1, 0.4 * inch))

    # Stats table
    stats_data = [
        ["Total discrete improvement items", str(total_items)],
        ["Unique submitters", str(unique_submitters)],
        ["Buildings represented", str(unique_buildings)],
        ["Rooms/spaces represented", str(unique_rooms)],
        ["Improvement categories", str(unique_cats)],
    ]
    stats_table = Table(stats_data, colWidths=[3.5 * inch, 1.2 * inch],
                        hAlign="CENTER")
    stats_table.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("ALIGN", (1, 0), (1, -1), "CENTER"),
        ("FONTNAME", (1, 0), (1, -1), "Helvetica-Bold"),
        ("LINEBELOW", (0, 0), (-1, -2), 0.5, colors.HexColor("#DDDDDD")),
        ("LINEBELOW", (0, -1), (-1, -1), 1.5, colors.HexColor(OWU_RED)),
    ]))
    story.append(stats_table)
    story.append(PageBreak())

    # ==================================================================
    # About This Report
    # ==================================================================
    story.append(Paragraph("About This Report", heading_style))
    story.append(HRFlowable(
        width="100%", thickness=1, color=colors.HexColor(OWU_RED),
        spaceAfter=10,
    ))
    story.append(Paragraph(
        "Each submitted improvement request was reviewed, normalized into a discrete "
        "actionable item, and classified into one of the following categories:",
        body_style,
    ))
    story.append(Spacer(1, 0.05 * inch))

    # Render categories in a compact two-column table
    cat_rows = []
    mid = (len(active_cats) + 1) // 2
    for i in range(mid):
        left = f"\u2022  {active_cats[i]}"
        right = f"\u2022  {active_cats[i + mid]}" if i + mid < len(active_cats) else ""
        cat_rows.append([left, right])
    cat_table = Table(cat_rows, colWidths=[3.2 * inch, 3.2 * inch])
    cat_table.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("LEFTPADDING", (0, 0), (-1, -1), 12),
    ]))
    story.append(cat_table)
    story.append(Spacer(1, 0.15 * inch))
    story.append(Paragraph(
        "The data is presented in two ways. <b>Summary by Improvement Type</b> organizes "
        "all items by category, making it easy to see the scope of each type of need across "
        "campus. <b>Summary by Building &amp; Room</b> organizes all items by location, "
        "showing everything needed in each space.",
        body_style,
    ))
    story.append(PageBreak())

    # ==================================================================
    # Section: Summary by Improvement Type
    # ==================================================================
    story.append(Paragraph("Summary by Improvement Type", heading_style))
    story.append(HRFlowable(
        width="100%", thickness=1, color=colors.HexColor(OWU_RED),
        spaceAfter=8,
    ))
    story.append(Paragraph(
        "Each category shows the count of discrete items and the buildings "
        "where those needs were identified.",
        body_style,
    ))

    cat_data = defaultdict(list)
    for item in normalized:
        cat_data[item["category"]].append(item)

    for cat in CATEGORIES:
        items = cat_data.get(cat, [])
        if not items:
            continue
        bldg_set = sorted({i["building_name"] for i in items})
        cat_heading = Paragraph(
            f"<b>{cat}</b> &mdash; {len(items)} item{'s' if len(items) != 1 else ''}",
            subheading_style,
        )
        cat_buildings = Paragraph(
            f"Buildings: {', '.join(bldg_set)}",
            small_style,
        )
        # Group by building+room
        by_room = defaultdict(list)
        for i in items:
            by_room[(i["building_code"], i["room"])].append(i)
        sorted_rooms = sorted(by_room.items())
        # First bullet — keep together with heading
        first_ri = sorted_rooms[0][1][0]
        first_desc = first_ri["description"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        first_bcode, first_room_code = sorted_rooms[0][0]
        first_bullet = Paragraph(
            f"\u2022 <b>{first_bcode} {first_room_code}</b>: {first_desc} "
            f"<i>({first_ri['submitter']})</i>",
            bullet_style,
        )
        story.append(KeepTogether([cat_heading, cat_buildings, first_bullet]))
        # Remaining bullets
        first_skipped = False
        for (bcode, room), room_items in sorted_rooms:
            for ri in room_items:
                if not first_skipped:
                    first_skipped = True
                    continue
                desc = ri["description"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                story.append(Paragraph(
                    f"\u2022 <b>{bcode} {room}</b>: {desc} <i>({ri['submitter']})</i>",
                    bullet_style,
                ))
        story.append(Spacer(1, 0.08 * inch))

    story.append(PageBreak())

    # ==================================================================
    # Section: Summary by Building & Room
    # ==================================================================
    story.append(Paragraph("Summary by Building &amp; Room", heading_style))
    story.append(HRFlowable(
        width="100%", thickness=1, color=colors.HexColor(OWU_RED),
        spaceAfter=8,
    ))
    story.append(Paragraph(
        "Organized by building, then room, showing all improvement items "
        "for each location.",
        body_style,
    ))

    bldg_data = defaultdict(lambda: defaultdict(list))
    for item in normalized:
        bldg_data[item["building_name"]][item["room"]].append(item)

    for code in sorted(BUILDING_CODES.keys()):
        name = BUILDING_CODES[code]
        if name not in bldg_data:
            continue
        rooms = bldg_data[name]
        total_for_bldg = sum(len(v) for v in rooms.values())
        bldg_heading = Paragraph(
            f"<b>{name} ({code})</b> &mdash; {total_for_bldg} "
            f"item{'s' if total_for_bldg != 1 else ''}",
            subheading_style,
        )
        sorted_room_keys = sorted(rooms.keys())
        is_first_room = True
        for room in sorted_room_keys:
            items = rooms[room]
            cat_set = sorted({i["category"] for i in items})
            room_hdr = Paragraph(
                f"Room {room} ({len(items)} "
                f"item{'s' if len(items) != 1 else ''}: "
                f"{', '.join(cat_set)})",
                room_header_style,
            )
            first_item = items[0]
            first_desc = first_item["description"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            first_bullet = Paragraph(
                f"\u2022 [{first_item['category']}] {first_desc} "
                f"<i>({first_item['submitter']})</i>",
                bullet_style,
            )
            if is_first_room:
                story.append(KeepTogether([bldg_heading, room_hdr, first_bullet]))
                is_first_room = False
            else:
                story.append(KeepTogether([room_hdr, first_bullet]))
            for i in items[1:]:
                desc = i["description"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                story.append(Paragraph(
                    f"\u2022 [{i['category']}] {desc} <i>({i['submitter']})</i>",
                    bullet_style,
                ))
        story.append(Spacer(1, 0.08 * inch))

    story.append(PageBreak())

    # ==================================================================
    # Section: Data Quality Notes
    # ==================================================================
    dq_heading = Paragraph("Data Quality Notes", heading_style)
    dq_rule = HRFlowable(
        width="100%", thickness=1, color=colors.HexColor(OWU_RED),
        spaceAfter=8,
    )
    dq_intro = Paragraph(
        "The following notes document data quality issues encountered "
        "during normalization of the raw submissions.",
        body_style,
    )
    first_note = DATA_QUALITY_NOTES[0]
    safe_first = first_note.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    if ":" in safe_first:
        label, rest = safe_first.split(":", 1)
        safe_first = f"<b>{label}:</b>{rest}"
    first_note_para = Paragraph(f"\u2022 {safe_first}", note_style)
    story.append(KeepTogether([dq_heading, dq_rule, dq_intro, first_note_para]))

    for note in DATA_QUALITY_NOTES[1:]:
        safe_note = note.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        if ":" in safe_note:
            label, rest = safe_note.split(":", 1)
            safe_note = f"<b>{label}:</b>{rest}"
        story.append(Paragraph(f"\u2022 {safe_note}", note_style))

    doc.build(story, onFirstPage=_on_cover_page, onLaterPages=_on_later_pages)
    print(f"  PDF saved: {pdf_path}")


# ===================================================================
# Markdown generation
# ===================================================================
def build_markdown(normalized, md_path):
    lines = []

    # --- Title + Stats ---
    total_items = len(normalized)
    unique_submitters = len({item["submitter"].strip().lower() for item in normalized})
    unique_buildings = len({item["building_name"] for item in normalized})
    unique_rooms = len({(item["building_code"], item["room"]) for item in normalized})
    unique_cats = len({item["category"] for item in normalized})

    # Collect active categories
    cat_counts_md = defaultdict(int)
    for item in normalized:
        cat_counts_md[item["category"]] += 1
    active_cats = [c for c in CATEGORIES if cat_counts_md.get(c, 0) > 0]

    lines.append("# Classroom Improvement Requests")
    lines.append("")
    lines.append("## Spring 2026")
    lines.append("")
    lines.append("**Office of Institutional Effectiveness**")
    lines.append("Ohio Wesleyan University")
    lines.append("")
    lines.append("Report generated: February 26, 2026")
    lines.append("Data sources:")
    lines.append("")
    lines.append("- Classroom Improvement Request Form")
    lines.append("- Capital Improvement Expenses Spreadsheet")
    lines.append("")
    lines.append("| Metric | Value |")
    lines.append("|---|---|")
    lines.append(f"| Total discrete improvement items | {total_items} |")
    lines.append(f"| Unique submitters | {unique_submitters} |")
    lines.append(f"| Buildings represented | {unique_buildings} |")
    lines.append(f"| Rooms/spaces represented | {unique_rooms} |")
    lines.append(f"| Improvement categories | {unique_cats} |")
    lines.append("")

    # --- About This Report ---
    lines.append("## About This Report")
    lines.append("")
    lines.append("Each submitted improvement request was reviewed, normalized into a "
                 "discrete actionable item, and classified into one of the following "
                 "categories:")
    lines.append("")
    for cat in active_cats:
        lines.append(f"- {cat}")
    lines.append("")
    lines.append("The data is presented in two ways. **Summary by Improvement Type** "
                 "organizes all items by category, making it easy to see the scope of "
                 "each type of need across campus. **Summary by Building & Room** "
                 "organizes all items by location, showing everything needed in each space.")
    lines.append("")

    # --- Summary by Improvement Type ---
    lines.append("## Summary by Improvement Type")
    lines.append("")
    lines.append("Each category shows the count of discrete items and the buildings "
                 "where those needs were identified.")
    lines.append("")

    cat_data = defaultdict(list)
    for item in normalized:
        cat_data[item["category"]].append(item)

    for cat in CATEGORIES:
        items = cat_data.get(cat, [])
        if not items:
            continue
        bldg_set = sorted({i["building_name"] for i in items})
        lines.append(f"### {cat} — {len(items)} item{'s' if len(items) != 1 else ''}")
        lines.append("")
        lines.append(f"Buildings: {', '.join(bldg_set)}")
        lines.append("")
        by_room = defaultdict(list)
        for i in items:
            by_room[(i["building_code"], i["room"])].append(i)
        for (bcode, room), room_items in sorted(by_room.items()):
            for ri in room_items:
                lines.append(f"- **{bcode} {room}**: {ri['description']} *({ri['submitter']})*")
        lines.append("")

    # --- Summary by Building & Room ---
    lines.append("## Summary by Building & Room")
    lines.append("")
    lines.append("Organized by building, then room, showing all improvement items "
                 "for each location.")
    lines.append("")

    bldg_data = defaultdict(lambda: defaultdict(list))
    for item in normalized:
        bldg_data[item["building_name"]][item["room"]].append(item)

    for code in sorted(BUILDING_CODES.keys()):
        name = BUILDING_CODES[code]
        if name not in bldg_data:
            continue
        rooms = bldg_data[name]
        total_for_bldg = sum(len(v) for v in rooms.values())
        lines.append(f"### {name} ({code}) — {total_for_bldg} item{'s' if total_for_bldg != 1 else ''}")
        lines.append("")
        for room in sorted(rooms.keys()):
            items = rooms[room]
            cat_set = sorted({i["category"] for i in items})
            lines.append(f"**Room {room}** ({len(items)} item{'s' if len(items) != 1 else ''}: {', '.join(cat_set)})")
            lines.append("")
            for i in items:
                lines.append(f"- [{i['category']}] {i['description']} *({i['submitter']})*")
            lines.append("")

    # --- Data Quality Notes ---
    lines.append("## Data Quality Notes")
    lines.append("")
    lines.append("The following notes document data quality issues encountered "
                 "during normalization of the raw submissions.")
    lines.append("")
    for note in DATA_QUALITY_NOTES:
        if ":" in note:
            label, rest = note.split(":", 1)
            lines.append(f"- **{label}:**{rest}")
        else:
            lines.append(f"- {note}")
    lines.append("")

    os.makedirs(os.path.dirname(md_path), exist_ok=True)
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print(f"  Markdown saved: {md_path}")


# ===================================================================
# HTML generation
# ===================================================================
def _html_escape(text):
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def build_html(normalized, html_path):
    total_items = len(normalized)
    unique_submitters = len({item["submitter"].strip().lower() for item in normalized})
    unique_buildings = len({item["building_name"] for item in normalized})
    unique_rooms = len({(item["building_code"], item["room"]) for item in normalized})
    unique_cats = len({item["category"] for item in normalized})

    parts = []
    parts.append("""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Classroom Improvement Requests — Spring 2026</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Source+Sans+Pro:ital,wght@0,400;0,600;0,700;1,400&display=swap" rel="stylesheet">
<style>
:root {
  --owu-black: #1E1E1E;
  --owu-red: #A71930;
  --owu-red-bright: #D52B1E;
  --owu-gray: #777777;
  --owu-gray-light: #E9EAEA;
}
* { margin: 0; padding: 0; box-sizing: border-box; }
body {
  font-family: "Source Sans Pro", "Gill Sans", sans-serif;
  color: var(--owu-black);
  font-size: 1.15rem;
  line-height: 1.7;
  background: #fff;
}
.header-band {
  background: var(--owu-red);
  color: #fff;
  padding: 2rem 2rem 1.5rem;
}
.header-band h1 {
  font-size: 2.4rem;
  font-weight: 700;
  margin-bottom: 0.25rem;
}
.header-band .subtitle {
  font-size: 1.4rem;
  font-weight: 400;
  opacity: 0.9;
}
.container {
  max-width: 960px;
  margin: 0 auto;
  padding: 2rem;
}
.meta {
  color: var(--owu-gray);
  font-size: 1.05rem;
  margin-bottom: 1.5rem;
}
table.stats {
  border-collapse: collapse;
  margin-bottom: 2rem;
  width: 100%;
  max-width: 500px;
}
table.stats td {
  padding: 0.6rem 1rem;
  border-bottom: 1px solid var(--owu-gray-light);
  font-size: 1.1rem;
}
table.stats tr:last-child td {
  border-bottom: 2px solid var(--owu-red);
}
table.stats td:last-child {
  font-weight: 700;
  text-align: center;
  width: 80px;
}
h2 {
  color: var(--owu-red);
  font-size: 1.7rem;
  margin: 2.5rem 0 0.5rem;
  border-bottom: 2px solid var(--owu-gray-light);
  padding-bottom: 0.3rem;
}
h3 {
  color: var(--owu-black);
  font-size: 1.25rem;
  margin: 1.4rem 0 0.3rem;
}
.building-label {
  font-size: 1rem;
  color: var(--owu-gray);
  margin-bottom: 0.4rem;
}
.room-header {
  color: var(--owu-gray);
  font-weight: 600;
  font-size: 1.05rem;
  margin: 0.8rem 0 0.2rem 0.5rem;
}
ul {
  list-style: disc;
  margin-left: 2rem;
  margin-bottom: 0.5rem;
}
ul li {
  margin-bottom: 0.3rem;
  font-size: 1.05rem;
}
ul li .submitter {
  font-style: italic;
  color: var(--owu-gray);
}
.notes-section ul li {
  margin-bottom: 0.6rem;
  line-height: 1.5;
}
</style>
</head>
<body>
<div class="header-band">
  <h1>Classroom Improvement Requests</h1>
  <div class="subtitle">Spring 2026</div>
  <div class="subtitle" style="margin-top: 0.8rem; font-size: 1rem; opacity: 0.85;">Office of Institutional Effectiveness &middot; Ohio Wesleyan University</div>
</div>
<div class="container">
<div class="meta">
  Report generated: February 26, 2026<br>
  Data sources:<br>
  Classroom Improvement Request Form<br>
  Capital Improvement Expenses Spreadsheet
</div>
<table class="stats">""")

    stats = [
        ("Total discrete improvement items", total_items),
        ("Unique submitters", unique_submitters),
        ("Buildings represented", unique_buildings),
        ("Rooms/spaces represented", unique_rooms),
        ("Improvement categories", unique_cats),
    ]
    for label, val in stats:
        parts.append(f"  <tr><td>{label}</td><td>{val}</td></tr>")
    parts.append("</table>")

    # --- About This Report ---
    cat_counts_html = defaultdict(int)
    for item in normalized:
        cat_counts_html[item["category"]] += 1
    active_cats = [c for c in CATEGORIES if cat_counts_html.get(c, 0) > 0]

    parts.append("<h2>About This Report</h2>")
    parts.append("<p>Each submitted improvement request was reviewed, normalized into a "
                 "discrete actionable item, and classified into one of the following "
                 "categories:</p>")
    parts.append("<ul>")
    for cat in active_cats:
        parts.append(f"  <li>{_html_escape(cat)}</li>")
    parts.append("</ul>")
    parts.append("<p>The data is presented in two ways. <strong>Summary by Improvement "
                 "Type</strong> organizes all items by category, making it easy to see "
                 "the scope of each type of need across campus. <strong>Summary by "
                 "Building &amp; Room</strong> organizes all items by location, showing "
                 "everything needed in each space.</p>")

    # --- Summary by Improvement Type ---
    parts.append("<h2>Summary by Improvement Type</h2>")
    parts.append("<p>Each category shows the count of discrete items and the buildings "
                 "where those needs were identified.</p>")

    cat_data = defaultdict(list)
    for item in normalized:
        cat_data[item["category"]].append(item)

    for cat in CATEGORIES:
        items = cat_data.get(cat, [])
        if not items:
            continue
        bldg_set = sorted({i["building_name"] for i in items})
        safe_cat = _html_escape(cat)
        parts.append(f"<h3>{safe_cat} — {len(items)} item{'s' if len(items) != 1 else ''}</h3>")
        parts.append(f'<div class="building-label">Buildings: {_html_escape(", ".join(bldg_set))}</div>')
        parts.append("<ul>")
        by_room = defaultdict(list)
        for i in items:
            by_room[(i["building_code"], i["room"])].append(i)
        for (bcode, room), room_items in sorted(by_room.items()):
            for ri in room_items:
                desc = _html_escape(ri["description"])
                submitter = _html_escape(ri["submitter"])
                parts.append(f'  <li><strong>{bcode} {room}</strong>: {desc} '
                             f'<span class="submitter">({submitter})</span></li>')
        parts.append("</ul>")

    # --- Summary by Building & Room ---
    parts.append("<h2>Summary by Building &amp; Room</h2>")
    parts.append("<p>Organized by building, then room, showing all improvement items "
                 "for each location.</p>")

    bldg_data = defaultdict(lambda: defaultdict(list))
    for item in normalized:
        bldg_data[item["building_name"]][item["room"]].append(item)

    for code in sorted(BUILDING_CODES.keys()):
        name = BUILDING_CODES[code]
        if name not in bldg_data:
            continue
        rooms = bldg_data[name]
        total_for_bldg = sum(len(v) for v in rooms.values())
        safe_name = _html_escape(name)
        parts.append(f"<h3>{safe_name} ({code}) — {total_for_bldg} "
                     f"item{'s' if total_for_bldg != 1 else ''}</h3>")
        for room in sorted(rooms.keys()):
            items = rooms[room]
            cat_set = sorted({i["category"] for i in items})
            parts.append(f'<div class="room-header">Room {room} ({len(items)} '
                         f"item{'s' if len(items) != 1 else ''}: "
                         f"{_html_escape(', '.join(cat_set))})</div>")
            parts.append("<ul>")
            for i in items:
                desc = _html_escape(i["description"])
                submitter = _html_escape(i["submitter"])
                cat = _html_escape(i["category"])
                parts.append(f'  <li>[{cat}] {desc} '
                             f'<span class="submitter">({submitter})</span></li>')
            parts.append("</ul>")

    # --- Data Quality Notes ---
    parts.append('<h2>Data Quality Notes</h2>')
    parts.append("<p>The following notes document data quality issues encountered "
                 "during normalization of the raw submissions.</p>")
    parts.append('<div class="notes-section"><ul>')
    for note in DATA_QUALITY_NOTES:
        safe_note = _html_escape(note)
        if ":" in safe_note:
            label, rest = safe_note.split(":", 1)
            safe_note = f"<strong>{label}:</strong>{rest}"
        parts.append(f"  <li>{safe_note}</li>")
    parts.append("</ul></div>")

    parts.append("</div>")  # .container
    parts.append('<footer style="border-top: 2px solid #A71930; margin-top: 3rem; '
                 'padding: 1rem 2rem; color: #777; font-size: 0.9rem; text-align: center;">')
    parts.append("Office of Institutional Effectiveness &middot; Ohio Wesleyan University")
    parts.append("</footer>")
    parts.append("</body>")
    parts.append("</html>")

    os.makedirs(os.path.dirname(html_path), exist_ok=True)
    with open(html_path, "w", encoding="utf-8") as f:
        f.write("\n".join(parts))
    print(f"  HTML saved: {html_path}")


# ===================================================================
# Capital project request spreadsheet
# ===================================================================
def build_capital_xlsx(projects, xlsx_path, sheet_title="Capital Project Requests"):
    """Generate a spreadsheet in the capital project request form format."""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_title

    headers = [
        "Timestamp",
        "Department name",
        "Submitter name",
        "Project name",
        "Purpose",
        "Impact of Inaction (1-5)",
        "Student Benefit (1-5)",
        "Ability to Accomplish (1-5)",
        "Restricted fund",
        "Additional info/cost estimate",
        "Written estimate (yes/no)",
    ]
    ws.append(headers)

    for proj in projects:
        ws.append([
            proj["timestamp"],
            proj["department"],
            proj["submitter"],
            proj["project_name"],
            proj["purpose"],
            proj["impact"],
            proj["student_benefit"],
            proj["ability"],
            proj["restricted_fund"],
            proj["additional_info"],
            proj["written_estimate"],
        ])

    _apply_header_style(ws, len(headers))

    # Column widths
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 15
    ws.column_dimensions["D"].width = 45
    ws.column_dimensions["E"].width = 60
    ws.column_dimensions["F"].width = 12
    ws.column_dimensions["G"].width = 12
    ws.column_dimensions["H"].width = 12
    ws.column_dimensions["I"].width = 15
    ws.column_dimensions["J"].width = 80
    ws.column_dimensions["K"].width = 14

    # Wrap text on purpose and additional info columns
    wrap_align = Alignment(wrap_text=True, vertical="top")
    for row_idx in range(2, ws.max_row + 1):
        ws.cell(row=row_idx, column=5).alignment = wrap_align
        ws.cell(row=row_idx, column=10).alignment = wrap_align

    ws.auto_filter.ref = ws.dimensions
    wb.save(xlsx_path)
    print(f"  Capital project requests saved: {xlsx_path}")


# ===================================================================
# Work tickets spreadsheet
# ===================================================================
def build_work_tickets_xlsx(normalized, work_ticket_indices, safety_indices,
                            xlsx_path):
    """Generate a spreadsheet of routine work ticket items.

    Uses the same 11-column format as capital project requests so items
    can be moved between the two lists easily.
    """
    rows = []
    for idx in sorted(work_ticket_indices):
        item = normalized[idx]
        priority = "Safety" if idx in safety_indices else "Standard"
        additional = (
            f"Room: {item['building_code']} {item['room']}\n"
            f"Category: {item['category']}\n"
            f"Submitter: {item['submitter']}"
        )
        if item.get("notes"):
            additional += f"\nNotes: {item['notes']}"
        if priority == "Safety":
            additional += "\nPriority: Safety"
        rows.append({
            "timestamp": item["date"],
            "department": "Provost's Office",
            "submitter": "Dale Brugh",
            "project_name": (
                f"{item['building_code']} {item['room']} — "
                f"{item['category']}"
            ),
            "purpose": item["description"],
            "impact": "",
            "student_benefit": "",
            "ability": "",
            "restricted_fund": "Not identified",
            "additional_info": additional,
            "written_estimate": "No",
        })
    build_capital_xlsx(rows, xlsx_path, sheet_title="Work Tickets")


# ===================================================================
# Departmental work tickets spreadsheet
# ===================================================================
def build_dept_work_tickets_xlsx(dept_items, work_ticket_indices,
                                  safety_indices, duplicate_indices, xlsx_path):
    """Generate a spreadsheet of departmental routine work ticket items.

    Uses the same 11-column format as capital project requests so items
    can be moved between the two lists easily.
    """
    rows = []
    for idx in sorted(work_ticket_indices):
        if idx in duplicate_indices:
            continue
        item = dept_items[idx]
        priority = "Safety" if idx in safety_indices else "Standard"
        is_classroom = "Yes" if item.get("is_classroom", False) else "No"
        additional = (
            f"Room: {item['building_code']} {item['room']}\n"
            f"Category: {item['category']}\n"
            f"Classroom: {is_classroom}"
        )
        if priority == "Safety":
            additional += "\nPriority: Safety"
        rows.append({
            "timestamp": item["date"],
            "department": item["department"],
            "submitter": "Dale Brugh",
            "project_name": (
                f"{item['building_code']} {item['room']} — "
                f"{item['category']}"
            ),
            "purpose": item["description"],
            "impact": "",
            "student_benefit": "",
            "ability": "",
            "restricted_fund": "Not identified",
            "additional_info": additional,
            "written_estimate": "No",
        })
    build_capital_xlsx(rows, xlsx_path,
                       sheet_title="Departmental Work Tickets")


# ===================================================================
# Main
# ===================================================================
def main():
    print("Generating classroom improvement request reports...")
    print()

    os.makedirs(os.path.join(BASE_DIR, "reports"), exist_ok=True)

    csv_rows = read_csv(CSV_PATH)
    print(f"  Read {len(csv_rows) - 1} submissions from CSV")
    print(f"  Normalized to {len(NORMALIZED_ITEMS)} discrete improvement items")
    print()

    build_pdf(NORMALIZED_ITEMS, PDF_PATH)
    build_markdown(NORMALIZED_ITEMS, MD_PATH)
    build_html(NORMALIZED_ITEMS, HTML_PATH)

    # Classification summary
    n_capital = len(NORMALIZED_ITEMS) - len(WORK_TICKET_INDICES) - len(EXCLUDED_INDICES)
    print()
    print(f"  Item classification:")
    print(f"    Capital project items: {n_capital}")
    print(f"    Work tickets:          {len(WORK_TICKET_INDICES)}")
    print(f"    Excluded:              {len(EXCLUDED_INDICES)}")
    print()

    build_capital_xlsx(CAPITAL_PROJECTS, CAPITAL_XLSX_PATH)
    build_work_tickets_xlsx(NORMALIZED_ITEMS, WORK_TICKET_INDICES,
                            SAFETY_WORK_TICKETS, WORK_TICKETS_XLSX_PATH)

    # Departmental (non-classroom) outputs
    n_dept = len(DEPARTMENTAL_ITEMS)
    n_dept_dup = len(DEPT_DUPLICATE_INDICES)
    n_dept_wt = len(DEPT_WORK_TICKET_INDICES - DEPT_DUPLICATE_INDICES)
    n_dept_cap = n_dept - len(DEPT_WORK_TICKET_INDICES) - n_dept_dup
    print()
    print(f"  Departmental submissions: {n_dept}")
    print(f"    Duplicates (in classroom data): {n_dept_dup}")
    print(f"    Work tickets:                   {n_dept_wt}")
    print(f"    Capital project items:           {n_dept_cap}")
    print()

    build_capital_xlsx(DEPARTMENTAL_CAPITAL_PROJECTS, DEPT_CAPITAL_XLSX_PATH)
    build_dept_work_tickets_xlsx(DEPARTMENTAL_ITEMS, DEPT_WORK_TICKET_INDICES,
                                 DEPT_SAFETY_WORK_TICKETS,
                                 DEPT_DUPLICATE_INDICES,
                                 DEPT_WORK_TICKETS_XLSX_PATH)
    print()
    print("Done.")


if __name__ == "__main__":
    main()
