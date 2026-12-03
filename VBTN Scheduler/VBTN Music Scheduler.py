"""
VBTN Music Team - Balanga + Orani schedule generator
----------------------------------------------------
Reads:
  1. the roster/database CSV   (Name, Singer, Acoustic, Electric, Bass, Keyboard, Drums)
  2. the Google Form responses (Timestamp, Name, Your UNAVAILABILITIES)
Writes:
  schedule.xlsx  -> one sheet per team (Balanga, Orani) styled like the sample,
                    plus a "Summary" sheet (counts per person + warnings)
  and prints the same tables in the console.

Rules implemented
  Balanga: song leader + 2 to 4 backups, Acoustic, Bass, Drums (required),
           Electric and Keyboard (left blank if nobody is available)
  Orani:   song leader + 2 to 3 backups, Acoustic (required),
           Bass, Keyboard and Drums (left blank if nobody is available)
  - Orani can only use the people listed in ORANI_EXCLUSIVE / ORANI_SHARED.
    ORANI_EXCLUSIVE people are never used in Balanga; ORANI_SHARED people can be
    used in either team (but never in both teams on the same date).
  - A person is never used twice on the same date, and never more than
    MAX_PER_MONTH times per month in total (Balanga + Orani together).
  - Song leaders can only be the people in LEADERS_PRIORITY / LEADERS_OTHER
    (Balanga uses the priority group first).
  - Orani always gets an acoustic player. If the only acoustic players left are
    already at MAX_PER_MONTH, the one with the fewest dates is used anyway (a warning
    tells you who went over the maximum).
  - Band lead (Balanga): one of BAND_LEADS who is already scheduled that date is
    highlighted in bright blue; if none is scheduled there is no band lead.
  - Unticked dates in the form = available. Members who did NOT submit the form
    are guaranteed at least 2 dates per month (as far as availability allows).
  - Everyone else is rotated fairly (fewest assignments first).

Usage:   python make_schedule.py
Requires: pip install pandas openpyxl
"""

import calendar
import random
from collections import defaultdict
from datetime import date, datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# CONFIG - edit these every time you make a new schedule
# ----------------------------------------------------------------------------
DATABASE_CSV = "VBTN_Music_Database.csv"
RESPONSES_CSV = "VBTN_Music_Team_Unavailabilities_-_Form_Responses.csv"
OUTPUT_XLSX = "schedule.xlsx"

MONTHS = [(2026, 11), (2026, 12)]          # (year, month) -> every Sunday is included
EXTRA_DATES = [                            # prayer meetings / special dates, e.g. date(2026, 11, 4)
    # date(2026, 11, 4),
]

NON_RESPONDER_MIN = 2  # dates per month guaranteed to people who did not answer
MAX_PER_MONTH = 2      # nobody is assigned more than this many times per month (both teams together)
RANDOM_SEED = 1        # change the number to get a different (still valid) schedule
DATE_FORMAT = "%b-%d-%Y"   # how dates look in the form, e.g. Nov-1-2026

ROLES = ["Singer", "Acoustic", "Electric", "Bass", "Keyboard", "Drums"]

# Use the exact names from the database. (A short name like "Kim" would match both
# "Kim S." and "Kim M.".)
BAND_LEADS = ["Chester", "Daniel", "JR", "Alvin", "Micah"]
LEADERS_PRIORITY = ["Shiela", "Kaye", "Jessie", "Kim S.", "Nico"]
LEADERS_OTHER = ["Anna", "Jaimie", "Yness", "Segfred", "Diana", "Izza", "Reisha", "Chammy"]

# Orani team members
ORANI_EXCLUSIVE = ["Chammy", "Izza", "Joy", "Reisha", "Ladylyn", "Vic", "Mariel"]
ORANI_SHARED = ["Reymond", "Jaimie", "Kaye", "Diana", "Keith", "Karen", "Gerlie", "Joie",
                "Jiyan", "Queenie"]

# Team rules.  "backups" = (minimum, normal, maximum).  roles: True = required,
# False = optional (left blank when nobody is available).
# "layout" = the rows of the sheet: (label, kind, extra).  An empty label means
# "same label as the row above" (the cells get merged).
TEAMS = {
    "Balanga": {
        "backups": (2, 3, 4),
        "roles": {"Acoustic": True, "Electric": False, "Bass": True,
                  "Keyboard": False, "Drums": True},
        "priority_leaders": True,
        "band_lead": True,
        "layout": [
            ("SONG LEADER", "leader", None),
            ("BACK UP", "backup", 0), ("", "backup", 1),
            ("ACOUSTIC/ELECTRIC", "role", "Acoustic"), ("", "role", "Electric"),
            ("BASS", "role", "Bass"),
            ("KEYBOARD", "role", "Keyboard"),
            ("DRUMS/BEATBOX", "role", "Drums"),
        ],
    },
    "Orani": {
        "backups": (2, 2, 3),
        "roles": {"Acoustic": True, "Bass": False, "Keyboard": False, "Drums": False},
        "priority_leaders": False,   # everybody eligible takes turns equally
        "band_lead": False,
        "layout": [
            ("SONG LEADER", "leader", None),
            ("BACK UP", "backup", 0), ("", "backup", 1),
            ("ACOUSTIC", "role", "Acoustic"),
            ("BASS", "role", "Bass"),
            ("KEYBOARD", "role", "Keyboard"),
            ("DRUMS/BEATBOX", "role", "Drums"),
        ],
    },
}
# Roles that must be filled on EVERY date, even if that means going over MAX_PER_MONTH
# (only when nobody else who plays that role is free).
ALWAYS_FILL = {"Orani": ["Acoustic"]}
FILL_TEAMS = ["Orani", "Balanga"]   # the smaller team is filled first on each date
# Rarest roles are filled first so they don't get "stolen" by an earlier role.
ROLE_ORDER = ["Drums", "Bass", "Acoustic", "Keyboard", "Electric"]


# ----------------------------------------------------------------------------
# LOAD DATA
# ----------------------------------------------------------------------------
def norm(name):
    return " ".join(str(name).strip().casefold().split())


def load_roster(path):
    df = pd.read_csv(path)
    df.columns = [c.strip() for c in df.columns]
    roster = {}  # display name -> set of roles
    for _, row in df.iterrows():
        name = str(row["Name"]).strip()
        roles = {r for r in ROLES if r in df.columns
                 and str(row[r]).strip().lower() == "yes"}
        roster[name] = roles
    return roster


def load_unavailability(path, roster, warnings):
    """Return (responded_names, {name: set(unavailable dates)})."""
    df = pd.read_csv(path)
    df.columns = [c.strip() for c in df.columns]
    date_col = [c for c in df.columns if "UNAVAILAB" in c.upper()][0]
    df["_ts"] = pd.to_datetime(df["Timestamp"], errors="coerce")
    df = df.sort_values("_ts").drop_duplicates("Name", keep="last")  # latest answer wins

    keys = {norm(n): n for n in roster}
    responded, unavailable = set(), {}
    for _, row in df.iterrows():
        raw = str(row["Name"]).strip()
        key = norm(raw)
        if key in keys:
            name = keys[key]
        else:  # try a unique prefix match, e.g. "Jan" -> only if exactly one "Jan ..."
            matches = [n for k, n in keys.items() if k.startswith(key + " ")]
            if len(matches) == 1:
                name = matches[0]
            else:
                why = "matches several people" if matches else "is not in the database"
                warnings.append(f"Form name '{raw}' {why} - its answers were IGNORED.")
                continue
        days = set()
        cell = row[date_col]
        if isinstance(cell, str):
            for token in cell.split(","):
                try:
                    days.add(datetime.strptime(token.strip(), DATE_FORMAT).date())
                except ValueError:
                    pass  # e.g. "None" / blank
        responded.add(name)
        unavailable[name] = days
    return responded, unavailable


def build_dates():
    dates = set(EXTRA_DATES)
    for y, m in MONTHS:
        for week in calendar.monthcalendar(y, m):
            if week[calendar.SUNDAY] != 0:
                dates.add(date(y, m, week[calendar.SUNDAY]))
    return sorted(dates)


def resolve_names(specs, roster, warnings, role=None, label="Name"):
    """Turn a list of names into exact database names (optionally with a given role)."""
    found = set()
    for spec in specs:
        key = norm(spec)
        matches = [n for n in roster
                   if (role is None or role in roster[n])
                   and (norm(n) == key or norm(n).startswith(key + " "))]
        if not matches:
            warnings.append(f"{label} '{spec}' was not found in the database.")
        found.update(matches)
    return found


# ----------------------------------------------------------------------------
# SCHEDULER
# ----------------------------------------------------------------------------
def make_schedule(roster, responded, unavailable, dates, warnings):
    rng = random.Random(RANDOM_SEED)

    exclusive = resolve_names(ORANI_EXCLUSIVE, roster, warnings, label="Orani member")
    shared = resolve_names(ORANI_SHARED, roster, warnings, label="Orani member") - exclusive
    pools = {"Orani": exclusive | shared,
             "Balanga": set(roster) - exclusive}
    priority = resolve_names(LEADERS_PRIORITY, roster, warnings, role="Singer", label="Song leader")
    other = resolve_names(LEADERS_OTHER, roster, warnings, role="Singer", label="Song leader") - priority
    band_leads = resolve_names(BAND_LEADS, roster, warnings, label="Band lead")

    leader_pool = priority | other
    non_responders = {n for n in roster if n not in responded}
    month_count = defaultdict(int)   # (name, (y, m)) -> times scheduled (both teams)
    total_count = defaultdict(int)
    leader_count = defaultdict(int)
    band_lead_count = defaultdict(int)
    last_served = {}                 # name -> index of the last date they served
    schedule = []

    for idx, d in enumerate(dates):
        ym = (d.year, d.month)
        used = set()                 # everybody already placed on this date (any team)
        row = {"date": d}

        def need_of(name):
            if name not in non_responders:
                return 0
            return max(0, NON_RESPONDER_MIN - month_count[(name, ym)])

        def key(name):
            consecutive = 1 if last_served.get(name) == idx - 1 else 0
            return (-need_of(name), consecutive, month_count[(name, ym)],
                    total_count[name], rng.random())

        def leader_key(name):
            consecutive = 1 if last_served.get(name) == idx - 1 else 0
            return (leader_count[name], consecutive, month_count[(name, ym)],
                    total_count[name], rng.random())

        def free(name):
            return (name not in used
                    and d not in unavailable.get(name, set())
                    and month_count[(name, ym)] < MAX_PER_MONTH)

        def backup_key(name):
            # keep potential song leaders for leading, so they don't reach the
            # monthly maximum as back-ups before their turn
            is_leader = 1 if name in leader_pool else 0
            consecutive = 1 if last_served.get(name) == idx - 1 else 0
            return (-need_of(name), is_leader, consecutive, month_count[(name, ym)],
                    total_count[name], rng.random())

        for team in FILL_TEAMS:
            cfg, pool = TEAMS[team], pools[team]
            t = {"Leader": None, "Backups": [], "BandLead": None}
            team_used = set()

            # instruments
            for role in ROLE_ORDER:
                if role not in cfg["roles"]:
                    continue
                cands = sorted((n for n in pool if role in roster[n] and free(n)), key=key)
                if not cands and role in ALWAYS_FILL.get(team, []):
                    cands = sorted((n for n in pool
                                    if role in roster[n] and n not in used
                                    and d not in unavailable.get(n, set())), key=key)
                    if cands:
                        warnings.append(
                            f"{team} {d:%b %d, %Y}: {cands[0]} is assigned for {role} a "
                            f"{month_count[(cands[0], ym)] + 1}rd time this month "
                            f"(over the maximum of {MAX_PER_MONTH}) because no other {role} "
                            f"player in the {team} list is free.")
                if cands:
                    t[role] = cands[0]
                    used.add(cands[0])
                    team_used.add(cands[0])
                else:
                    t[role] = None
                    if cfg["roles"][role]:
                        warnings.append(f"{team} {d:%b %d, %Y}: nobody available for {role} "
                                        f"(unavailable or already at {MAX_PER_MONTH} dates this month).")

            # song leader
            if cfg["priority_leaders"]:
                groups = [priority & pool, other & pool]
            else:
                groups = [(priority | other) & pool]
            for group in groups:
                cands = sorted((n for n in group if free(n)), key=leader_key)
                if cands:
                    t["Leader"] = cands[0]
                    used.add(cands[0])
                    team_used.add(cands[0])
                    leader_count[cands[0]] += 1
                    break
            if not t["Leader"]:
                warnings.append(f"{team} {d:%b %d, %Y}: no song leader available "
                                f"(unavailable or already at {MAX_PER_MONTH} dates this month).")

            # back-up singers
            b_min, b_target, b_max = cfg["backups"]
            while len(t["Backups"]) < b_max:
                cands = sorted((n for n in pool if "Singer" in roster[n] and free(n)), key=backup_key)
                if not cands:
                    break
                if len(t["Backups"]) >= b_target and need_of(cands[0]) == 0:
                    break
                t["Backups"].append(cands[0])
                used.add(cands[0])
                team_used.add(cands[0])
            if len(t["Backups"]) < b_min:
                warnings.append(f"{team} {d:%b %d, %Y}: only {len(t['Backups'])} back-up singer(s) "
                                f"available (minimum {b_min}).")

            # band lead: only among the listed people already scheduled in this team today
            if cfg["band_lead"]:
                scheduled = sorted(n for n in team_used if n in band_leads)
                if scheduled:
                    lead = min(scheduled, key=lambda n: (band_lead_count[n], rng.random()))
                    t["BandLead"] = lead
                    band_lead_count[lead] += 1

            row[team] = t

        for n in used:
            month_count[(n, ym)] += 1
            total_count[n] += 1
            last_served[n] = idx
        schedule.append(row)

    # Report people who did not answer but could not reach the minimum
    months = sorted({(d.year, d.month) for d in dates})
    for n in sorted(non_responders):
        if not roster[n]:
            continue
        for ym in months:
            if month_count[(n, ym)] < NON_RESPONDER_MIN:
                warnings.append(
                    f"{n} (no form answer) has only {month_count[(n, ym)]} date(s) in "
                    f"{calendar.month_abbr[ym[1]]} {ym[0]} - needs {NON_RESPONDER_MIN} "
                    f"(not enough open slots in their team/role).")
    return schedule, month_count, total_count, non_responders, exclusive, shared


# ----------------------------------------------------------------------------
# GRID (shared by the Excel file and the console)
# ----------------------------------------------------------------------------
def day_cells(t, layout, mark_band_lead=False):
    """The text cells of one date column for one team, top to bottom.
    mark_band_lead=True adds " *" after the band lead (used for the console)."""
    def up(x):
        if not x:
            return ""
        text = x.upper()
        if mark_band_lead and x == t.get("BandLead"):
            text += " *"
        return text

    cells = []
    for _label, kind, arg in layout:
        if kind == "leader":
            cells.append(up(t["Leader"]))
        elif kind == "backup":
            cells.append(", ".join(up(n) for n in t["Backups"][2 * arg:2 * arg + 2]))
        else:
            cells.append(up(t.get(arg)))
    return cells


def print_console(schedule, per_block=5):
    """Print each team's schedule as text tables (5 dates per block so it fits)."""
    for team, cfg in TEAMS.items():
        layout = cfg["layout"]
        label_w = max(len(x[0]) for x in layout + [("ASSIGNMENT", 0, 0)]) + 1
        print(f"\n===== {team.upper()} =====")
        for start in range(0, len(schedule), per_block):
            block = schedule[start:start + per_block]
            cols = [day_cells(day[team], layout, mark_band_lead=True) for day in block]
            heads = [f"{day['date']:%b} {day['date'].day}" for day in block]
            widths = [max(len(h), *(len(c) for c in col)) + 2 for h, col in zip(heads, cols)]
            line = "+" + "-" * (label_w + 1) + "".join("+" + "-" * w for w in widths) + "+"
            print(line)
            print("| " + "ASSIGNMENT".ljust(label_w) +
                  "".join("|" + h.center(w) for h, w in zip(heads, widths)) + "|")
            print(line)
            for r, (label, _k, _a) in enumerate(layout):
                print("| " + label.ljust(label_w) +
                      "".join("|" + col[r].center(w) for col, w in zip(cols, widths)) + "|")
            print(line)
            if cfg["band_lead"]:
                print("* = band lead")
            print()


# ----------------------------------------------------------------------------
# EXCEL OUTPUT (looks like the sample picture)
# ----------------------------------------------------------------------------
def write_team_sheet(ws, team, cfg, schedule):
    navy = PatternFill("solid", fgColor="1F3A7D")
    grey = PatternFill("solid", fgColor="A6A6A6")
    green = PatternFill("solid", fgColor="70A35A")
    bright_blue = PatternFill("solid", fgColor="0070FF")
    white_font = Font(bold=True, color="FFFFFF", size=12)
    black_bold = Font(bold=True, color="000000", size=12)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    layout = cfg["layout"]
    last_col = len(schedule) + 1
    first_row, last_row = 3, 2 + len(layout)

    # Row 1: title
    ws.cell(1, 1).fill = grey
    ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=last_col)
    ws.cell(1, 2, team.upper()).font = black_bold
    for c in range(2, last_col + 1):
        ws.cell(1, c).fill = grey
        ws.cell(1, c).alignment = center

    # Left labels (rows with an empty label are merged with the row above)
    ws.cell(2, 1, "ASSIGNMENT")
    merge_from = None
    for i, (label, _kind, _arg) in enumerate(layout):
        r = first_row + i
        if label:
            ws.cell(r, 1, label)
            merge_from = r
        else:
            ws.merge_cells(start_row=merge_from, start_column=1, end_row=r, end_column=1)
    for r in range(2, last_row + 1):
        c = ws.cell(r, 1)
        c.fill, c.font, c.alignment, c.border = navy, white_font, center, border

    for i, day in enumerate(schedule):
        col = i + 2
        t = day[team]
        d = day["date"]
        head = ws.cell(2, col, f"{d.strftime('%b')} {d.day}")
        head.fill, head.font = navy, white_font
        head.alignment, head.border = center, border

        cells = day_cells(t, layout)
        for j, ((_label, kind, _arg), text) in enumerate(zip(layout, cells)):
            r = first_row + j
            c = ws.cell(r, col, text)
            c.alignment, c.border = center, border
            c.font = Font(bold=(kind == "leader"), size=12)
            if kind == "leader":
                c.fill = green
            if t.get("BandLead") and kind in ("leader", "role") and text == t["BandLead"].upper():
                c.fill = bright_blue
                c.font = Font(bold=True, color="FFFFFF", size=12)
        ws.column_dimensions[get_column_letter(col)].width = 24
    ws.column_dimensions["A"].width = 22
    for r in range(1, last_row + 1):
        ws.row_dimensions[r].height = 24

    if cfg["band_lead"]:
        note = ws.cell(last_row + 2, 1, "Bright blue = band lead")
        note.fill = bright_blue
        note.font = Font(bold=True, color="FFFFFF")
        ws.column_dimensions["A"].width = 24


def write_excel(schedule, roster, month_count, total_count, non_responders,
                exclusive, shared, dates, warnings, path):
    wb = Workbook()
    first = True
    for team, cfg in TEAMS.items():
        ws = wb.active if first else wb.create_sheet()
        ws.title = team
        first = False
        write_team_sheet(ws, team, cfg, schedule)

    # Summary sheet
    sm = wb.create_sheet("Summary")
    months = sorted({(d.year, d.month) for d in dates})
    header = ["Name", "Roles", "Team", "Answered form?"] + \
             [f"{calendar.month_abbr[m]} {y}" for y, m in months] + ["Total"]
    sm.append(header)
    for c in sm[1]:
        c.font = Font(bold=True)
    for n in sorted(roster):
        team = "Orani only" if n in exclusive else ("Balanga + Orani" if n in shared else "Balanga")
        sm.append([n, ", ".join(r for r in ROLES if r in roster[n]), team,
                   "No (counts as available)" if n in non_responders else "Yes"] +
                  [month_count[(n, ym)] for ym in months] + [total_count[n]])
    sm.append([])
    sm.append(["WARNINGS"])
    sm.cell(sm.max_row, 1).font = Font(bold=True)
    for w in warnings or ["None"]:
        sm.append([w])
    sm.column_dimensions["A"].width = 22
    sm.column_dimensions["B"].width = 24
    sm.column_dimensions["C"].width = 18
    sm.column_dimensions["D"].width = 26

    wb.save(path)


# ----------------------------------------------------------------------------
def main():
    warnings = []
    roster = load_roster(DATABASE_CSV)
    responded, unavailable = load_unavailability(RESPONSES_CSV, roster, warnings)
    dates = build_dates()
    (schedule, month_count, total_count, non_responders,
     exclusive, shared) = make_schedule(roster, responded, unavailable, dates, warnings)
    write_excel(schedule, roster, month_count, total_count, non_responders,
                exclusive, shared, dates, warnings, OUTPUT_XLSX)

    print_console(schedule)
    print(f"Dates scheduled: {', '.join(f'{d:%b %d}' for d in dates)}")
    print(f"Answered the form: {len(responded)} | did not answer: {len(non_responders)}")
    print(f"Saved -> {OUTPUT_XLSX}")
    if warnings:
        print(f"\n{len(warnings)} warning(s) (also listed in the Summary sheet):")
        for w in warnings:
            print(" -", w)


if __name__ == "__main__":
    main()
