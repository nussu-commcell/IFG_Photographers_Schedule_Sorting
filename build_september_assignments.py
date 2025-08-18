#!/usr/bin/env python3
"""
Build IFG September photographer assignments from availability + template + events.

Inputs:
- Availability Check IFG Photographers (Responses) - Form Responses 1.csv
- Shift Allocation Master - August.csv
- Shift Allocation Master - September.csv  (empty template with slots)
- September_Events.csv  (Date,Title,Start,End,Venue[,Photogs])

Output:
- Shift_Allocation_Master-September-FILLED.xlsx  (main Excel)
- Shift_Allocation_Master-September-FILLED.csv   (CSV mirror)

Install deps:
    pip install pandas numpy xlsxwriter

Run:
    python build_september_assignments.py \
      --availability "Availability Check IFG Photographers (Responses) - Form Responses 1.csv" \
      --august "Shift Allocation Master - August.csv" \
      --september_template "Shift Allocation Master - September.csv" \
      --events "September_Events.csv" \
      --out_prefix "Shift_Allocation_Master-September-FILLED"
"""
import argparse
import re
from collections import Counter, defaultdict
from pathlib import Path
from typing import Dict, List, Tuple, Optional

import numpy as np
import pandas as pd


# ---------- Utilities ----------
def normalize_slot_label(raw: str) -> str:
    """
    Convert form labels like '6th Sep: 9am - 1pm' → '6th Sep 9am - 1pm'
    Also normalizes 'Sept'/'September' to 'Sep'.
    """
    s = (raw or "").strip()
    s = s.replace("Sept", "Sep").replace("September", "Sep")
    s = s.replace(":", "")  # remove colon after date
    s = re.sub(r"\s+", " ", s)
    return s


def extract_day_from_col(col: str) -> Optional[int]:
    m = re.search(r"(\d{1,2})(st|nd|rd|th) Sep", col)
    return int(m.group(1)) if m else None


def slot_to_range_minutes(col: str) -> Optional[Tuple[int, int]]:
    """
    Column header like '6th Sep 9am - 1pm' → (540, 780) minutes.
    """
    m = re.search(r"(\d{1,2})(?:st|nd|rd|th) Sep (\d+)(am|pm) - (\d+)(am|pm)", col, flags=re.I)
    if not m:
        return None
    _, h1, ampm1, h2, ampm2 = m.groups()

    def to24(h: int, ampm: str) -> int:
        h = int(h)
        if ampm.lower() == "am":
            return 0 if h == 12 else h
        else:
            return 12 if h == 12 else h + 12

    s = to24(int(h1), ampm1) * 60
    e = to24(int(h2), ampm2) * 60
    return s, e


def time_range_to_minutes(start_hm: str, end_hm: str) -> Tuple[int, int]:
    """
    '09:00', '19:00' → (540, 1140)
    """
    def hm_to_min(hm: str) -> int:
        h, m = hm.split(":")
        return int(h) * 60 + int(m)
    return hm_to_min(start_hm), hm_to_min(end_hm)


def overlap(a: Tuple[int, int], b: Tuple[int, int]) -> bool:
    """
    True if ranges a and b overlap by any amount.
    """
    return not (a[1] <= b[0] or b[1] <= a[0])


def safe_int(s, default=999) -> int:
    try:
        return int(str(s).strip())
    except Exception:
        return default


def pref_score(pref_text: str, event_title: str) -> int:
    """
    Crude keyword preference match (0/1/2...).
    """
    prefs = (pref_text or "").lower()
    title = (event_title or "").lower()

    keywords = {
        "volleyball": ["volleyball"],
        "basketball": ["basketball"],
        "soccer": ["soccer", "football"],
        "rugby": ["rugby", "touch"],
        "ultimate": ["ultimate", "frisbee"],
        "squash": ["squash"],
        "badminton": ["badminton"],
        "table tennis": ["table", "tennis"],
        "chess": ["chess"],
        "tchouk": ["tchouk"],
        "bouldering": ["bouldering", "climb"],
        "mind": ["mind", "bridge"],
        "racket": ["badminton", "table", "tennis", "squash"],
    }
    score = 0
    for k, needles in keywords.items():
        if k in prefs and any(n in title for n in needles):
            score += 1
    return score


def expected_photogs_for_event(title: str, explicit: Optional[float]) -> int:
    """
    Finals/Semifinals/Track get 2 by default; else 1.
    Can override with explicit Photogs in events CSV.
    """
    if explicit is not None and not np.isnan(explicit):
        return int(explicit)
    t = (title or "").lower()
    if ("finals" in t) or ("semifinals" in t) or ("track" in t):
        return 2
    return 1


# ---------- Core builder ----------
def build_assignments(
    availability_csv: Path,
    august_csv: Path,
    september_template_csv: Path,
    events_csv: Path,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    # Load data
    avail_df = pd.read_csv(availability_csv)
    aug_df = pd.read_csv(august_csv)
    sep_template = pd.read_csv(september_template_csv)
    events_df = pd.read_csv(events_csv)

    # Identify September slot columns from template
    sep_slot_cols = [c for c in sep_template.columns if re.search(r"\bSep\b", c)]
    if not sep_slot_cols:
        raise ValueError("No September slot columns found in the template.")

    # Precompute slot ranges + day mapping
    slot_ranges = {col: slot_to_range_minutes(col) for col in sep_slot_cols}
    col_day = {col: extract_day_from_col(col) for col in sep_slot_cols}

    # Normalize events df
    # Expect columns: Date, Title, Start, End, Venue, [Photogs]
    if not {"Date", "Title", "Start", "End", "Venue"}.issubset(set(events_df.columns)):
        raise ValueError("events CSV must have columns: Date, Title, Start, End, Venue[, Photogs]")

    events_df["DayNum"] = events_df["Date"].astype(str).str.extract(r"(\d{1,2})(?:st|nd|rd|th)\s*Sep", expand=False).astype(int)
    events_df["EvRange"] = events_df.apply(lambda r: time_range_to_minutes(str(r["Start"]), str(r["End"])), axis=1)
    events_df["PhotogsReq"] = events_df["Photogs"].apply(lambda x: x if "Photogs" in events_df.columns else np.nan) if "Photogs" in events_df.columns else np.nan

    # Map events to slots (overlap by time & same day)
    events_by_slot: Dict[str, List[Tuple[str, str, int]]] = {col: [] for col in sep_slot_cols}
    for _, ev in events_df.iterrows():
        for col in sep_slot_cols:
            if col_day[col] != int(ev["DayNum"]):
                continue
            sr = slot_ranges[col]
            if sr and overlap(ev["EvRange"], sr):
                need = expected_photogs_for_event(ev["Title"], ev["PhotogsReq"])
                events_by_slot[col].append((ev["Title"], ev["Venue"], need))

    # Merge IC and Preferences from August into September frame
    out_df = sep_template.copy()
    ic_map = dict(zip(aug_df["Name"].astype(str).str.strip(), aug_df["IC"]))
    aug_prefs_map = dict(zip(aug_df["Name"].astype(str).str.strip(), aug_df.get("Preferences", pd.Series([np.nan]*len(aug_df)))))

    out_df["IC"] = out_df.apply(lambda r: ic_map.get(str(r["Name"]).strip(), r.get("IC", np.nan)), axis=1)
    # If Sep template already has Preferences, keep; else fill from August
    if "Preferences" in out_df.columns:
        out_df["Preferences"] = out_df["Preferences"].where(out_df["Preferences"].notna(),
                                                            out_df["Name"].map(aug_prefs_map))
    else:
        out_df.insert(out_df.columns.get_loc("Shift Counter Present")+1, "Preferences",
                      out_df["Name"].map(aug_prefs_map))

    # Availability: build name → slots, multi_ok, max_shifts, preferences_from_form
    avail_map: Dict[str, set] = {}
    multi_ok: Dict[str, bool] = {}
    max_shifts_form: Dict[str, int] = {}
    prefs_form: Dict[str, str] = {}

    for _, row in avail_df.iterrows():
        name = str(row["Your Name?"]).strip()
        sept_list = str(row.get("September Shifts Available (Select all that applies)", "")).split(",")
        slots = {normalize_slot_label(x) for x in sept_list if str(x).strip()}
        avail_map[name] = slots
        multi_ok[name] = str(row.get("Are you comfortable with having multiple shifts in a day?", "")).strip().lower().startswith("y")
        max_shifts_form[name] = safe_int(row.get("What is the highest number of shifts you would like for IFG", 999), default=999)
        prefs_form[name] = row.get("Any preferences in terms of type of sport / event (Not Guaranteed, NA if none)", np.nan)

    # Fill Preferences from form if missing
    out_df["Preferences"] = out_df["Preferences"].where(out_df["Preferences"].notna(),
                                                        out_df["Name"].map(prefs_form))

    # Per-day cap (1 if not multi_ok; else 2)
    per_day_cap = {name: (2 if multi_ok.get(name, False) else 1) for name in out_df["Name"]}

    # Available-by-slot (exact header match)
    available_by_slot: Dict[str, List[str]] = {}
    for col in sep_slot_cols:
        available_by_slot[col] = []
        for name in out_df["Name"].astype(str):
            if col in avail_map.get(name, set()):
                available_by_slot[col].append(name)

    # Difficulty rank: expected demand / available
    slot_expected = {slot: sum(need for _, _, need in events_by_slot[slot]) for slot in sep_slot_cols}
    slot_available = {slot: len(available_by_slot[slot]) for slot in sep_slot_cols}
    # tie-break by day then by slot start
    slot_start = {slot: (slot_ranges[slot][0] if slot_ranges[slot] else 0) for slot in sep_slot_cols}
    slot_order = sorted(
        sep_slot_cols,
        key=lambda s: (
            -(slot_expected[s] / max(1, slot_available[s])),
            extract_day_from_col(s) or 0,
            slot_start[s],
        )
    )

    # Assignment state
    total_assigned = Counter()
    assigned_per_day = defaultdict(lambda: Counter())

    # Greedy picker
    def pick_for_event(slot: str, title: str, need: int) -> List[str]:
        day = extract_day_from_col(slot)
        candidates = available_by_slot.get(slot, [])
        scored = []
        for name in candidates:
            # already assigned to this slot?
            if pd.notna(out_df.loc[out_df["Name"] == name, slot]).any():
                continue
            # per-day cap
            if assigned_per_day[name][day] >= per_day_cap.get(name, 1):
                continue
            # total cap (from form; if missing, 999)
            if total_assigned[name] >= max_shifts_form.get(name, 999):
                continue
            # preference score
            ps = pref_score(str(out_df.loc[out_df["Name"] == name, "Preferences"].values[0]), title)
            scored.append((( -total_assigned[name],  # fewer assigned is better
                             -ps                    # higher pref → earlier (negate for sort)
                           ),
                           name))
        # sort by total assigned asc, then pref desc
        scored.sort(key=lambda x: (x[0][0], x[0][1], x[1]))
        return [name for _, name in scored[:need]]

    # Clear assignment cells
    for col in sep_slot_cols:
        out_df[col] = np.nan

    # Assign, slot by slot, event by event
    for slot in slot_order:
        for (title, venue, need) in events_by_slot[slot]:
            picks = pick_for_event(slot, title, need)
            for nm in picks:
                out_df.loc[out_df["Name"] == nm, slot] = title
                total_assigned[nm] += 1
                assigned_per_day[nm][extract_day_from_col(slot)] += 1

    # Shift counter
    out_df["Shift Counter Present"] = out_df[sep_slot_cols].notna().sum(axis=1).astype(int)

    # Coverage summary
    cov_rows = []
    for slot, evs in events_by_slot.items():
        expected = sum(need for _, _, need in evs)
        assigned = out_df[slot].notna().sum()
        cov_rows.append({"slot": slot, "events": len(evs), "expected_photogs": expected, "assigned": assigned})
    coverage_df = pd.DataFrame(cov_rows).sort_values("slot").reset_index(drop=True)

    return out_df, coverage_df


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--availability", required=True, type=Path)
    ap.add_argument("--august", required=True, type=Path)
    ap.add_argument("--september_template", required=True, type=Path)
    ap.add_argument("--events", required=True, type=Path)
    ap.add_argument("--out_prefix", default="Shift_Allocation_Master-September-FILLED")
    args = ap.parse_args()

    assign_df, coverage_df = build_assignments(
        args.availability, args.august, args.september_template, args.events
    )

    # Save outputs (space-free filenames)
    xlsx_path = Path(f"{args.out_prefix}.xlsx")
    csv_path = Path(f"{args.out_prefix}.csv")

    with pd.ExcelWriter(xlsx_path, engine="xlsxwriter") as writer:
        assign_df.to_excel(writer, index=False, sheet_name="September_Assignments")
        coverage_df.to_excel(writer, index=False, sheet_name="Coverage_Summary")

    assign_df.to_csv(csv_path, index=False)

    print(f"Wrote:\n  {xlsx_path}\n  {csv_path}")


if __name__ == "__main__":
    main()
