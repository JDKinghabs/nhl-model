"""
build_zone_now.py  -  this season's zone time and scoring chances only (the daily run on GitHub)
================================================================================================
WHAT IT DOES:
    Builds the "This season" table of the Zone time and chances page. It uses the same counting as the full study
    (build_zone_chances.py) but skips the study's tests on past seasons, which need the MoneyPuck files.

WHAT YOU SHOULD SEE:
    A short table, and the file  outputs/zone_chances.xlsx  with one sheet.
    Do not run this on the computer that holds the full study: it would replace the study's workbook, so it refuses to.

DATA CREDIT:
    Data is (c) NHL and NHL EDGE, used here for personal, non-commercial purposes.
"""

import sqlite3
import sys

import pandas as pd

import build_breakout_index as bi
import build_zone_chances as zc


def main():
    sys.stdout.reconfigure(errors="replace")
    if zc.OUTPUT_FILE.exists() and "Verdict" in pd.ExcelFile(zc.OUTPUT_FILE).sheet_names:
        print("outputs/zone_chances.xlsx holds the full study. Not replacing it; run  python scripts/build_zone_chances.py  instead.")
        return 1
    pbp = sqlite3.connect(f"file:{bi.PBP_DB}?mode=ro", uri=True)
    nhl = sqlite3.connect(bi.NHL_DB)
    rows, current = zc.load_rows(pbp, nhl)
    rows = rows[rows["season_id"] == current]
    compare = bi.comparison_numbers(nhl, [current])[["season_id", "team_id", "team", "pts_pct", "outcome"]]
    # The zone shares come from NHL EDGE, so the choice of play-by-play estimate ("fwd60") does not affect this table
    real = zc.team_numbers(rows, "fwd60", edge=zc.load_edge()).merge(compare, on=["season_id", "team_id"], how="left")
    table = zc.tables_for(real, current)
    dates = pd.read_sql_query("SELECT game_id, game_date FROM games WHERE season_id = ?", nhl, params=[current])
    through = dates[dates["game_id"].isin(rows["game_id"])]["game_date"].max()
    note = f"Season {zc.season_label(current)}: games through {through}. Zone time from NHL EDGE. Early in a season these numbers are noisy."

    zc.OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(zc.OUTPUT_FILE, engine="openpyxl") as writer:
        table.to_excel(writer, sheet_name="This season", index=False, startrow=1)
        writer.sheets["This season"].cell(row=1, column=1, value=note)
    print(note)
    print(table.head(5).to_string(index=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
