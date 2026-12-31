"""
cloud_update.py  -  the daily update, run by GitHub instead of a computer at home
=================================================================================
WHAT IT DOES:
    GitHub starts this every morning (see .github/workflows/daily-update.yml). It downloads the new NHL data, rebuilds the
    numbers that change every day and writes the pages in docs/. The workflow then publishes them.

    It uses NHL data only. The study parts of the pages (which need the MoneyPuck files and the study workbooks) are left
    exactly as they were published. To change those, run the study on your own computer as before.

    The downloaded data is kept between runs in GitHub's cache. If the cache is ever lost, the next run downloads everything
    again (a few hours) and carries on by itself.

SAFETY RULE:
    If a step fails, or a check at the end finds missing teams, seasons or games, it stops and nothing is published.

HOW TO RUN IT BY HAND:
    On GitHub: Actions > Daily update > Run workflow.
"""

import argparse
import os
import re
import sqlite3
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import pandas as pd

PROJECT = Path(__file__).resolve().parent.parent
DATA, DOCS = PROJECT / "data", PROJECT / "docs"
FIRST_PBP_SEASON = 20212022        # our expected-goals model is fitted on 2021-22 and later, so older play-by-play is not needed
FIRST_YEAR, EDGE_FIRST_YEAR = 2005, 2021
MIN_COVERAGE = 0.98                # share of a season's games that must have play-by-play

NOW = datetime.now()
THIS_YEAR = NOW.year if NOW.month >= 9 else NOW.year - 1
CURRENT = int(f"{THIS_YEAR}{THIS_YEAR + 1}")


class NotReady(Exception):
    """Nothing is wrong, but there is nothing to publish yet (first download still going, or the season has barely started)."""


def season_id(year):
    return int(f"{year}{year + 1}")


def run(script, *args, tries=1):
    """Run one of the project's scripts and show what it prints. Stops everything if it keeps failing."""
    for attempt in range(1, tries + 1):
        print(f"\n::group::{script} {' '.join(args)}", flush=True)
        started = time.time()
        code = subprocess.run([sys.executable, "-u", str(PROJECT / "scripts" / script), *args], cwd=PROJECT).returncode
        print("::endgroup::", flush=True)
        print(f"{script}: {'done' if code == 0 else f'FAILED (exit code {code})'} in {time.time() - started:.0f} s", flush=True)
        if code == 0:
            return
        if attempt < tries:
            time.sleep(60)
    raise RuntimeError(f"{script} failed")


def pull_until_complete(script, problems, tries=3):
    """The download scripts report success even when one table did not arrive, so check, and ask again for what is missing."""
    for _ in range(tries):
        run(script)
        missing = problems()
        if not missing:
            return
        print(f"Still missing after {script}: {'; '.join(missing[:5])}")
        time.sleep(60)
    raise RuntimeError(f"{script}: still missing {len(missing)} table(s), for example {missing[0]}")


# ----------------------------------------------------------------------------
# Did every download arrive?
# ----------------------------------------------------------------------------
def missing_reports(folder, module, playoffs_now):
    log = pd.read_csv(DATA / "nhl" / folder / "pull_log.csv")
    today = NOW.strftime("%Y-%m-%d")
    have = {(int(r.season_id), r.report, int(r.game_type)): r for r in log.itertuples()}
    out = []
    for report in __import__(module).REPORTS:
        for year in range(FIRST_YEAR, THIS_YEAR + 1):
            for game_type in (2, 3):
                if year == THIS_YEAR and game_type == 3 and not playoffs_now:
                    continue
                r = have.get((season_id(year), report, game_type))
                if r is None:
                    out.append(f"{report} {year} type {game_type}")
                elif year == THIS_YEAR and str(r.pulled_at)[:10] < today:
                    out.append(f"today's {report} type {game_type}")
                elif game_type == 2 and r.rows == 0:
                    out.append(f"{report} {year} came back empty")
    return out


def missing_zone_time():
    log = pd.read_csv(DATA / "nhl" / "edge" / "zone_time_log.csv")
    log = log[log["game_type"] == 2].set_index("season_id")
    return [f"zone time {year}" for year in range(EDGE_FIRST_YEAR, THIS_YEAR + 1)
            if season_id(year) not in log.index or int(log.loc[season_id(year), "teams_with_data"]) < 32]


def play_by_play_coverage():
    nhl, pbp = sqlite3.connect(DATA / "nhl.db"), sqlite3.connect(DATA / "pbp.db")
    played = pd.read_sql_query("SELECT season_id, COUNT(*) AS n FROM games WHERE game_type = 2 AND season_id >= ? GROUP BY season_id", nhl,
                               params=[FIRST_PBP_SEASON]).set_index("season_id")["n"]
    saved = pd.read_sql_query("SELECT season_id, COUNT(*) AS n FROM pbp_games WHERE game_type = 2 AND status = 'ok' GROUP BY season_id", pbp).set_index("season_id")["n"]
    nhl.close(), pbp.close()
    return (saved.reindex(played.index).fillna(0) / played), played


# ----------------------------------------------------------------------------
# The database without the MoneyPuck files
# ----------------------------------------------------------------------------
def add_empty_moneypuck_tables():
    """
    Some scripts look up MoneyPuck's ice time and expected goals, and fall back on our own count when a game is not there.
    Give them tables that hold no real game (one placeholder row, so the columns are read as numbers).
    """
    connection = sqlite3.connect(DATA / "nhl.db")
    row = {"season_id": -1, "game_id": -1, "team_id": -1, "playoffGame": 0, "situation": "5on5", "iceTime": 1.0,
           "xGoalsFor": 1.0, "xGoalsAgainst": 1.0, "goalsAgainst": 1.0}
    for name in ("mp_team_games", "mp_team_seasons"):
        pd.DataFrame([row]).to_sql(name, connection, index=False, if_exists="replace")
    connection.commit()
    connection.close()


# ----------------------------------------------------------------------------
# Checks before anything is published
# ----------------------------------------------------------------------------
def check_data():
    problems = []
    standings = pd.read_csv(DATA / "standings.csv")
    connection = sqlite3.connect(DATA / "nhl.db")
    seasons = pd.read_sql_query("SELECT season_id, COUNT(*) AS teams, SUM(champion) AS champions FROM team_seasons GROUP BY season_id", connection).set_index("season_id")
    team_rows = pd.read_sql_query("SELECT COUNT(*) AS n FROM team_games WHERE game_type = 2 AND season_id = ?", connection, params=[CURRENT])["n"][0]
    connection.close()
    if len(standings) != 32:
        problems.append(f"the standings have {len(standings)} teams")
    for year in range(FIRST_YEAR, THIS_YEAR + 1):
        s = season_id(year)
        if s not in seasons.index or seasons.loc[s, "teams"] < 30:
            problems.append(f"season {s} is missing teams")
        elif year < THIS_YEAR and seasons.loc[s, "champions"] != 1:
            problems.append(f"season {s} has no champion")
    behind = int(standings["gp"].sum()) - int(team_rows)
    if abs(behind) > 32:                                       # a whole night of games: the two NHL sources are allowed to be that far apart
        problems.append(f"the game results and the standings are {behind} team-games apart")
    coverage, _ = play_by_play_coverage()
    for s, share in coverage.items():
        if share < MIN_COVERAGE:
            problems.append(f"play-by-play for {s} is {share:.1%} complete")
    return problems


def check_pages():
    problems = []
    tables = {"index.html": 1, "contender-fit.html": 1, "goaltending.html": 1, "breakouts.html": 4, "zone-chances.html": 2}
    for name, expected in tables.items():
        text = (DOCS / name).read_text(encoding="utf-8")
        full = sum(1 for body in re.findall(r"<tbody>(.*?)</tbody>", text, re.S) if len(re.findall(r'<tr data-conf="(?:Eastern|Western)"', body)) == 32)
        if full < expected:
            problems.append(f"docs/{name} has {full} full team tables, expected {expected}")
        if re.search(r">\s*[+-]?(?:nan|None|NaT|inf)%?\s*<", text):
            problems.append(f"docs/{name} has an empty number")
        if "the latest games" in text and name != "index.html":
            problems.append(f"docs/{name} does not say how recent it is")
    # Red flags and Slow starters list only some teams (those in a spot / out of one), so check them by date and row count instead
    for name, label in {"red-flags.html": "in a playoff spot", "slow-starters.html": "out of a playoff spot"}.items():
        if not (PROJECT / "outputs" / name.replace("-", "_").replace(".html", ".xlsx")).exists():
            continue                   # its study did not run today (see build()), so the page was left as it was
        text = (DOCS / name).read_text(encoding="utf-8")
        section = text[text.find("<h2>Right now <span"):text.find("<h2>What we found</h2>")]
        teams = len(re.findall(r'<tr data-conf="(?:Eastern|Western)"', section))
        if not 8 <= teams <= 24:
            problems.append(f"docs/{name} lists {teams} teams {label}, expected about 16")
        if re.search(r">\s*[+-]?(?:nan|None|NaT|inf)%?\s*<", section):
            problems.append(f"docs/{name} has an empty number")
        if "the latest games" in section:
            problems.append(f"docs/{name} does not say how recent it is")
    return problems


def set_output(**values):
    if os.environ.get("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf-8") as f:
            f.writelines(f"{k}={v}\n" for k, v in values.items())


# ----------------------------------------------------------------------------
def download(deadline):
    playoffs_now = 4 <= NOW.month <= 6
    run("pull_schedule_standings.py", tries=3)
    standings = pd.read_csv(DATA / "standings.csv")
    if str(standings["as_of"].max()) < f"{THIS_YEAR}-09-01" or standings["gp"].min() < 3:
        raise NotReady("the new season has not started, or some teams have played fewer than 3 games")
    pull_until_complete("pull_team_season_reports.py", lambda: missing_reports("team_season", "pull_team_season_reports", False))
    pull_until_complete("pull_game_results.py", lambda: missing_reports("team_games", "pull_game_results", playoffs_now))
    run("build_reference_tables.py", tries=3)
    run("build_checkpoints.py", tries=2)
    pull_until_complete("pull_edge_zone_time.py", missing_zone_time)
    run("build_database.py")
    add_empty_moneypuck_tables()
    minutes = max(5, (deadline - time.time()) / 60)
    run("pull_play_by_play.py", "--from-season", str(FIRST_PBP_SEASON), "--regular-only", "--allow-sleep", "--max-minutes", f"{minutes:.0f}")
    coverage, played = play_by_play_coverage()
    if (coverage.drop(CURRENT, errors="ignore") < MIN_COVERAGE).any() or coverage.get(CURRENT, 0) < MIN_COVERAGE:
        raise NotReady(f"the first download is still going: {(coverage * played).sum():,.0f} of {played.sum():,} games are here, and the next run carries on")


def build():
    run("build_contender_fit.py")
    run("build_breakout_now.py")
    run("build_breakout_bei.py")
    run("build_zone_now.py")
    run("build_xg.py")
    run("build_matchups.py")
    for study in ("build_red_flags.py", "build_slow_starters.py"):   # only their "Right now" lists go on the site
        try:
            run(study)
        except RuntimeError:           # a problem here must not hold back the other pages: that page just keeps yesterday's list
            print(f"::warning::{study} failed, so its page keeps its previous 'Right now' list today.")
    run("build_site.py", "--live-only")


def main():
    parser = argparse.ArgumentParser(description="The daily update on GitHub.")
    parser.add_argument("--max-minutes", type=float, default=280, help="time allowed for downloading")
    args = parser.parse_args()
    sys.path.insert(0, str(PROJECT / "scripts"))
    try:
        download(time.time() + args.max_minutes * 60)
        problems = check_data()
        if not problems:
            build()
            problems = check_pages()
    except NotReady as progress:
        print(f"::warning::Nothing was published this time: {progress}.")
        set_output(ready="false")
        return 0
    except RuntimeError as problem:
        problems = [str(problem)]
    if problems:
        print("::error::Nothing was published: " + "; ".join(problems))
        set_output(ready="false")
        return 1
    print("\nAll checks passed. The pages are ready to publish.")
    set_output(ready="true")
    return 0


if __name__ == "__main__":
    sys.exit(main())
