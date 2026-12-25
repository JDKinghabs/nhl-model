"""Trial only: try the steps that need just this season before the long download."""
import sys, sqlite3
sys.path.insert(0, "scripts")
import cloud_update as c
c.run("pull_schedule_standings.py", tries=3)
c.pull_until_complete("pull_team_season_reports.py", lambda: c.missing_reports("team_season", "pull_team_season_reports", False))
c.pull_until_complete("pull_game_results.py", lambda: c.missing_reports("team_games", "pull_game_results", False))
c.run("build_reference_tables.py", tries=3)
c.run("build_checkpoints.py", tries=2)
c.pull_until_complete("pull_edge_zone_time.py", c.missing_zone_time)
c.run("build_database.py")
c.add_empty_moneypuck_tables()
c.run("pull_play_by_play.py", "--season", str(c.CURRENT), "--regular-only", "--allow-sleep")
bad = []
for s in ("build_contender_fit.py", "build_breakout_now.py", "build_zone_now.py", "build_matchups.py"):
    try:
        c.run(s)
    except RuntimeError as e:
        bad.append(str(e))
print("PREFLIGHT:", bad or "all fine")
sys.exit(1 if bad else 0)
