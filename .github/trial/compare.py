"""Trial only: rebuild the pages as of the last date the PC published (Dec 6) and compare with what it published."""
import re, shutil, sqlite3, subprocess, sys
from pathlib import Path
import pandas as pd
AS_OF, SEASON = "2026-12-06", 20262027
src, dst = Path.cwd(), Path("/tmp/asof")
shutil.copytree(src, dst, ignore=shutil.ignore_patterns(".git"), dirs_exist_ok=True)
n = sqlite3.connect(dst / "data/nhl.db"); p = sqlite3.connect(dst / "data/pbp.db")
late = [r[0] for r in n.execute("SELECT game_id FROM games WHERE season_id=? AND game_date>?", (SEASON, AS_OF))]
n.execute("DELETE FROM games WHERE season_id=? AND game_date>?", (SEASON, AS_OF)); n.execute("DELETE FROM team_games WHERE season_id=? AND game_date>?", (SEASON, AS_OF)); n.commit(); n.close()
p.executemany("DELETE FROM pbp_games WHERE game_id=?", [(g,) for g in late]); p.commit(); p.close()
print(len(late), "later games left out")
sys.path.insert(0, str(dst / "scripts"))
import cloud_update as c
assert c.PROJECT == dst, c.PROJECT
c.build()
def tables(text):
    out = {}
    for i, t in enumerate(re.findall(r"<table.*?</table>", text, re.S)):
        rows = re.findall(r"<tr data-conf.*?</tr>", t, re.S)
        if len(rows) != 32: continue
        heads = re.findall(r"<button[^>]*>(.*?)</button>", t, re.S)
        d = pd.DataFrame([re.findall(r'<td[^>]*data-v="([^"]*)"', r) for r in rows])
        d.columns = heads[:d.shape[1]] + [f"c{k}" for k in range(len(heads), d.shape[1])]
        out[i] = d.set_index("Team")
    return out
for name in ("contender-fit.html", "breakouts.html", "goaltending.html", "zone-chances.html"):
    old = subprocess.run(["git", "show", f"origin/main:docs/{name}"], capture_output=True, text=True, check=True).stdout
    a, b = tables(old), tables((dst / "docs" / name).read_text())
    print("\n#####", name, "| study tables:", "same" if re.sub(r"(?s)<tbody>.*?</tbody>|Page built[^<]*", "", old) == re.sub(r"(?s)<tbody>.*?</tbody>|Page built[^<]*", "", (dst / "docs" / name).read_text()) else "text differs")
    import difflib
    strip = lambda s: re.sub(r"(?s)<tbody>.*?</tbody>", "", s).splitlines()
    for l in list(difflib.unified_diff(strip(old), strip((dst / "docs" / name).read_text()), lineterm="", n=0))[2:24]: print("TEXT", l[:330])
    miss = [i for i in a if i not in b]; print("COMPARE tables", len(a), "old", len(b), "new, missing", miss)
    for i in a:
        for col in a[i].columns:
            x, y = pd.to_numeric(a[i][col], errors="coerce"), pd.to_numeric(b[i][col], errors="coerce").reindex(a[i].index)
            if x.notna().sum() < 30: continue
            worst = (x - y).abs().sort_values(ascending=False).index[:2]
            if (x - y).abs().max() > 0: print("   worst", col, [(w, x[w], y[w]) for w in worst])
            print(f"COMPARE table {i} {col:<12} max diff {(x - y).abs().max():.3f}  typical {(x - y).abs().mean():.3f}  same order {x.rank().corr(y.rank()) if x.nunique() > 1 else float('nan'):.3f}")
