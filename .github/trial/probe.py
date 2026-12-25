import json, time, requests, itertools
from urllib.parse import quote, quote_plus
H={"User-Agent":"nhl-model-hobby-project (personal, non-commercial)"}
B="https://api.nhle.com/stats/rest/en/team/summary"
def ask(n,order,space,compact,game="false",season=20262027,sortcols=("teamId",)):
    E="gameTypeId=2 and "+(f"seasonId<={season} and seasonId>={season}" if order=="<= first" else f"seasonId>={season} and seasonId<={season}")
    s=[{"property":c,"direction":"ASC"} for c in sortcols]; S=json.dumps(s,separators=(",",":")) if compact else json.dumps(s)
    f=quote_plus if space=="plus" else (lambda v:quote(v,safe=""))
    u=B+"?"+"&".join(f"{a}={f(str(v))}" for a,v in dict(isAggregate="false",isGame=game,cayenneExp=E,start=0,limit=100,sort=S).items())
    r=requests.get(u,headers=H,timeout=60); b=r.text
    try: j=r.json(); b=f"total={j['total']} rows={len(j['data'])}" if "data" in j else b
    except ValueError: pass
    print(r.status_code,n,order,space,"compact" if compact else "spaced",b[:200],flush=True); time.sleep(1.5)
for o,s,c in itertools.product(("<= first",">= first"),("%20","plus"),(True,False)): ask("season",o,s,c)
for s,c in itertools.product(("%20","plus"),(True,False)): ask("games","<= first",s,c,"true",20262027,("gameId","teamId"))
ask("games 2005","<= first","plus",False,"true",20052006,("gameId","teamId"))
