import json, time, requests
from urllib.parse import quote
H={"User-Agent":"nhl-model-hobby-project (personal, non-commercial)"}
B="https://api.nhle.com/stats/rest/en/team/summary"
E="gameTypeId=2 and seasonId=20252026"
S=json.dumps([{"property":"teamId","direction":"ASC"}]); SC=S.replace(" ","")
q=lambda **k:"?"+"&".join(f"{a}={quote(str(v),safe='')}" for a,v in k.items())
def base(**k):
    d=dict(isAggregate="false",isGame="false",cayenneExp=E,start=0,limit=100,sort=S); d.update(k); return {a:v for a,v in d.items() if v is not None}
T={"as the scripts ask (plus signs)":None,"spaces as %20":base(),"compact sort":base(sort=SC),"no sort":base(sort=None),"limit 50":base(limit=50),"limit 25":base(limit=25),
"limit 50 no sort":base(limit=50,sort=None),"limit 50 compact":base(limit=50,sort=SC),"sort by points":base(sort=SC.replace("teamId","points")),"only cayenneExp":dict(cayenneExp=E),
"season range":base(cayenneExp="gameTypeId=2 and seasonId<=20252026 and seasonId>=20252026",sort=SC),"limit -1":base(limit=-1,sort=None),
"no isAggregate/isGame":base(isAggregate=None,isGame=None),"exp order":base(cayenneExp="seasonId=20252026 and gameTypeId=2")}
def show(n,r):
    b=r.text; 
    try: j=r.json(); b=f"total={j.get('total')} rows={len(j.get('data',[]))}" if "data" in j else b
    except ValueError: pass
    print(f"{r.status_code} {n:<34} {b[:300]!r}",flush=True); time.sleep(1.5)
for n,p in T.items():
    show(n, requests.get(B,params=base(),headers=H,timeout=60) if p is None else requests.get(B+q(**p),headers=H,timeout=60))
g=dict(isAggregate="false",isGame="true",cayenneExp=E,start=0)
for lim in (100,50):
  for nm,s in (("gameId+teamId",[{"property":"gameId","direction":"ASC"},{"property":"teamId","direction":"ASC"}]),("gameId",[{"property":"gameId","direction":"ASC"}]),("none",None)):
    d=dict(g,limit=lim); 
    if s: d["sort"]=json.dumps(s,separators=(",",":"))
    show(f"per game, limit {lim}, sort {nm}",requests.get(B+q(**d),headers=H,timeout=60))
show("season list",requests.get("https://api.nhle.com/stats/rest/en/season",headers=H,timeout=60))
