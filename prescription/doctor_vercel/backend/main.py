from __future__ import annotations
import io, re, datetime as dt
from typing import Optional
import numpy as np
import pandas as pd
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse

app = FastAPI(title="Doctor Explorer API", version="1.0.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

EXPL_METHODS={"Web":"Web","PhoneConfirm":"Phone confirmation","Walking":"Walk-in","Webex":"Webex","Manual":"Other (Manual)"}
EXPL_STATUS={"A":"Active","CancelByHos":"Hospital cancelled","Notcome":"Patient not attended","RefundByHos":"Hospital refunded","WebCancel":"Web cancelled","PatientReturn":"Patient return"}
L_COLS=["Appointment Date","Hospital","Channel Type","Patient Name","Doctor Code","Doctor Name","Specialization","Status","TXN Date","Hospital Reference","ECH Reference","Booking Charge","Doctor Fee Cancel","Hospital Fee Cancel","Doctor Fee All","Hospital Fee All","Doctor Fee Refund","Hospital Fee Refund","TXN Confirmed User","Cancel Date","Refund Date","Cancel User","Refund User","Total","Report Type"]
L_TYPES={"Transaction","Cancellation","Refund"}; L_STATUS={"A","Active","CancelByHos","RefundByHos","Notcome","WebCancel","PatientReturn"}
SUMCOLS=["book","act","can","ref","gh","ch","rh","gd","cd","rd"]

def expl_doctor(name):
    s=str(name).upper().strip()
    if s in ("","NAN","NONE","(BLANK)"): return "(blank)"
    prefix="Dr."; m=re.match(r"^(PROF|DR\(MRS\)|DR\(MS\)|DR)\.?\s+",s)
    if m: prefix="Prof." if m[1]=="PROF" else "Dr."; s=s[m.end():]
    def fix(w):
        if re.fullmatch(r"[A-Z](?:\.[A-Z])+\.?",w): return w if w.endswith(".") else w+"."
        if re.fullmatch(r"[A-Z]\.?",w): return w
        return w.capitalize()
    return f"{prefix} "+" ".join(fix(w) for w in s.split())

def expl_spec(s):
    s=" ".join(str(s).split())
    if s.upper() in ("","NAN","NONE","(BLANK)"): return "(blank)"
    return " ".join({"Ent":"ENT"}.get(w,w.lower() if w in {"And","Of"} else w) for w in s.title().split())

def l_date(v):
    if v is None or pd.isna(v): return pd.NaT
    if hasattr(v,"year"): return pd.Timestamp(v).normalize()
    if isinstance(v,(int,float,np.integer,np.floating)) and 30000<v<60000: return pd.Timestamp("1899-12-30")+pd.Timedelta(days=int(v))
    t=str(v).strip(); m=re.fullmatch(r"(\d{1,2})/(\d{1,2})/(\d{4})",t)
    if m: return pd.Timestamp(int(m[3]),int(m[2]),int(m[1]))
    m=re.match(r"(\d{4})-(\d{2})-(\d{2})",t)
    if m: return pd.Timestamp(int(m[1]),int(m[2]),int(m[3]))
    return pd.NaT

def load_records_df(blob):
    names=pd.ExcelFile(io.BytesIO(blob)).sheet_names; sheet="All" if "All" in names else names[0]
    raw=pd.read_excel(io.BytesIO(blob),sheet_name=sheet); vals,nc=raw.values,raw.shape[1]
    get=lambda r,i:r[i] if i<nc else np.nan; rows=[]
    for r in vals:
        sh=(get(r,27) in L_TYPES) or (get(r,8) in L_STATUS and get(r,7) not in L_STATUS)
        if sh: rows.append((list(r[:4])+list(r[5:20])+[get(r,20),get(r,21),get(r,22),get(r,23),get(r,26),get(r,27)])[:25])
        else: rows.append(list(r[:25]))
    df=pd.DataFrame(rows,columns=L_COLS); df["record_type"]=df["Report Type"].replace({"Cansellation":"Cancellation"})
    df=df[df.record_type.isin(L_TYPES)].copy()
    for c,new in [("Appointment Date","appt_date"),("Cancel Date","cancel_date"),("Refund Date","refund_date")]: df[new]=df[c].map(l_date)
    for c in ["Booking Charge","Doctor Fee Cancel","Hospital Fee Cancel","Doctor Fee All","Hospital Fee All","Doctor Fee Refund","Hospital Fee Refund","Total"]: df[c]=pd.to_numeric(df[c],errors="coerce")
    for c in ["Hospital","Channel Type","Doctor Name","Specialization","Status"]: df[c]=df[c].astype("object").where(df[c].notna(),None)
    df["Status"]=df["Status"].replace({"Active":"A"})
    return df.reset_index(drop=True),sheet

def load_events(blob):
    df,_=load_records_df(blob); df["Hospital"]=df.Hospital.astype(str).str.strip()
    t=df.record_type.map({"Transaction":0,"Cancellation":1,"Refund":2}).astype(int)
    ev=pd.to_datetime(df.appt_date.where(t==0,df.cancel_date.where(t==1,df.refund_date)))
    dropped={k:int(((t==v)&ev.isna()).sum()) for k,v in {"Transaction":0,"Cancellation":1,"Refund":2}.items()}
    keep=ev.notna(); df,t,ev=df[keep],t[keep],ev[keep].dt.normalize(); tv=t.values
    def num(c): return pd.to_numeric(df[c],errors="coerce").fillna(0)
    hf=np.select([tv==0,tv==1,tv==2],[num("Hospital Fee All"),num("Hospital Fee Cancel").abs(),num("Hospital Fee Refund").abs()])
    cf=np.select([tv==0,tv==1,tv==2],[num("Doctor Fee All"),num("Doctor Fee Cancel").abs(),num("Doctor Fee Refund").abs()])
    raw_doc=df["Doctor Name"].astype(str).str.strip().str.replace(r"\s+"," ",regex=True); raw_doc=raw_doc.where(~raw_doc.str.upper().isin(["","NAN","NONE"]),"(blank)")
    dmap={n:expl_doctor(n) for n in raw_doc.unique()}; ch=df["Channel Type"].astype(str).str.strip().where(df["Channel Type"].notna(),"(blank)"); st_raw=df.Status.astype(str).str.strip().where(df.Status.notna(),"(blank)")
    out=pd.DataFrame({"date":ev.values,"t":tv,"hospital":df.Hospital.values,"doctor":raw_doc.map(dmap).values,"spec":df.Specialization.map(expl_spec).values,"code":df["Doctor Code"].astype(str).values,"channel":ch.map(lambda v:EXPL_METHODS.get(v,v)).values,"status":st_raw.map(lambda v:EXPL_STATUS.get(v,v)).values})
    out["book"]=(tv==0).astype(int); out["act"]=((tv==0)&(st_raw.values=="A")).astype(int); out["can"]=(tv==1).astype(int); out["ref"]=(tv==2).astype(int)
    for name,k,arr in [("gh",0,hf),("ch",1,hf),("rh",2,hf),("gd",0,cf),("cd",1,cf),("rd",2,cf)]: out[name]=np.where(tv==k,arr,0)
    info=out.groupby("doctor").agg(spec=("spec",lambda s:s.value_counts().index[0]),code=("code",lambda s:", ".join(pd.unique(s)[:3])))
    out["spec"]=out.doctor.map(info.spec)
    return out,info,dropped

def add_net(x):
    x=x.copy(); x["net"]=x.book-x.can-x.ref; x["nh"]=x.gh-x.ch-x.rh; x["nd"]=x.gd-x.cd-x.rd; return x

def js(v):
    if isinstance(v,(pd.Timestamp,dt.date,dt.datetime)): return v.strftime("%Y-%m-%d")
    if pd.isna(v): return None
    if isinstance(v,(np.integer,)): return int(v)
    if isinstance(v,(np.floating,)): return float(v)
    return v.item() if isinstance(v,np.generic) else v

def records(df): return [{k:js(v) for k,v in row.items()} for row in df.to_dict("records")]
def money(x): return float(x or 0)

@app.get("/api/health")
def health(): return {"ok":True,"service":"Doctor Explorer API"}

@app.post("/api/analyze")
async def analyze(file: UploadFile=File(...), hospital: str=Form("All locations"), period: str=Form("Full period"), start: str=Form(""), end: str=Form(""), speciality: str=Form("All specialities"), doctor: str=Form("All doctors"), search: str=Form(""), sort: str=Form("Active bookings"), min_bookings: int=Form(0), compare: str=Form("")):
    blob=await file.read()
    try: ev,info,dropped=load_events(blob)
    except Exception as e: raise HTTPException(400,f"Could not read workbook: {e}")
    hospitals=sorted(ev.hospital.unique().tolist()); sh=ev if hospital=="All locations" else ev[ev.hospital==hospital]
    if sh.empty: raise HTTPException(400,"No records for this hospital")
    dmin,dmax=sh.date.min(),sh.date.max(); book_dates=sh.loc[sh.t==0,"date"]; dday=book_dates.max() if len(book_dates) else dmax
    if period=="Day": d0=d1=pd.Timestamp(start) if start else dday
    elif period=="Last 7 days": d1=dday; d0=max(dmin,d1-pd.Timedelta(days=6))
    elif period=="Custom range": d0=pd.Timestamp(start) if start else max(dmin,dday-pd.Timedelta(days=6)); d1=pd.Timestamp(end) if end else dday
    else: d0,d1=dmin,dmax
    d0=max(dmin,min(d0,dmax)); d1=max(d0,min(d1,dmax))
    spec_opts=sorted(sh.spec.unique().tolist()); scope=sh if speciality=="All specialities" else sh[sh.spec==speciality]
    if doctor!="All doctors": scope=scope[scope.doctor==doctor]
    inr=scope[(scope.date>=d0)&(scope.date<=d1)]; prev_days=(d1-d0).days+1; p0=d0-pd.Timedelta(days=prev_days); p1=d0-pd.Timedelta(days=1)
    def totals(df):
        x=df[SUMCOLS].sum(); z={k:float(x[k]) for k in SUMCOLS}; z.update(net=z["book"]-z["can"]-z["ref"],nh=z["gh"]-z["ch"]-z["rh"],nd=z["gd"]-z["cd"]-z["rd"],doctors=int(df.code.astype(str).str.strip().nunique())); return z
    tot=totals(inr); prev=totals(scope[(scope.date>=p0)&(scope.date<=p1)]) if period!="Full period" and p0>=dmin else None
    daily=add_net(scope.groupby("date")[SUMCOLS].sum().reindex(pd.date_range(dmin,dmax,freq="D"),fill_value=0))
    bydoc=add_net(inr.groupby("doctor")[SUMCOLS].sum()).join(info)
    if len(bydoc):
        bydoc["rate"]=np.where(bydoc.book>0,bydoc.can/bydoc.book*100,np.nan); bydoc["share"]=np.where(tot["net"]>0,bydoc.act/tot["net"]*100,np.nan)
        docs=bydoc.reset_index(); docs["rate"]=docs.rate.replace({np.nan:None}); docs["share"]=docs.share.replace({np.nan:None})
        sort_map={"Active bookings":"act","Total bookings":"book","Cancellations":"can","Refunds":"ref","Net hospital fee":"nh","Net consultant fee":"nd","Cancel rate %":"rate","Name (A–Z)":"doctor"}; sk=sort_map.get(sort,"act")
        docs=docs.sort_values(sk,ascending=(sk=="doctor"),na_position="last")
        if search.strip():
            q=search.lower().split(); hay=(docs.doctor+" "+docs.spec+" "+docs.code).str.lower();
            for tok in q: docs=docs[hay.loc[docs.index].str.contains(tok,regex=False)]
        docs=docs[docs.book>=min_bookings]
    else: docs=pd.DataFrame()
    sp=add_net((sh[(sh.date>=d0)&(sh.date<=d1)]).groupby("spec")[SUMCOLS].sum())
    if len(sp): sp["doctors"]=sh[(sh.date>=d0)&(sh.date<=d1)].assign(code=lambda x:x.code.astype(str).str.strip()).groupby("spec").code.nunique(); sp=sp.reset_index().sort_values("act",ascending=False)
    channel=inr[inr.t==0].channel.value_counts().rename_axis("channel").reset_index(name="bookings")
    status=inr[inr.t==0].status.value_counts().rename_axis("status").reset_index(name="bookings")
    drows=daily.loc[d0:d1].reset_index(names="date"); drows["date"]=drows.date.dt.strftime("%Y-%m-%d")
    profile=None
    if doctor!="All doctors" and doctor in bydoc.index:
        dd=scope[scope.doctor==doctor]; profdaily=add_net(dd.groupby("date")[SUMCOLS].sum().reindex(pd.date_range(dmin,dmax,freq="D"),fill_value=0)); profdaily=profdaily.loc[d0:d1].reset_index(names="date"); profdaily["date"]=profdaily.date.dt.strftime("%Y-%m-%d")
        profile={"doctor":doctor,"speciality":info.loc[doctor,"spec"],"code":info.loc[doctor,"code"],"metrics":{k:js(v) for k,v in bydoc.loc[doctor].items() if k in [*SUMCOLS,"net","nh","nd","rate","share"]},"daily":records(profdaily),"channels":records(inr[(inr.doctor==doctor)&(inr.t==0)].channel.value_counts().rename_axis("channel").reset_index(name="bookings")),"statuses":records(inr[(inr.doctor==doctor)&(inr.t==0)].status.value_counts().rename_axis("status").reset_index(name="bookings"))}
    compare_names=[x.strip() for x in compare.split("||") if x.strip()]; compare_data=[]
    for nm in compare_names[:4]:
        if nm in bydoc.index: compare_data.append({"doctor":nm,**{k:js(bydoc.loc[nm,k]) for k in ["book","act","can","ref","net","nh","nd"]},"spec":bydoc.loc[nm,"spec"]})
    insight=[]
    if len(bydoc) and bydoc.act.max()>0:
        leader=bydoc.sort_values("act",ascending=False).iloc[0]; insight.append(f"{bydoc.sort_values('act',ascending=False).index[0]} leads with {int(leader.act):,} active bookings.")
    if d1>d0 and len(daily.loc[d0:d1]) and daily.loc[d0:d1].act.max()>0:
        bd=daily.loc[d0:d1].act.idxmax(); insight.append(f"Busiest day: {bd:%d %b %Y} ({int(daily.loc[bd,'act']):,} active bookings).")
    cand=bydoc[bydoc.book>=20].copy() if len(bydoc) else bydoc
    if len(cand):
        cand["rate"]=cand.can/cand.book*100; w=cand.sort_values("rate",ascending=False).iloc[0]
        if w.rate>0: insight.append(f"Highest cancellation rate among doctors with 20+ bookings: {w.name} ({w.rate:.1f}%).")
    if len(sp) and sp.act.max()>0: insight.append(f"Top speciality: {sp.iloc[0].spec} ({int(sp.iloc[0].act):,} active bookings).")
    # Complete export tables
    doctors_export=[]
    if len(docs):
        for _,r in docs.iterrows(): doctors_export.append({"Doctor":r.doctor,"Speciality":r.spec,"Code":r.code,"Bookings":js(r.book),"Active":js(r.act),"Cancel":js(r.can),"Refund":js(r.ref),"Cancel rate %":js(r.rate),"Net":js(r.net),"Gross hospital fee":js(r.gh),"Net hospital fee":js(r.nh),"Net consultant fee":js(r.nd),"Share of net %":js(r.share)})
    return {"hospital_options":["All locations"]+hospitals,"speciality_options":["All specialities"]+spec_opts,"doctor_options":["All doctors"]+sorted(scope.doctor.unique().tolist()),"selected":{"hospital":hospital,"period":period,"start":d0.strftime('%Y-%m-%d'),"end":d1.strftime('%Y-%m-%d'),"speciality":speciality,"doctor":doctor},"date_bounds":{"min":dmin.strftime('%Y-%m-%d'),"max":dmax.strftime('%Y-%m-%d')},"totals":tot,"previous":prev,"doctors":records(docs) if len(docs) else [],"specialities":records(sp) if len(sp) else [],"daily":records(drows),"channels":records(channel),"statuses":records(status),"profile":profile,"compare":compare_data,"insights":insight,"dropped":dropped,"records_in_view":len(scope),"active_days":int(((daily.loc[d0:d1].book+daily.loc[d0:d1].can+daily.loc[d0:d1].ref)>0).sum()),"doctors_export":doctors_export}

@app.post("/api/export")
async def export(file: UploadFile=File(...), hospital: str=Form("All locations"), period: str=Form("Full period"), start: str=Form(""), end: str=Form("")):
    # Use same analysis pipeline for consistent selected period; produce workbook sheets.
    payload=await analyze(file,hospital,period,start,end,"All specialities","All doctors","","Active bookings",0,"")
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        pd.DataFrame(payload["doctors_export"]).to_excel(writer,index=False,sheet_name="Doctors")
        pd.DataFrame(payload["specialities"]).to_excel(writer,index=False,sheet_name="Specialities")
        pd.DataFrame(payload["daily"]).to_excel(writer,index=False,sheet_name="Daily")
    output.seek(0)
    return StreamingResponse(output,media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",headers={"Content-Disposition":"attachment; filename=doctor_explorer_report.xlsx"})
