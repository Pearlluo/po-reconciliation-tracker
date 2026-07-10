# Build the comprehensive Finance PO Tracker web app (single HTML, offline)
import json, os, datetime
from collections import defaultdict
sc=os.path.dirname(os.path.abspath(__file__))       # this folder: scripts, data snapshots, keys
outdir=os.path.abspath(os.path.join(sc,'..'))       # Finance folder: merged.parquet input + PO Tracker.html output
def emb(o): return json.dumps(o,ensure_ascii=False).replace("</","<\\/")

JOBS=json.load(open(os.path.join(sc,'all_jobs.json'),encoding='utf-8'))

# ---------- timesheet actuals per job per week (roster fan-out DEDUPED) ----------
def week_end(d):
    return (d+datetime.timedelta(days=(6-d.weekday()))).isoformat()
TS={}
try:
    import pandas as pd
    df=pd.read_parquet(os.path.join(outdir,'Azure Function Data','merged.parquet'))
    df['Date']=pd.to_datetime(df['Date'])
    # DEDUPE the roster fan-out: one (date,emp,shift,hours,project) counted once
    df=df.drop_duplicates(subset=['Date','EmployeeID','Shift','hours','Project'])
    df['pos']=df['RRA_Position'].fillna(df['DayPosition']).fillna('(no position)').astype(str)
    df['pj']=df['Project'].astype(str)
    df['pjn']=df['pj'].str.upper().str.replace(r'[^A-Z0-9]','',regex=True)
    ids=sorted({j['job'] for j in JOBS})
    for jid in ids:
        key=jid.upper().replace('-','').replace(' ','')
        sub=df[df['pjn'].str.contains(key,na=False,regex=False)]
        if not len(sub): continue
        wk=defaultdict(lambda:defaultdict(lambda:{'ds':0.0,'ns':0.0}))
        for _,r in sub.iterrows():
            w=r['Date'].date().isoformat(); pos=r['pos']; h=float(r['hours'] or 0)   # per-DAY, not per-week
            if str(r.get('Shift'))=='NS': wk[w][pos]['ns']+=h
            else: wk[w][pos]['ds']+=h
        TS[jid]={w:[{'pos':p,'ds':round(v['ds'],2),'ns':round(v['ns'],2)} for p,v in sorted(d.items())] for w,d in sorted(wk.items())}
    # ---- extend TS to EVERY job id present in the timesheet (so newly created jobs pick it up) ----
    import re as _re
    seen={k.upper().replace('-','').replace(' ','') for k in TS}
    extra=set()
    for pj in df['pj'].unique():
        m=_re.match(r'^([A-Z]{2,3}-?\d{2,5})\b',str(pj).strip())
        if not m: continue
        jid=m.group(1)
        if _re.match(r'^[A-Z]{2}\d{5}$',jid): jid=jid[:2]+'-'+jid[2:]   # SH25010 -> SH-25010
        if jid.upper().replace('-','') not in seen: extra.add(jid)
    for jid in sorted(extra):
        key=jid.upper().replace('-','')
        sub=df[df['pjn'].str.contains(key,na=False,regex=False)]
        if not len(sub): continue
        wk=defaultdict(lambda:defaultdict(lambda:{'ds':0.0,'ns':0.0}))
        for _,r in sub.iterrows():
            w=r['Date'].date().isoformat(); pos=r['pos']; h=float(r['hours'] or 0)   # per-DAY
            if str(r.get('Shift'))=='NS': wk[w][pos]['ns']+=h
            else: wk[w][pos]['ds']+=h
        TS[jid]={w:[{'pos':p,'ds':round(v['ds'],2),'ns':round(v['ns'],2)} for p,v in sorted(d.items())] for w,d in sorted(wk.items())}
        seen.add(key)
    print('timesheet-mapped jobs:',len(TS),'(incl %d beyond the workbook)'%len(extra))
except Exception as ex:
    print('TS skipped:',ex)

# ---------- ONLINE QUOTE cross refs — ONLY the real quote-calculator data (quotes.json) ----------
# Verified 2026-07-08 against the quote-cache blob container:
# the online quote calculator has exactly 3 jobs saved — JB-10001 (real), JB-10002 (test),
# JB-10003 (empty draft). So the only genuine online quote is JB-10001.
# NOTE: quote_data.json (SharePoint job-register quote_value for ~518 jobs) is deliberately NOT
# used here — those are register metadata, not calculator quotes. Re-enable separately if ever wanted.
CLOUD={}
QNEW={}
TEST_QUOTES={'JB-10002'}
def _num(x):
    try: return float(x)
    except: return 0.0

def gen_quote_lines(p):
    """Rebuild Excel-style PO-tracker lines from a saved online quote payload.
    Validated: JB-10001 reproduces the quote grand total $NNN,NNN.NN exactly."""
    st={s['code']:s for s in p.get('shift_types',[])}
    roles={r['id']:r for r in (p.get('staff_roles') or [])+(p.get('new_roles') or [])}
    agg={}; order=[]
    for rid,days in (p.get('manning') or {}).items():
        r=roles.get(rid)
        if not r: continue
        for d,code in (days or {}).items():
            s=st.get(code)
            if not s or not s.get('hrs'): continue
            k=(r['role'],s['type'])
            if k not in agg: order.append(k)
            agg[k]=agg.get(k,0.0)+float(s['hrs'])*float(r.get('qty') or 1)
    def rate_of(role,typ):
        r=[x for x in roles.values() if x['role']==role][0]
        return float(r.get('dsRate' if typ=='DS' else 'nsRate') or 0)
    day=[];night=[];asset=[]
    for role,typ in order:
        hrs=round(agg[(role,typ)],2); rate=rate_of(role,typ)
        item=role.upper().strip()
        isz=item.startswith('Z.') or item.startswith('Z ')
        if isz: item=item[2:].strip(' .')
        row={'item':item,'rate':round(rate,4),'qhrs':hrs,'qval':round(rate*hrs,2),'invTot':0,'invAmt':0}
        (asset if isz else (night if typ=='NS' else day)).append(row)
    for c in (p.get('other_costs') or []):
        amt=_num(c.get('amount'))
        if not amt: continue
        asset.append({'item':str(c.get('label') or 'OTHER COST').strip().upper(),'rate':round(amt,2),
                      'qhrs':1,'qval':round(amt,2),'invTot':0,'invAmt':0})
    lines=[]
    for pre,arr,desc in (('10',day,'DAY SHIFT'),('20',night,'NIGHT SHIFT'),('30',asset,'ASSET')):
        for i,row in enumerate(arr):
            row.update({'ln':pre+'.'+str((i+1)*10),'desc':desc}); lines.append(row)
    return lines

try:
    qd=json.load(open(os.path.join(sc,'quotes.json'),encoding='utf-8'))
    for jid,arr in qd.items():
        if jid in TEST_QUOTES: continue                              # drop known test data
        best=None
        for e in arr:
            if _num(e.get('payload',{}).get('summary',{}).get('grand_total'))>0: best=e
        if not best: continue                                        # skip empty / $0 drafts
        s=best['payload']['summary']
        CLOUD[jid]={'qv':round(_num(s.get('grand_total')),2),'grand':round(_num(s.get('grand_total')),2),
                    'labour':round(_num(s.get('labour_cost')),2),'pers':s.get('qty'),
                    'ds_sh':s.get('ds_shifts'),'ns_sh':s.get('ns_shifts'),
                    'file':best.get('file_name',''),'quoted_at':(best.get('uploaded_at') or '')[:10],'src':'calculator'}
        try:
            lines=gen_quote_lines(best['payload'])
            chk=round(sum(l['qval'] for l in lines),2)
            QNEW[jid]={'lines':lines,'grand':round(_num(s.get('grand_total')),2),'chk':chk,
                       'client':best['payload'].get('client_business_name',''),
                       'title':best['payload'].get('job_title',''),
                       'file':best.get('file_name',''),'at':(best.get('uploaded_at') or '')[:10]}
            if abs(chk-_num(s.get('grand_total')))>1: print('QNEW %s: lines %.2f != grand %.2f'%(jid,chk,_num(s.get('grand_total'))))
        except Exception as ex2: print('QNEW %s skipped: %s'%(jid,ex2))
except Exception as ex:
    print('online-quote skipped:',ex)

# ---------- quote register (518-job SharePoint snapshot) for the "create new job" picker ----------
QREG=[]
try:
    snap=json.load(open(os.path.join(sc,'quote_data.json'),encoding='utf-8'))
    for q in snap.get('jobs',[]):
        jid=(q.get('job_id') or q.get('id') or '').strip()
        if not jid: continue
        QREG.append({'id':jid,'title':(q.get('title') or '')[:90],'client':q.get('client') or '',
                     'status':q.get('status') or '','open':bool(q.get('open')),
                     'qv':round(_num(q.get('quote_value')),2),'pv':round(_num(q.get('po_value')),2),
                     'client_po':q.get('client_po') or '','start':q.get('start_date') or ''})
    print('quote register:',len(QREG),'jobs |',sum(1 for x in QREG if x['open']),'open')
except Exception as ex:
    print('register skipped:',ex)

print('jobs',len(JOBS),'| cloud refs',list(CLOUD.keys()))

CSS = r"""
:root{--paper:#EAEEF3;--surface:#fff;--surface-2:#F5F7FA;--ink:#16202E;--muted:#5B6B7E;--line:#D3DBE4;
--line-strong:#B7C2CF;--navy:#1E3A5F;--steel:#2E6FA8;--good:#12764C;--good-bg:#E3F3EB;--warn:#9C6A12;
--warn-bg:#FBF0D9;--crit:#B23A2E;--crit-bg:#FBE5E2;--info:#2E6FA8;--info-bg:#E4EEF7;--radius:8px;
--sans:system-ui,-apple-system,"Segoe UI",Roboto,Helvetica,Arial,sans-serif}
*{box-sizing:border-box}html,body{margin:0}
body{font-family:var(--sans);color:var(--ink);background:var(--paper);font-size:14px;line-height:1.45}
.wrap{max-width:1560px;margin:0 auto;padding:18px 20px 90px}
.toolbar{position:sticky;top:0;z-index:30;display:flex;align-items:center;gap:12px;flex-wrap:wrap;background:var(--navy);color:#fff;padding:11px 20px}
.brand{font-weight:700;letter-spacing:.04em;text-transform:uppercase;font-size:13px;line-height:1.1}
.brand small{display:block;font-weight:400;letter-spacing:.02em;text-transform:none;color:#B9C8DA;font-size:11px}
.spacer{flex:1}.tb-label{color:#DCE6F1;font-size:12px}
select,input{font-family:inherit;font-size:13px}
.toolbar select,.toolbar input{background:#2C4E74;border:1px solid #42618A;color:#fff;border-radius:6px;padding:7px 10px}
.toolbar select{max-width:360px}.toolbar select option{color:#16202E}
.toolbar input::placeholder{color:#9FB4CC}
button{font-family:inherit;font-size:13px;cursor:pointer;border:1px solid transparent;border-radius:6px;padding:7px 12px;background:#2C4E74;color:#fff}
button:hover{background:#37608F}.ghost{background:transparent;border-color:#4A648A;color:#DCE6F1}.ghost:hover{background:#2C4E74}
button:focus-visible,select:focus-visible,input:focus-visible{outline:2px solid #9EC3E8;outline-offset:2px}
.tab{background:transparent;border:none;color:#B9C8DA;padding:7px 4px;border-bottom:2px solid transparent;border-radius:0}
.tab.on{color:#fff;border-bottom-color:#9EC3E8;font-weight:600}.tab:hover{background:transparent;color:#fff}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin:16px 0}
.card{background:var(--surface);border:1px solid var(--line);border-radius:var(--radius);padding:14px 16px}
.card.accent{border-top:3px solid var(--navy)}.card.good .v{color:var(--good)}.card.warn .v{color:var(--warn)}.card.crit .v{color:var(--crit)}
.card .k{font-size:10.5px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);font-weight:600}
.card .v{font-size:22px;font-weight:600;margin-top:6px;font-variant-numeric:tabular-nums}
.card .sub{font-size:11.5px;color:var(--muted);margin-top:2px}
.panel{background:var(--surface);border:1px solid var(--line);border-radius:var(--radius);margin-bottom:16px}
.panel h2{margin:0;padding:13px 16px;font-size:14px;border-bottom:1px solid var(--line);display:flex;align-items:center;gap:10px;flex-wrap:wrap}
.panel .body{padding:14px 16px}
.tag{font-size:11px;font-weight:600;text-transform:uppercase;letter-spacing:.05em;color:var(--navy);background:var(--info-bg);padding:3px 8px;border-radius:20px}
.filters{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:4px 0 14px}
.filters input,.filters select{background:#fff;border:1px solid var(--line);color:var(--ink);border-radius:6px;padding:7px 10px}
.filters .chk{display:inline-flex;gap:6px;align-items:center;color:var(--muted);font-size:12.5px}
.table-scroll{overflow-x:auto;background:var(--surface);border:1px solid var(--line);border-radius:var(--radius)}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
thead th{background:var(--surface-2);font-size:10px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted);font-weight:700;text-align:right;padding:9px 8px;border-bottom:2px solid var(--line-strong);white-space:nowrap}
thead th.l{text-align:left}th.sortable{cursor:pointer}th.sortable:hover{color:var(--ink)}
tbody td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}
tbody td.l{text-align:left}tbody tr:hover{background:var(--surface-2)}
tr.clickable{cursor:pointer}
.dash td{padding:8px}.dash .jobcell{font-weight:600;color:var(--navy)}
table.recon{min-width:1180px}
table.recon tbody input{font-size:13px;color:var(--ink);border:1px solid transparent;border-radius:5px;background:transparent;padding:5px;width:100%;text-align:right;font-variant-numeric:tabular-nums}
table.recon tbody input.txt{text-align:left}table.recon tbody input:hover{border-color:var(--line)}
table.recon tbody input:focus{outline:none;border-color:var(--steel);background:#fff;box-shadow:0 0 0 2px var(--info-bg)}
td.calc{font-weight:500;padding-right:10px}td.calc.muted{color:var(--muted);font-weight:400}
tfoot td{padding:10px 8px;border-top:2px solid var(--line-strong);font-weight:700;text-align:right;font-variant-numeric:tabular-nums}
tfoot td.l{text-align:left;text-transform:uppercase;font-size:11px;letter-spacing:.05em;color:var(--muted)}
tfoot tr.grand td{font-size:15px}tfoot .gstrow td{font-weight:500;color:var(--muted);border-top:1px solid var(--line)}
.pill{display:inline-block;font-size:11px;font-weight:600;padding:2px 9px;border-radius:20px;white-space:nowrap}
.pill.good{background:var(--good-bg);color:var(--good)}.pill.warn{background:var(--warn-bg);color:var(--warn)}
.pill.crit{background:var(--crit-bg);color:var(--crit)}.pill.info{background:var(--info-bg);color:var(--info)}.pill.zero{background:#EDF0F3;color:var(--muted)}
.meta-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px 20px;padding:14px 16px}
.field{display:flex;flex-direction:column;gap:3px}
.field label{font-size:10.5px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);font-weight:600}
.field input{font-size:14px;color:var(--ink);border:none;border-bottom:1px solid var(--line);background:transparent;padding:3px 2px}
.field input:focus{outline:none;border-bottom-color:var(--steel)}
.rm{border:none;background:none;color:var(--line-strong);font-size:16px;cursor:pointer;padding:0 4px}.rm:hover{color:var(--crit)}
.inv-row{cursor:pointer}.inv-row.inv-open{background:var(--info-bg)}.inv-row.inv-open td{border-bottom-color:var(--steel)}
#invEditor{border-top:1px solid var(--line);background:var(--surface-2);padding:12px 16px 16px}
.qhead{font-size:12px;font-weight:700;text-transform:uppercase;letter-spacing:.04em;color:var(--navy);margin-bottom:10px}
.qcat{font-size:11.5px;font-weight:700;text-transform:uppercase;letter-spacing:.05em;color:var(--navy);margin:14px 0 4px;padding-bottom:5px;border-bottom:2px solid var(--line-strong);max-width:620px}
.qcat:first-of-type{margin-top:2px}
.qtotal{border-top:2px solid var(--line-strong);border-bottom:none;margin-top:2px;padding-top:8px}
.qtotal .ql{font-weight:700;text-transform:uppercase;font-size:11px;letter-spacing:.05em;color:var(--muted)}
.qtotal .qtv{font-variant-numeric:tabular-nums;font-size:14px;color:var(--navy);padding-right:14px}
.qgrid{display:grid;grid-template-columns:1fr;gap:0;max-width:620px}
.qedit{display:flex;align-items:center;justify-content:space-between;gap:12px;font-size:13px;padding:5px 0;border-bottom:1px dotted var(--line)}
.qedit .ql{color:var(--ink);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.qedit .ql em{color:var(--muted);font-style:normal;font-size:11px}
.qedit input{width:90px;flex:none;text-align:right;border:1px solid var(--line);border-radius:5px;padding:5px;font-variant-numeric:tabular-nums}
.qedit input:focus{outline:none;border-color:var(--steel);box-shadow:0 0 0 2px var(--info-bg)}
.hint{font-size:12px;color:var(--muted);margin:8px 2px;line-height:1.6}.hint b{color:var(--ink)}
.recbadge{font-size:11px;font-weight:600;padding:2px 8px;border-radius:20px;cursor:default}
.recbadge.ok{background:var(--good-bg);color:var(--good)}.recbadge.no{background:var(--warn-bg);color:var(--warn)}
.recbadge.bad{background:var(--crit-bg);color:var(--crit)}
.flag{display:inline-block;min-width:18px;text-align:center;font-size:11px;font-weight:700;color:#fff;background:var(--crit);border-radius:20px;padding:1px 7px;cursor:default}
.issuebox{background:var(--crit-bg);border:1px solid #E9C4BE;border-left:4px solid var(--crit);border-radius:8px;padding:12px 14px;margin:0 0 16px;font-size:13px;color:#7A241B}
.issuebox b{color:var(--crit)}.issuebox ul{margin:6px 0 0;padding-left:18px}.issuebox li{margin:3px 0}
.tsgrid{display:grid;grid-template-columns:1fr;gap:10px}
.periodbar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;background:var(--crit-bg);border:1px solid #EFC7C0;border-left:4px solid var(--crit);border-radius:8px;padding:11px 14px;margin:0 0 16px;font-size:13px;color:#7A241B}
.periodbar b{color:var(--crit)}
.periodbar select,.periodbar input{background:#fff;border:1px solid #E4B7AF;border-radius:6px;padding:6px 9px;color:var(--ink);font-family:inherit}
.periodbar a{color:var(--steel);cursor:pointer;font-weight:600}
.modal{position:fixed;inset:0;background:rgba(22,32,46,.45);z-index:100;display:flex;align-items:center;justify-content:center;padding:20px}
.mbox{background:#fff;border-radius:10px;max-width:900px;width:96%;max-height:88vh;display:flex;flex-direction:column;box-shadow:0 18px 60px rgba(15,25,40,.35)}
.mhead{padding:15px 18px;border-bottom:1px solid var(--line);font-weight:700;font-size:15px;color:var(--navy)}
.mhead small{display:block;font-weight:400;font-size:12px;color:var(--muted);margin-top:3px}
.mper{display:flex;align-items:center;gap:8px;padding:10px 18px;border-bottom:1px solid var(--line);font-size:13px;color:var(--muted)}
.mper select,.mper input{background:#fff;border:1px solid var(--line);border-radius:6px;padding:6px 8px;color:var(--ink);font-family:inherit}
.mbody{overflow:auto;padding:0 18px}
.mfoot{display:flex;align-items:center;gap:10px;padding:13px 18px;border-top:1px solid var(--line)}
.mfoot .spacer{flex:1}
#mmConfirm{background:var(--navy);font-weight:600;padding:9px 18px}
.mm-auto{background:var(--good-bg);color:var(--good)}.mm-pick{background:var(--warn-bg);color:var(--warn)}
.hidden{display:none}
.crumbs{font-size:12.5px;color:var(--muted);margin:14px 2px 6px}.crumbs a{color:var(--steel);cursor:pointer;text-decoration:none}.crumbs a:hover{text-decoration:underline}
.drop{border:2px dashed var(--line-strong);border-radius:10px;padding:38px 20px;text-align:center;color:var(--muted);background:var(--surface-2);cursor:pointer}
.drop.hot{border-color:var(--steel);background:var(--info-bg);color:var(--navy)}
.drop b{color:var(--ink);font-size:15px}
.imp-hd{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:10px 20px;margin:6px 0 14px;padding:14px 16px}
.imp-hd .f{font-size:14px;color:var(--ink)}.imp-hd .f b{display:block;font-size:10.5px;text-transform:uppercase;letter-spacing:.05em;color:var(--muted);font-weight:600;margin-bottom:2px}
.impbtns{display:flex;gap:10px;flex-wrap:wrap;align-items:center;padding:0 16px 16px}
.impbtns select{background:#fff;border:1px solid var(--line);color:var(--ink);border-radius:6px;padding:7px 10px}
.okmsg{color:var(--good);font-weight:600}
@media print{.toolbar,.filters,.addrow,.hint,.no-print{display:none}body{background:#fff}.wrap{max-width:none;padding:0}thead th{top:0}}
"""

HTML = r"""<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>PO Tracker</title>
<style>__CSS__</style></head><body>
<!-- ================= ENTRA SIGN-IN GATE (authorised security groups) ================= -->
<script>__MSALLIB__</script>
<div id="authGate" style="position:fixed;inset:0;background:#16202E;z-index:99999;display:flex;align-items:center;justify-content:center;text-align:center;font-family:'Segoe UI',system-ui,sans-serif">
 <div style="max-width:440px;padding:30px">
  <div style="color:#fff;font-size:20px;font-weight:700;margin-bottom:6px">PO Tracker</div>
  <div id="agMsg" style="color:#AFC3DA;font-size:14px;line-height:1.6">Signing you in with your work Microsoft account&hellip;</div>
 </div>
</div>
<script>
(function(){
 var GATE={clientId:'YOUR-APP-CLIENT-ID',tenant:'YOUR-TENANT-ID',
  groups:['GROUP-ID-1','GROUP-ID-2','GROUP-ID-3','GROUP-ID-4'],
  names:'one of the authorised groups'};
 function pass(){var g=document.getElementById('authGate');if(g)g.parentNode.removeChild(g);}
 function msg(h){document.getElementById('agMsg').innerHTML=h;}
 if(location.protocol==='file:'){pass();return;}  /* local offline copy stays usable */
 if(typeof msal==='undefined'){msg('Could not load the Microsoft sign-in library. Refresh to try again.');return;}
 var pca=new msal.PublicClientApplication({auth:{clientId:GATE.clientId,
   authority:'https://login.microsoftonline.com/'+GATE.tenant,redirectUri:location.origin+'/'},
  cache:{cacheLocation:'localStorage'}});
 function check(claims,user){var gs=(claims&&claims.groups)||[];
  if(GATE.groups.some(function(x){return gs.indexOf(x)>=0;})){pass();return;}
  msg('<b style="color:#F5C063">Access denied</b><br>'+(user||'Your account')+' is not in '+GATE.names+'.<br>Ask IT to add you to one of those groups, then sign out and back in.<br><br><a href="#" id="agOut" style="color:#7FB2E5">Sign in with a different account</a>');
  document.getElementById('agOut').onclick=function(e){e.preventDefault();pca.logoutRedirect({postLogoutRedirectUri:location.origin+'/'});};}
 pca.initialize().then(function(){return pca.handleRedirectPromise();}).then(function(resp){
  if(resp&&resp.account){pca.setActiveAccount(resp.account);check(resp.idTokenClaims,resp.account.username);return;}
  var accts=pca.getAllAccounts();
  if(!accts.length){pca.loginRedirect({scopes:['openid','profile']});return;}
  pca.setActiveAccount(accts[0]);
  pca.acquireTokenSilent({scopes:['openid'],account:accts[0],forceRefresh:false})
   .then(function(r){check(r.idTokenClaims,accts[0].username);})
   .catch(function(){pca.loginRedirect({scopes:['openid','profile']});});
 }).catch(function(e){msg('Sign-in error: '+((e&&e.message)||e)+'<br><a href="#" onclick="localStorage.clear();location.reload();return false" style="color:#7FB2E5">Reset and try again</a>');});
})();
</script>
<div class="toolbar">
 <div class="brand">Demo Group<small>PO Tracker &amp; Reconciliation</small></div>
 <button class="tab on" id="tabDash">Portfolio</button>
 <button class="tab" id="tabJob">Job detail</button>
 <button class="tab" id="tabImport">Import PO PDF</button>
 <div class="spacer"></div>
 <span class="tb-label" id="syncStat" title="Edits are saved to shared cloud storage — the whole team sees the same data."></span>
 <button class="no-print" id="saveNow" title="Push every pending change to the shared cloud store right now and confirm.">Save</button>
 <span class="tb-label" id="ctxLabel"></span>
 <button class="ghost no-print" id="csv">Export CSV</button>
 <button class="ghost no-print" id="prt">Print / PDF</button>
</div>
<div class="wrap">

 <!-- ================= DASHBOARD ================= -->
 <div id="dashboard">
  <div class="cards" id="dashCards"></div>
  <div class="filters no-print">
   <input id="q" placeholder="Type to filter jobs…" autocomplete="off" autocorrect="off" spellcheck="false" style="min-width:260px">
   <select id="fStatus"><option value="">All statuses</option><option>To invoice</option><option>Complete</option><option>Over-invoiced</option><option>Not started</option></select>
   <label class="chk"><input type="checkbox" id="fArch"> show archived / OLD</label>
   <label class="chk"><input type="checkbox" id="fQuoted"> show QUOTED variants</label>
   <span class="spacer"></span><span class="tb-label" id="dashCount" style="color:var(--muted)"></span>
  </div>
  <div class="table-scroll"><table class="dash"><thead><tr>
   <th class="l sortable" data-s="job">Job</th><th class="l sortable" data-s="proj">Project</th>
   <th class="l sortable" data-s="client">Client</th><th class="sortable" data-s="po_val">PO ex GST</th>
   <th class="sortable" data-s="invoiced">Invoiced</th><th class="sortable" data-s="remaining">Remaining</th>
   <th class="sortable" data-s="pct">% Inv</th><th class="sortable" data-s="ninv"># Inv</th>
   <th>TS</th><th>Quote</th><th class="l">Status</th><th>Recon</th>
  </tr></thead><tbody id="dashRows"></tbody>
  <tfoot id="dashFoot"></tfoot></table></div>
  <div class="hint">Every job tab from <b>the finance PO workbook</b> is here. Totals cover active PO sheets (archived / QUOTED excluded unless ticked). <b>Recon</b> shows whether the parsed line detail sums back to the sheet header. <b>TS</b> = timesheet actuals available. <b>Quote</b> = value saved in the online quote calculator (only jobs actually quoted online show a value; most jobs are direct-PO and never went through online quoting). Click a row to open its full reconciliation.</div>
 </div>

 <!-- ================= JOB DETAIL ================= -->
 <div id="detail" class="hidden">
  <div class="crumbs"><a id="back">&larr; Portfolio</a> &nbsp;/&nbsp; <span id="crumbJob"></span></div>
  <div class="filters no-print">
   <label class="tb-label" style="color:var(--muted)">Job&nbsp;</label>
   <select id="jobSel" style="min-width:320px;background:#fff;border:1px solid var(--line);color:var(--ink);border-radius:6px;padding:7px 10px"></select>
   <span id="variantWrap" class="hidden"><label class="tb-label" style="color:var(--muted)">Version&nbsp;</label>
    <select id="variantSel" style="background:#fff;border:1px solid var(--line);color:var(--ink);border-radius:6px;padding:7px 10px"></select></span>
   <span class="spacer"></span>
   <button class="ghost no-print" id="reset" style="border-color:var(--line);color:var(--steel)">Reset job</button>
   <button class="ghost no-print" id="archJob" style="border-color:#E4D5A8;color:var(--warn)">Archive job</button>
   <button class="ghost no-print hidden" id="delJob" style="border-color:#E9C4BE;color:var(--crit)">Delete job</button>
  </div>

  <div class="panel"><h2><span id="dJobName"></span> <span class="tag" id="dVariant"></span> <span class="recbadge" id="dRecon"></span></h2>
   <div class="meta-grid">
    <div class="field"><label>Job No.</label><input id="m_job"></div>
    <div class="field"><label>Project</label><input id="m_proj"></div>
    <div class="field"><label>Client</label><input id="m_client"></div>
    <div class="field"><label>Client PO No.</label><input id="m_po_no"></div>
    <div class="field"><label>Date Received</label><input id="m_date_recv"></div>
    <div class="field"><label>Account Rep</label><input id="m_rep"></div>
    <div class="field"><label>Point of Contact</label><input id="m_contact"></div>
    <div class="field"><label>Phone</label><input id="m_phone"></div>
    <div class="field"><label>Email</label><input id="m_email"></div>
    <div class="field"><label>GST %</label><input id="m_gst" type="number" step="0.5"></div>
   </div>
  </div>

  <div id="periodBar" class="periodbar hidden">
   <b>&#128197; Timesheet period</b>
   <input type="date" id="pbFrom"> <span>&rarr;</span> <input type="date" id="pbTo">
   <button class="no-print" id="pbApply" style="background:var(--crit);padding:6px 14px;font-weight:600">&#10003; Set period</button>
   <span id="pbInfo"></span>
   <span class="spacer"></span>
   <a id="pbReview">Review / confirm matching</a>
   <button class="ghost no-print hidden" id="pbClear" style="border-color:#E4B7AF;color:var(--crit);padding:6px 12px">&#10006; Clear hours</button>
  </div>

  <div class="issuebox hidden" id="issueBox"></div>
  <div class="hint" id="hdrNote" style="margin:-4px 2px 10px"></div>
  <div class="cards" id="jobCards"></div>
  <div class="hint" id="cloudRef" style="margin:0 2px 10px"></div>

  <div class="panel" id="poDocPanel"><h2>PO documents <span class="tag" id="poDocCount"></span></h2>
   <div class="body">
    <div class="drop no-print" id="poDocDrop" style="padding:14px"><b>Drop the client PO PDF here</b>
     <div style="margin-top:4px">or click to choose &mdash; the file is attached to this job and shared with the team.</div>
     <input type="file" id="poDocFile" accept="application/pdf" class="hidden" multiple></div>
    <div id="poDocList" style="margin-top:10px"></div>
   </div>
  </div>

  <div class="panel"><h2>Line items &amp; PO reconciliation <span class="tag">Quote &rarr; PO &rarr; Invoiced</span></h2>
   <div class="table-scroll"><table class="recon"><thead><tr>
    <th class="l">Line</th><th class="l">Line Item</th><th class="l">Description</th>
    <th>Rate $</th><th>Quoted Hrs</th><th>Quote / PO $</th>
    <th>Invoiced Qty</th><th>Actual Hrs</th><th>Invoiced $</th><th>Remaining Qty</th><th>Remaining $</th><th class="l">Status</th><th></th>
   </tr></thead><tbody id="lineRows"></tbody><tfoot id="lineFoot"></tfoot></table></div>
   <div class="hint" id="lineHint" style="margin:8px 14px 0"></div>
   <div class="addrow no-print" style="padding:10px 14px"><button id="addLine">+ Add line</button></div>
  </div>

  <div class="panel"><h2>Invoices <span class="tag" id="invCount"></span></h2>
   <div class="table-scroll"><table><thead><tr>
    <th class="l">#</th><th class="l">Invoice No.</th><th class="l">Date Range</th><th>Amount ex GST</th><th class="l no-print"></th>
   </tr></thead><tbody id="invRows"></tbody><tfoot id="invFoot"></tfoot></table></div>
   <div id="invEditor" class="hidden"></div>
   <div class="addrow no-print" style="padding:10px 14px"><button id="addInv">+ Add invoice</button>
    <span class="hint" style="margin-left:8px">Click an invoice above to edit the quantity billed per line.</span></div>
  </div>

  <div class="panel" id="tsPanel"><h2>Timesheet actuals <span class="tag" id="tsWk"></span>
    <select id="tsWeek" style="background:#fff;border:1px solid var(--line);color:var(--ink);border-radius:6px;padding:5px 8px"></select></h2>
   <div class="body" id="tsBody"></div>
  </div>

 </div>

 <!-- ================= TIMESHEET MATCH CONFIRMATION ================= -->
 <div id="matchModal" class="modal hidden">
  <div class="mbox">
   <div class="mhead">Timesheet found for <span id="mmJob"></span> — confirm how positions match the quote
    <small>Every position booked to this job in the timesheet is listed below with the proposed quote line. Adjust anything that's wrong, then confirm — Actual Hrs only count once you confirm.</small></div>
   <div class="mper"><b>Period</b> <input type="date" id="mmFrom"> &rarr; <input type="date" id="mmTo"><span id="mmPerHint"></span></div>
   <div class="mbody"><table><thead><tr><th class="l">Timesheet position</th><th>Day Hrs</th><th>Night Hrs</th><th class="l">Matches quote line</th></tr></thead><tbody id="mmRows"></tbody></table></div>
   <div class="mfoot"><span id="mmStat" class="hint" style="margin:0"></span><span class="spacer"></span>
    <button class="ghost" id="mmCancel" style="border-color:var(--line);color:var(--muted)">Not now</button>
    <button id="mmConfirm">&#10003; Confirm matching</button></div>
  </div>
 </div>

 <!-- ================= PARSED PO: APPEND OR REPLACE ================= -->
 <div id="poApplyModal" class="modal hidden">
  <div class="mbox" style="max-width:620px">
   <div class="mhead">Apply parsed PO lines to <span id="pamJob"></span>
    <small id="pamInfo"></small></div>
   <div class="mbody" style="padding:14px 18px 16px" id="pamMsg"></div>
   <div class="mfoot">
    <button class="ghost" id="pamCancel" style="border-color:var(--line);color:var(--muted)">Cancel</button>
    <span class="spacer"></span>
    <button class="ghost" id="pamAppend" style="border-color:var(--steel);color:var(--steel);font-weight:600">&#65291; Append below existing lines</button>
    <button id="pamReplace" style="background:var(--navy);font-weight:600;padding:9px 18px">Replace all lines</button>
   </div>
  </div>
 </div>

 <!-- ================= NEW JOB / IMPORT PO PDF ================= -->
 <div id="importer" class="hidden">
  <div class="panel"><h2>Create a new job from the online quote system <span class="tag">step 1 · quote</span></h2>
   <div class="body">
    <div class="filters" style="margin:0 0 10px">
     <input id="qregSearch" placeholder="Search job id / title / client&hellip;" autocomplete="off" style="min-width:260px;background:#fff;border:1px solid var(--line);color:var(--ink);border-radius:6px;padding:7px 10px">
     <select id="qregSel" style="min-width:420px;max-width:640px;background:#fff;border:1px solid var(--line);color:var(--ink);border-radius:6px;padding:7px 10px"></select>
     <button id="qregCreate">Create job</button>
     <span id="qregDone" class="okmsg"></span>
    </div>
    <div class="hint" id="qregInfo"></div>
    <div class="hint">Pick the job from the <b>online quote register</b>. Jobs marked &#9733; have a full saved quote in the online calculator — the quote line items (positions, rates, hours, day/night, assets) are generated automatically, exactly like a workbook tab. Others start with the register header only. <b>Step 2:</b> drop the client's PO PDF below and merge it into the new job. <b>Step 3:</b> timesheet actuals attach automatically by job number once hours are booked.</div>
   </div>
  </div>
  <div class="panel"><h2>Import a Purchase Order from PDF <span class="tag">step 2 &middot; SAP Ariba format</span></h2>
   <div class="body">
    <div class="drop" id="drop"><b>Drop a PO PDF here</b><div style="margin-top:6px">or click to choose a file — text PDFs are parsed right in your browser; <b>scanned PDFs</b> are read automatically with the company's Azure OCR.</div>
     <input type="file" id="poFile" accept="application/pdf" class="hidden"></div>
    <div id="impStatus" class="hint"></div>
   </div>
   <div id="impResult" class="hidden">
    <div class="imp-hd" id="impHd"></div>
    <div class="table-scroll" style="margin:0 16px"><table class="recon"><thead><tr>
     <th class="l">Line</th><th class="l">Line Item</th><th class="l">Shift</th><th>Qty</th><th class="l">Unit</th><th>Rate $</th><th>Subtotal $</th>
    </tr></thead><tbody id="impRows"></tbody><tfoot id="impFoot"></tfoot></table></div>
    <div class="impbtns">
     <button id="impNew">Add as new job</button>
     <span style="color:var(--muted)">or merge into existing job:</span>
     <select id="impTarget"></select><button class="ghost" id="impMerge" style="border-color:var(--line);color:var(--steel)">Merge PO lines</button>
     <span id="impDone" class="okmsg"></span>
    </div>
   </div>
  </div>
  <div class="hint"><b>How it works.</b> The PO's line items (line no., description, qty, unit, rate, subtotal), PO number and contract number are read straight from the PDF text using the standard PO layout. <b>Add as new job</b> creates a tracked job you can then reconcile against invoices &amp; timesheets like any other; <b>Merge</b> replaces the PO lines of a job you pick. Imported jobs are saved in this browser.</div>
 </div>

</div>
<script>__PDFLIB__</script>
<script>
const PDFW_B64="__PDFWORKER_B64__";
const JOBS=__JOBS__, TS=__TS__, CLOUD=__CLOUD__, QREG=__QREG__, QNEW=__QNEW__;
const $=id=>document.getElementById(id);
const fmt=new Intl.NumberFormat('en-AU',{style:'currency',currency:'AUD',minimumFractionDigits:2});
const fmtN=new Intl.NumberFormat('en-AU',{maximumFractionDigits:2});
const money=v=>fmt.format(v||0), numf=v=>fmtN.format(v||0);
const n=v=>{v=parseFloat(v);return isFinite(v)?v:0;};
const esc=s=>String(s==null?'':s).replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;');

/* ================= SHARED CLOUD SAVE (Azure blob container YOUR-CONTAINER) ================= */
const SYNC_BASE="__SYNCBASE__", SYNC_SAS="__SYNCSAS__";
let syncOK=null;
function cu(path){return SYNC_BASE+'/'+path.split('/').map(encodeURIComponent).join('/')+'?'+SYNC_SAS;}
function setSync(t){var el=$('syncStat');if(el)el.innerHTML=t;}
async function cloudPutJSON(path,obj){const r=await fetch(cu(path),{method:'PUT',
  headers:{'x-ms-blob-type':'BlockBlob','Content-Type':'application/json'},body:JSON.stringify(obj)});
  if(!r.ok)throw new Error('PUT '+r.status);}
async function cloudGetJSON(path){const r=await fetch(cu(path),{cache:'no-store'});
  if(r.status===404)return null;if(!r.ok)throw new Error('GET '+r.status);return await r.json();}
async function cloudDel(path){try{const r=await fetch(cu(path),{method:'DELETE'});return r.ok||r.status===404;}catch(e){return false;}}
async function cloudList(prefix){const r=await fetch(SYNC_BASE+'?restype=container&comp=list&prefix='+encodeURIComponent(prefix)+'&'+SYNC_SAS,{cache:'no-store'});
  if(!r.ok)throw new Error('LIST '+r.status);
  const doc=new DOMParser().parseFromString(await r.text(),'application/xml');
  return [].slice.call(doc.querySelectorAll('Blob')).map(function(b){
    var q=function(t){var e=b.querySelector(t);return e?e.textContent:'';};
    return {name:q('Name'),size:+(q('Content-Length')||0),modified:q('Last-Modified')};});}
async function cloudPutBlob(path,blob,type){const r=await fetch(cu(path),{method:'PUT',
  headers:{'x-ms-blob-type':'BlockBlob','Content-Type':type||'application/octet-stream'},body:blob});
  if(!r.ok)throw new Error('PUT '+r.status);}
var _syncTimers={},_pending={};
function pushSheet(sheet){var raw=localStorage.getItem(keyFor(sheet));if(!raw){delete _pending[sheet];return Promise.resolve();}
 var st;try{st=JSON.parse(raw);}catch(e){delete _pending[sheet];return Promise.resolve();}
 if(!st._saved_at){st._saved_at=new Date().toISOString();localStorage.setItem(keyFor(sheet),JSON.stringify(st));}
 return cloudPutJSON('state/'+sheet+'.json',st).then(function(){delete _pending[sheet];});}
function stamp(){return new Date().toLocaleTimeString('en-AU',{hour:'2-digit',minute:'2-digit'});}
function scheduleCloudSave(sheet){_pending[sheet]=1;clearTimeout(_syncTimers[sheet]);
 _syncTimers[sheet]=setTimeout(function(){
   setSync('&#9729;&#65039; saving&hellip;');
   pushSheet(sheet)
    .then(function(){syncOK=true;setSync('&#9729;&#65039; saved '+stamp());})
    .catch(function(){syncOK=false;setSync('<span style="color:#F5C063">&#9888; offline — saved on this device, will sync when online</span>');});
 },1200);}
function flushAllSaves(){var sheets=Object.keys(_pending);
 sheets.forEach(function(s){clearTimeout(_syncTimers[s]);});
 return Promise.all(sheets.map(pushSheet));}
window.addEventListener('beforeunload',function(e){
 if(Object.keys(_pending).length){e.preventDefault();e.returnValue='Some changes are still uploading to the shared store.';}});
function pushImportedIndex(){cloudPutJSON('index/imported.json',{jobs:loadImported(),_saved_at:new Date().toISOString()}).catch(function(){});}
async function syncBoot(){
 try{
  const blobs=await cloudList('state/');
  const cloudNames={};
  for(const b of blobs){
    cloudNames[b.name]=1;
    const sheet=b.name.slice(6,-5);
    let lt=null;try{lt=(JSON.parse(localStorage.getItem(keyFor(sheet)))||{})._saved_at||null;}catch(e){}
    if(!lt||new Date(b.modified).getTime()>new Date(lt).getTime()){
      const st=await cloudGetJSON(b.name);
      if(st&&st._saved_at&&(!lt||st._saved_at>lt))localStorage.setItem(keyFor(sheet),JSON.stringify(st));
      else if(st&&lt&&st._saved_at&&st._saved_at<lt)scheduleCloudSave(sheet);   /* local is newer -> push */
    }}
  /* push local states the cloud has never seen */
  for(let i=0;i<localStorage.length;i++){const k=localStorage.key(i);
    if(k&&k.indexOf('demo_potrk_app_')===0){const sheet=k.slice(15);
      if(!cloudNames['state/'+sheet+'.json'])scheduleCloudSave(sheet);}}
  /* shared imported-jobs index (newest wins, merged by sheet) */
  const idx=await cloudGetJSON('index/imported.json');
  if(idx&&idx.jobs){
    const localIdx=loadImported();const bySheet={};
    idx.jobs.forEach(function(m){bySheet[m.sheet]=m;});
    localIdx.forEach(function(m){if(!bySheet[m.sheet])bySheet[m.sheet]=m;});
    localStorage.setItem('demo_imported_index',JSON.stringify(Object.keys(bySheet).map(function(k){return bySheet[k];})));
    if(localIdx.length&&idx.jobs.length!==Object.keys(bySheet).length)pushImportedIndex();
  }else if(loadImported().length)pushImportedIndex();
  syncOK=true;setSync('&#9729;&#65039; shared save on');
 }catch(e){syncOK=false;setSync('&#9729;&#65039; offline — edits stay on this device');}
 mergeImported();jobSelOpts();qregOptions();renderDash();
 if(cur)openJob(cur.sheet);
}

/* index sheets */
JOBS.forEach((j,i)=>j._i=i);
let byId=defaultBy();
function defaultBy(){const m={};JOBS.forEach(j=>{(m[j.job]=m[j.job]||[]).push(j);});return m;}

/* ---------- persistence (per sheet) ---------- */
function keyFor(sheet){return "demo_potrk_app_"+sheet;}
function load(sheet){const base=JOBS.find(j=>j.sheet===sheet);
  try{const s=JSON.parse(localStorage.getItem(keyFor(sheet)));if(s&&s.lines)return s;}catch(e){}
  return JSON.parse(JSON.stringify(base));}
function save(){try{cur._saved_at=new Date().toISOString();
  localStorage.setItem(keyFor(cur.sheet),JSON.stringify(cur));scheduleCloudSave(cur.sheet);}catch(e){}}

/* ---------- calc helpers ---------- */
function invPrice(iv,li,r){return (iv.price&&iv.price[li]!=null)?n(iv.price[li]):n(r.rate);}
function invQtyOf(st,li){var t=0;(st.invoices||[]).forEach(function(iv){t+=n((iv.qty||{})[li]);});return t;}
function invAmtOf(st,li,r){var t=0;(st.invoices||[]).forEach(function(iv){t+=n((iv.qty||{})[li])*invPrice(iv,li,r);});return t;}
function lineCalc(st,r,li){var qv=(r.qval!=null&&r.qval!==''&&!r._dirty)?n(r.qval):n(r.rate)*n(r.qhrs);
  var iq=invQtyOf(st,li),iamt=invAmtOf(st,li,r);
  return {qval:qv,invQty:iq,invAmt:iamt,remQty:n(r.qhrs)-iq,remAmt:qv-iamt};}
function jobTotals(st){var t={po:0,inv:0,rem:0,over:0,lines:st.lines.length};
  st.lines.forEach(function(r,li){var c=lineCalc(st,r,li);t.po+=c.qval;t.inv+=c.invAmt;t.rem+=c.remAmt;
    if(c.invAmt>c.qval+0.01)t.over++;});
  t.pct=t.po>0?t.inv/t.po*100:0;return t;}
function jobIssues(st){var out=[];var base=JOBS.find(j=>j.sheet===st.sheet)||{};
  (base.issues||[]).forEach(t=>out.push(t));
  var t=jobTotals(st);
  if(t.inv>t.po+0.5)out.push('Over-invoiced — billed above the PO. Invoiced '+money(t.inv)+' vs PO cap '+money(t.po)+', '+money(t.inv-t.po)+' over. ACTION: pause further billing on this PO and raise a PO variation with the client, or correct the invoice entries below.');
  return out;}
function jobStatus(st){var t=jobTotals(st);
  if(t.inv>t.po+0.5)return{cls:'crit',t:'Over-invoiced'};
  if(t.inv<=0.005)return{cls:'zero',t:'Not started'};
  if(t.pct>=99.5)return{cls:'good',t:'Complete'};
  return{cls:'info',t:'To invoice'};}
function lineStatus(c){if(c.qval===0&&c.invAmt===0)return{cls:'zero',t:'—'};
  if(c.invAmt>c.qval+0.01)return{cls:'crit',t:'Over PO'};
  if(c.qval>0&&c.invAmt>=c.qval-0.01)return{cls:'good',t:'Complete'};
  if(c.invAmt>0)return{cls:'info',t:'Part-billed'};return{cls:'zero',t:'To bill'};}

/* ================= DASHBOARD ================= */
let sortKey='job',sortDir=1;
function stArchived(j){try{var s=JSON.parse(localStorage.getItem(keyFor(j.sheet)));
  if(s&&typeof s.archived==='boolean')return s.archived;}catch(e){}return !!j.archived;}
function activeList(){var showArch=$('fArch').checked,showQ=$('fQuoted').checked;
  return JOBS.filter(j=>(showArch||!stArchived(j))&&(showQ||j.variant!=='QUOTED'));}
function dashData(){var q=$('q').value.trim().toLowerCase(),fs=$('fStatus').value;
  return activeList().map(function(j){var st=load(j.sheet),t=jobTotals(st),s=jobStatus(st);
    var cq=CLOUD[j.job];var quote=(cq&&!cq.test&&cq.qv)?cq.qv:'';
    return {j:j,st:st,po:t.po,inv:t.inv,rem:t.rem,pct:t.pct,ninv:(st.invoices||[]).length,status:s.t,scls:s.cls,quote:quote};})
   .filter(function(d){if(fs&&d.status!==fs)return false;
     if(q){var hay=(d.j.job+' '+d.j.proj+' '+d.j.client).toLowerCase();if(hay.indexOf(q)<0)return false;}return true;});}
function renderDash(){var data=dashData();
 data.sort(function(a,b){var A,B;
   if(sortKey==='pct'){A=a.pct;B=b.pct;}else if(sortKey==='ninv'){A=a.ninv;B=b.ninv;}
   else if(['po_val','invoiced','remaining'].indexOf(sortKey)>=0){A=a[{po_val:'po',invoiced:'inv',remaining:'rem'}[sortKey]];B=b[{po_val:'po',invoiced:'inv',remaining:'rem'}[sortKey]];}
   else{A=(a.j[sortKey]||'').toLowerCase();B=(b.j[sortKey]||'').toLowerCase();}
   return (A<B?-1:A>B?1:0)*sortDir;});
 var tot={po:0,inv:0,rem:0};
 $('dashRows').innerHTML=data.map(function(d){tot.po+=d.po;tot.inv+=d.inv;tot.rem+=d.rem;
   var iss=jobIssues(d.st);
   var rb=iss.length?'<span class="flag" title="'+esc(iss.join('\n\n'))+'">&#9888; '+iss.length+'</span>':'<span class="recbadge ok">&#10003;</span>';
   var ts=TS[d.j.job]?'<span class="pill info">yes</span>':'';
   var cq=CLOUD[d.j.job];
   var qz=(cq&&!cq.test&&cq.qv)?'<span class="pill good" title="Online quote '+money(cq.qv)+(cq.status?(' · '+esc(cq.status)):'')+'">'+money(cq.qv)+'</span>':'';
   return '<tr class="clickable" data-sheet="'+esc(d.j.sheet)+'">'+
    '<td class="l jobcell">'+esc(d.j.job)+((d.st.archived||d.j.archived)?' <span class="pill zero">ARCHIVED</span>':'')+(d.j.variant?' <span class="pill zero">'+d.j.variant+'</span>':'')+'</td>'+
    '<td class="l">'+esc(d.j.proj||'')+'</td><td class="l">'+esc(d.j.client||'')+'</td>'+
    '<td>'+money(d.po)+'</td><td>'+money(d.inv)+'</td>'+
    '<td style="color:'+(d.rem<-0.01?'var(--crit)':'inherit')+'">'+money(d.rem)+'</td>'+
    '<td>'+numf(d.pct.toFixed(1))+'%</td><td>'+d.ninv+'</td><td>'+ts+'</td><td>'+qz+'</td>'+
    '<td class="l"><span class="pill '+d.scls+'">'+d.status+'</span></td><td>'+rb+'</td></tr>';}).join('');
 $('dashFoot').innerHTML='<tr class="grand"><td class="l" colspan="3">'+data.length+' jobs</td>'+
   '<td>'+money(tot.po)+'</td><td>'+money(tot.inv)+'</td><td>'+money(tot.rem)+'</td><td colspan="6"></td></tr>';
 $('dashCount').textContent=data.length+' shown';
 var all=activeList().map(function(j){var t=jobTotals(load(j.sheet));return t;});
 var gpo=all.reduce((a,t)=>a+t.po,0),ginv=all.reduce((a,t)=>a+t.inv,0),over=all.filter(t=>t.inv>t.po+0.5).length;
 $('dashCards').innerHTML=
   card('Portfolio PO',money(gpo),activeList().length+' active jobs · ex GST','accent')+
   card('Invoiced',money(ginv),numf((gpo>0?ginv/gpo*100:0).toFixed(1))+'% of PO')+
   card('Remaining',money(gpo-ginv),'still to invoice','good')+
   card('Over-invoiced',over+' job(s)',over>0?'billed above PO — check':'none',over>0?'crit':'');
 document.querySelectorAll('tr.clickable').forEach(tr=>tr.onclick=()=>openJob(tr.dataset.sheet));
}
function card(k,v,s,c){return '<div class="card '+(c||'')+'"><div class="k">'+k+'</div><div class="v">'+v+'</div><div class="sub">'+(s||'')+'</div></div>';}
['q','fStatus'].forEach(id=>$(id).addEventListener('input',renderDash));
['fArch','fQuoted'].forEach(id=>$(id).addEventListener('change',renderDash));
document.querySelectorAll('th.sortable').forEach(th=>th.onclick=function(){var k=this.dataset.s;
  if(sortKey===k)sortDir*=-1;else{sortKey=k;sortDir=1;}renderDash();});

/* ================= JOB DETAIL ================= */
let cur=null;
const metaMap={m_job:'job',m_proj:'proj',m_client:'client',m_po_no:'po_no',m_date_recv:'date_recv',m_rep:'rep',m_contact:'contact',m_phone:'phone',m_email:'email',m_gst:'gst'};
function jobSelOpts(){var seen={};var opts=[];
  activeListAll().forEach(function(j){opts.push('<option value="'+esc(j.sheet)+'">'+esc(j.job)+(j.variant?' ('+j.variant+')':'')+(j.archived?' — OLD':'')+' — '+esc(j.proj||'')+'</option>');});
  $('jobSel').innerHTML=opts.join('');}
function activeListAll(){return JOBS.slice().sort((a,b)=>a.job<b.job?-1:a.job>b.job?1:0);}
function openJob(sheet){cur=load(sheet);showDetail();$('jobSel').value=sheet;syncMeta();renderVariant();renderAll();
  window.scrollTo(0,0);
  cloudGetJSON('state/'+sheet+'.json').then(function(st){   /* pull teammates' newer edits */
    if(st&&st._saved_at&&cur&&cur.sheet===sheet&&(!cur._saved_at||st._saved_at>cur._saved_at)){
      cur=st;localStorage.setItem(keyFor(sheet),JSON.stringify(st));
      syncMeta();renderAll();}
    /* timesheet exists but matching never confirmed -> pop the review dialog for finance */
    if(cur&&cur.sheet===sheet&&TS[cur.job]&&!cur.posConfirm)openMatch();
  }).catch(function(){if(cur&&cur.sheet===sheet&&TS[cur.job]&&!cur.posConfirm)openMatch();});}
function setView(v){['dashboard','detail','importer'].forEach(id=>$(id).classList.toggle('hidden',id!==v));
  $('tabDash').classList.toggle('on',v==='dashboard');$('tabJob').classList.toggle('on',v==='detail');$('tabImport').classList.toggle('on',v==='importer');}
function showDetail(){setView('detail');}
function showDash(){setView('dashboard');renderDash();}
function showImport(){setView('importer');}
$('tabDash').onclick=showDash;$('back').onclick=showDash;
$('tabJob').onclick=function(){if(!cur)openJob(activeListAll()[0].sheet);else showDetail();};
$('tabImport').onclick=showImport;
$('jobSel').onchange=e=>openJob(e.target.value);

function renderVariant(){var base=JOBS.find(j=>j.sheet===cur.sheet);var group=byId[base.job]||[];
  if(group.length>1){$('variantWrap').classList.remove('hidden');
    $('variantSel').innerHTML=group.map(g=>'<option value="'+esc(g.sheet)+'">'+esc(g.variant||(g.archived?'OLD':'Current'))+'</option>').join('');
    $('variantSel').value=cur.sheet;}else $('variantWrap').classList.add('hidden');}
$('variantSel').onchange=e=>openJob(e.target.value);

function syncMeta(){for(var id in metaMap)$(id).value=cur[metaMap[id]]==null?'':cur[metaMap[id]];
  $('delJob').classList.toggle('hidden',!cur.imported);   /* only app-created jobs can be deleted */
  $('archJob').textContent=cur.archived?'Unarchive job':'Archive job';
  $('dJobName').textContent=(cur.job||'—')+' — '+(cur.proj||'');
  $('dVariant').textContent=cur.variant||'';$('crumbJob').textContent=cur.job+(cur.variant?' ('+cur.variant+')':'');
  renderIssues();
  $('hdrNote').innerHTML=cur.hdr_blank?'&#9888; The workbook tab left the job no./project blank — the id here is taken from the tab name. Fill the fields above if needed.':'';}
function renderIssues(){var iss=jobIssues(cur);
  $('dRecon').className='recbadge '+(iss.length?'bad':'ok');
  $('dRecon').textContent=iss.length?('⚠ '+iss.length+' issue'+(iss.length>1?'s':'')):'✓ reconciles';
  $('dRecon').title=iss.join('\n\n');
  var ib=$('issueBox');
  if(iss.length){ib.classList.remove('hidden');ib.innerHTML='<b>&#9888; For Finance — please check before invoicing</b><ul>'+iss.map(t=>'<li>'+esc(t)+'</li>').join('')+'</ul>';}
  else ib.classList.add('hidden');}
Object.keys(metaMap).forEach(id=>$(id).addEventListener('input',function(){var k=metaMap[id];
  cur[k]=(k==='gst')?n(this.value):this.value;save();
  if(k==='job'||k==='proj')syncMeta();renderCards();}));

function renderAll(){renderPeriodBar();renderLines();renderInvoices();renderCards();renderCloud();renderTS();renderPoDocs();}

/* ----- timesheet -> quote-line matching: FINANCE-CONFIRMED (nothing counts until confirmed) -----
   Opening a job that has timesheet hours pops a review dialog: every position booked to the job
   in the chosen period, with the proposed quote line. Finance confirms -> Actual Hrs activate. */
function snormJS(s){return String(s||'').toUpperCase().replace(/[^A-Z0-9]/g,'');}
var TS_ALIAS={'ADMINISTRATOR':'SITE ADMIN','BUS12SEATER':'12 SEATER BUS','BUSCOACH':'COACH HIRE',
 'LIGHTTRUCK3TFLATBED':'3T FLAT BED TRUCK','LIGHTVEHICLE':'LV HIRE - TPH'};
function toksJS(s){return String(s||'').toUpperCase().split(/[^A-Z0-9@]+/).filter(function(x){return x;});}
function datesOf(jid){var d=TS[jid];return d?Object.keys(d).sort():[];}
function tsTotalsPeriod(jid,from,to){var d=TS[jid];if(!d)return null;var t={};
 Object.keys(d).forEach(function(w){if(from&&w<from)return;if(to&&w>to)return;
   d[w].forEach(function(r){var e=t[r.pos]=t[r.pos]||[0,0];e[0]+=n(r.ds);e[1]+=n(r.ns);});});
 return t;}
function lineCand(){var cand={};cur.lines.forEach(function(r){var nm=(r.item||'').trim();
 if(nm&&cand[snormJS(nm)]==null)cand[snormJS(nm)]=nm;});return cand;}
function autoKeyFor(pos,cand){var p1=pos.replace(/^Z\.?\s*/i,'').trim();
 if(cand[snormJS(p1)]!=null)return snormJS(p1);
 if(TS_ALIAS[snormJS(p1)]&&cand[snormJS(TS_ALIAS[snormJS(p1)])]!=null)return snormJS(TS_ALIAS[snormJS(p1)]);
 var pt=toksJS(p1);
 var hits=Object.keys(cand).filter(function(ck){var ct=toksJS(cand[ck]);return ct.length&&ct.every(function(x){return pt.indexOf(x)>=0;});});
 return hits.length===1?hits[0]:null;}
function effConfirmed(){var pc=cur&&cur.posConfirm;if(!pc)return null;
 if(pc.cleared)return null;                      /* finance cleared the hours */
 var tot=tsTotalsPeriod(cur.job,pc.from,pc.to);if(!tot)return null;
 var eff={};Object.keys(tot).forEach(function(pos){var k=(pc.map||{})[pos];
   if(!k||k==='__ignore')return;var e=eff[k]=eff[k]||[0,0];e[0]+=tot[pos][0];e[1]+=tot[pos][1];});
 return eff;}
function actualFor(r,eff){if(!eff)return null;var v=eff[snormJS(r.item)];if(!v)return null;
 var d=String(r.desc||'').toUpperCase();
 if(d.indexOf('NIGHT')>=0)return v[1];
 if(d.indexOf('ASSET')>=0)return v[0]+v[1];
 return v[0];}
function billingStarted(){return jobTotals(cur).inv>0.005;}
/* ---- the confirmation dialog ---- */
function openMatch(pFrom,pTo){if(!cur||!TS[cur.job])return;var ds=datesOf(cur.job);if(!ds.length)return;
 var pc=cur.posConfirm||{};
 var sf=(typeof pFrom==='string'&&pFrom)||pc.from||ds[0];
 var st=(typeof pTo==='string'&&pTo)||pc.to||ds[ds.length-1];
 $('mmJob').textContent=cur.job;
 /* no min/max clamp — finance may align the period to an invoice date range even if
    some days in it have no hours yet; days without hours simply count 0 */
 $('mmFrom').removeAttribute('min');$('mmFrom').removeAttribute('max');$('mmFrom').value=sf;
 $('mmTo').removeAttribute('min');$('mmTo').removeAttribute('max');$('mmTo').value=st;
 $('mmPerHint').textContent='hours booked '+ds[0]+' → '+ds[ds.length-1];
 drawMatchRows();
 $('matchModal').classList.remove('hidden');}
/* ---- light-red period bar at the top of every job that has timesheet hours ---- */
function renderPeriodBar(){var bar=$('periodBar');var ds=datesOf(cur.job);
 bar.classList.remove('hidden');
 if(!ds.length){                                   /* job has no timesheet hours yet */
  $('pbFrom').value='';$('pbFrom').disabled=true;
  $('pbTo').value='';$('pbTo').disabled=true;
  $('pbApply').disabled=true;$('pbClear').classList.add('hidden');
  $('pbInfo').innerHTML='<span style="color:#A05248">No timesheet hours booked to '+esc(cur.job)+' yet — the date selector activates automatically once hours come in (pipeline updates Tuesday mornings).</span>';
  return;}
 $('pbFrom').disabled=false;$('pbTo').disabled=false;$('pbApply').disabled=false;
 var pc=cur.posConfirm||{};
 var min=ds[0],max=ds[ds.length-1];
 $('pbClear').classList.toggle('hidden',!cur.posConfirm||!!pc.cleared);
 /* no min/max clamp — period can extend beyond booked days (they just count 0) */
 $('pbFrom').removeAttribute('min');$('pbFrom').removeAttribute('max');
 $('pbTo').removeAttribute('min');$('pbTo').removeAttribute('max');
 if(pc.cleared){
  $('pbFrom').value='';$('pbTo').value='';
  $('pbInfo').innerHTML='<span class="pill zero">hours cleared &mdash; nothing counted</span> <span style="color:#A05248">pick a start &amp; end date to bring the hours back (booked '+esc(min)+' &rarr; '+esc(max)+')</span>';
  return;}
 var from=pc.from||min,to=pc.to||max;
 $('pbFrom').value=from;$('pbTo').value=to;
 $('pbInfo').innerHTML=(cur.posConfirm
   ?'<span class="pill good">&#10003; matching confirmed '+esc(pc.at||'')+'</span>'
   :'<span class="pill crit">not confirmed &mdash; Actual Hrs inactive</span>')
  +' <span style="color:#A05248">hours booked '+esc(min)+' &rarr; '+esc(max)+'</span>';}
$('pbClear').addEventListener('click',function(){if(!cur.posConfirm)return;
 if(!confirm('Clear the timesheet hours from '+cur.job+'? Actual Hrs and the timesheet totals show nothing until you pick a start & end date again. The payroll records themselves are untouched.'))return;
 cur.posConfirm.cleared=true;save();renderAll();});
$('pbApply').addEventListener('click',function(){
 var from=$('pbFrom').value,to=$('pbTo').value;
 if(!from||!to){alert('Pick both a start and an end date first.');return;}
 if(from>to){var t=from;from=to;to=t;}
 openMatch(from,to);   /* always review the positions for the chosen period before it counts */
});
$('pbReview').addEventListener('click',function(){openMatch();});
function drawMatchRows(){var from=$('mmFrom').value,to=$('mmTo').value;
 if(from>to){var t=from;from=to;to=t;}
 var tot=tsTotalsPeriod(cur.job,from,to)||{};
 var cand=lineCand();
 var opts=[],seen={};
 cur.lines.forEach(function(r){var nm=(r.item||'').trim();if(!nm)return;var k=snormJS(nm);if(seen[k])return;seen[k]=1;
   opts.push([k,nm+(r.desc?' ('+r.desc+')':'')]);});
 var prev=(cur.posConfirm&&cur.posConfirm.map)||cur.posMap||{};
 var auto=0,need=0;
 $('mmRows').innerHTML=Object.keys(tot).sort().map(function(pos){
   var ak=autoKeyFor(pos,cand);
   var sel=prev[pos]!=null?prev[pos]:(ak||'');
   var tag;
   if(prev[pos]!=null)tag='<span class="pill info">saved</span>';
   else if(ak){tag='<span class="pill mm-auto">auto</span>';auto++;}
   else{tag='<span class="pill mm-pick">choose</span>';need++;}
   return '<tr><td class="l">'+esc(pos)+' '+tag+'</td><td>'+numf(tot[pos][0])+'</td><td>'+numf(tot[pos][1])+'</td>'+
    '<td class="l"><select data-mm="'+esc(pos)+'" style="background:#fff;border:1px solid var(--line);border-radius:6px;padding:5px 8px;max-width:300px">'+
    '<option value=""'+(sel===''?' selected':'')+'>&mdash; choose &mdash;</option>'+
    '<option value="__ignore"'+(sel==='__ignore'?' selected':'')+'>Not billable &mdash; ignore</option>'+
    opts.map(function(o){return '<option value="'+esc(o[0])+'"'+(sel===o[0]?' selected':'')+'>'+esc(o[1])+'</option>';}).join('')+
    '</select></td></tr>';}).join('')
  ||'<tr><td class="l" colspan="4" style="color:var(--muted)">No hours booked in this period.</td></tr>';
 $('mmStat').innerHTML=auto+' matched automatically'+(need?', <b style="color:var(--warn)">'+need+' need your choice</b>':'')+'.';}
$('mmFrom').onchange=drawMatchRows;$('mmTo').onchange=drawMatchRows;
$('mmCancel').onclick=function(){$('matchModal').classList.add('hidden');};
$('matchModal').addEventListener('click',function(e){if(e.target===this)this.classList.add('hidden');});
$('mmConfirm').onclick=function(){var map={},missing=0;
 document.querySelectorAll('#mmRows select[data-mm]').forEach(function(s){map[s.dataset.mm]=s.value;if(!s.value)missing++;});
 if(missing&&!confirm(missing+' position(s) have no match chosen — their hours will NOT be counted. Continue anyway?'))return;
 var from=$('mmFrom').value,to=$('mmTo').value;if(from>to){var t=from;from=to;to=t;}
 cur.posConfirm={map:map,from:from,to:to,at:new Date().toISOString().slice(0,10)};
 save();$('matchModal').classList.add('hidden');renderAll();};

function renderLines(){var tb=$('lineRows');tb.innerHTML='';
 var eff=effConfirmed();
 cur.lines.forEach(function(r,li){var c=lineCalc(cur,r,li),st=lineStatus(c);var tr=document.createElement('tr');
  var act=actualFor(r,eff),actCell;
  if(act==null)actCell='<td class="calc muted">&mdash;</td>';
  else{var col='var(--muted)',tt='Actual hours from timesheets for this position.';
   if(act>c.invQty+0.5){col='var(--warn)';tt='Timesheets show '+numf(act)+' hrs worked but only '+numf(c.invQty)+' billed — '+numf(act-c.invQty)+' hrs not yet invoiced. ACTION: include them in the next invoice or confirm why they are not billable.';}
   else if(c.invQty>act+0.5){col='var(--crit)';tt='Billed '+numf(c.invQty)+' hrs but timesheets only show '+numf(act)+' worked — '+numf(c.invQty-act)+' hrs over. ACTION: verify with operations before the client queries this line.';}
   actCell='<td class="calc" style="color:'+col+';font-weight:600" title="'+esc(tt)+'">'+numf(act)+'</td>';}
  tr.innerHTML=
   inp(li,'ln','txt',r.ln,52)+inp(li,'item','txt',r.item,160)+inp(li,'desc','txt',r.desc,150)+
   inp(li,'rate','',r.rate,80)+inp(li,'qhrs','',r.qhrs,80)+
   '<td class="calc muted">'+money(c.qval)+'</td>'+
   '<td class="calc muted">'+numf(c.invQty)+'</td>'+actCell+'<td class="calc">'+money(c.invAmt)+'</td>'+
   '<td class="calc">'+numf(c.remQty)+'</td>'+
   '<td class="calc" style="color:'+(c.remAmt<-0.01?'var(--crit)':'var(--ink)')+'">'+money(c.remAmt)+'</td>'+
   '<td class="l"><span class="pill '+st.cls+'">'+st.t+'</span></td>'+
   '<td class="no-print"><button class="rm" data-rm="'+li+'">&times;</button></td>';
  tb.appendChild(tr);});
 tb.querySelectorAll('input').forEach(el=>el.addEventListener('input',function(){var i=+this.dataset.i,f=this.dataset.f;
   if(f==='rate'||f==='qhrs'){cur.lines[i][f]=n(this.value);cur.lines[i]._dirty=true;cur.lines[i].qval=n(cur.lines[i].rate)*n(cur.lines[i].qhrs);}
   else cur.lines[i][f]=this.value;
   save();renderLines();renderInvoices();renderCards();}));
 tb.querySelectorAll('[data-rm]').forEach(b=>b.onclick=function(){cur.lines.splice(+this.dataset.rm,1);save();renderAll();});
 var t=jobTotals(cur),g=n(cur.gst)/100;
 var totAct='';if(eff){var ta=0;for(var k in eff)ta+=eff[k][0]+eff[k][1];totAct=numf(ta);}
 $('lineFoot').innerHTML=
  '<tr><td class="l" colspan="5">Subtotal (ex GST)</td><td>'+money(t.po)+'</td><td></td><td class="calc muted">'+totAct+'</td><td>'+money(t.inv)+'</td><td></td><td>'+money(t.rem)+'</td><td colspan="2"></td></tr>'+
  '<tr class="gstrow"><td class="l" colspan="5">GST ('+numf(cur.gst)+'%)</td><td>'+money(t.po*g)+'</td><td></td><td></td><td>'+money(t.inv*g)+'</td><td colspan="4"></td></tr>'+
  '<tr class="grand"><td class="l" colspan="5">Total (inc GST)</td><td>'+money(t.po*(1+g))+'</td><td></td><td></td><td>'+money(t.inv*(1+g))+'</td><td colspan="4"></td></tr>';
 renderLineHint();
}
function renderLineHint(){var el=$('lineHint');
 if(!TS[cur.job]){el.innerHTML='';return;}
 if(!cur.posConfirm){
  el.innerHTML='<span style="color:var(--warn)">&#9888; Timesheet hours exist for this job, but the position matching has not been confirmed yet — the <b>Actual Hrs</b> column stays empty until you do.</span> <a style="color:var(--steel);cursor:pointer;font-weight:600" onclick="openMatch()">Review &amp; confirm matching</a>';return;}
 if(cur.posConfirm.cleared){
  el.innerHTML='<b>Actual Hrs cleared</b> — no timesheet hours are counted. Pick a start &amp; end date in the red bar above to bring them back.';return;}
 var pc=cur.posConfirm;
 var ign=Object.keys(pc.map||{}).filter(function(p){return pc.map[p]==='__ignore';}).length;
 var non=Object.keys(pc.map||{}).filter(function(p){return !pc.map[p];}).length;
 el.innerHTML='<b>Actual Hrs</b> = timesheet hours confirmed by Finance for <b>'+esc(pc.from)+' &rarr; '+esc(pc.to)+'</b> (confirmed '+esc(pc.at||'')+(ign?(' · '+ign+' ignored'):'')+(non?(' · <span style="color:var(--warn)">'+non+' unassigned</span>'):'')+'). <a style="color:var(--steel);cursor:pointer" onclick="openMatch()">Edit matching / period</a>';}
function inp(i,f,cls,val,w){var t=(f==='ln'||f==='item'||f==='desc')?'text':'number';
  return '<td class="'+(t==='text'?'l':'')+'"><input class="'+cls+'" type="'+t+'"'+(t==='number'?' step="any"':'')+' data-i="'+i+'" data-f="'+f+'" value="'+esc(val)+'" style="max-width:'+w+'px"></td>';}
$('addLine').onclick=function(){cur.lines.push({ln:'',item:'',desc:'',rate:0,qhrs:0,qval:0,_dirty:true});save();renderAll();};

/* ----- invoices ----- */
let openInv=-1;
function renderInvoices(){var tb=$('invRows');tb.innerHTML='';cur.invoices=cur.invoices||[];
 var tot=0;
 cur.invoices.forEach(function(iv,ii){var amt=0;cur.lines.forEach(function(r,li){amt+=n((iv.qty||{})[li])*invPrice(iv,li,r);});tot+=amt;
  var tr=document.createElement('tr');tr.className='inv-row';tr.dataset.ii=ii;
  tr.innerHTML='<td class="l">'+(ii+1)+'</td>'+
   '<td class="l"><input class="txt" data-iv="'+ii+'" data-k="no" value="'+esc(iv.no)+'" style="border:1px solid transparent;background:transparent;padding:4px;border-radius:4px"></td>'+
   '<td class="l"><input class="txt" data-iv="'+ii+'" data-k="range" value="'+esc(iv.range)+'" style="width:200px;border:1px solid transparent;background:transparent;padding:4px;border-radius:4px"></td>'+
   '<td class="calc">'+money(amt)+'</td>'+
   '<td class="l no-print"><button class="rm" data-rmiv="'+ii+'">&times;</button></td>';
  if(openInv===ii)tr.classList.add('inv-open');
  tb.appendChild(tr);
 });
 $('invCount').textContent=cur.invoices.length+' invoice(s)';
 $('invFoot').innerHTML='<tr class="grand"><td class="l" colspan="3">Total invoiced (ex GST)</td><td>'+money(tot)+'</td><td class="no-print"></td></tr>';
 tb.querySelectorAll('.inv-row').forEach(tr=>tr.onclick=function(e){if(e.target.tagName==='INPUT'||e.target.tagName==='BUTTON')return;
   openInv=(openInv===+this.dataset.ii)?-1:+this.dataset.ii;renderInvoices();});
 tb.querySelectorAll('input[data-iv]').forEach(el=>el.addEventListener('input',function(){cur.invoices[+this.dataset.iv][this.dataset.k]=this.value;save();renderInvEditor();}));
 tb.querySelectorAll('[data-rmiv]').forEach(b=>b.onclick=function(e){e.stopPropagation();cur.invoices.splice(+this.dataset.rmiv,1);openInv=-1;save();renderAll();});
 renderInvEditor();
}
function renderInvEditor(){var ed=$('invEditor');
 if(openInv<0||!cur.invoices[openInv]){ed.classList.add('hidden');ed.innerHTML='';return;}
 var ii=openInv, iv=cur.invoices[ii];
 function rowOf(r,li,cat){return '<label class="qedit"><span class="ql">'+esc(r.ln)+' &nbsp;'+esc(r.item||'')+'</span>'+
   '<input type="number" step="any" inputmode="decimal" data-qiv="'+ii+'" data-ql="'+li+'" data-cat="'+cat+'" value="'+esc((iv.qty||{})[li]||'')+'" placeholder="0"></label>';}
 var cats={DAY:{rows:[],tot:0},NIGHT:{rows:[],tot:0},ASSET:{rows:[],tot:0},OTHER:{rows:[],tot:0}};
 cur.lines.forEach(function(r,li){if(!(r.ln||r.item))return;
   var d=String(r.desc||'').toUpperCase();
   var c=d.indexOf('NIGHT')>=0?'NIGHT':(d.indexOf('ASSET')>=0||d.indexOf('OTHER')>=0)?'ASSET':d.indexOf('DAY')>=0?'DAY':'OTHER';
   cats[c].rows.push(rowOf(r,li,c));cats[c].tot+=n((iv.qty||{})[li]);});
 var body=[['DAY','&#9728;&#65039; Day Shift'],['NIGHT','&#127769; Night Shift'],['ASSET','&#128736;&#65039; Assets &amp; Other Costs'],['OTHER','Other']]
   .filter(function(g){return cats[g[0]].rows.length;})
   .map(function(g){return '<div class="qcat">'+g[1]+' <span style="font-weight:400;color:var(--muted)">('+cats[g[0]].rows.length+')</span></div>'+
     '<div class="qgrid">'+cats[g[0]].rows.join('')+
     '<div class="qedit qtotal"><span class="ql">Total Hrs</span><b class="qtv" id="qtot'+g[0]+'">'+numf(cats[g[0]].tot)+'</b></div></div>';}).join('');
 ed.classList.remove('hidden');
 ed.innerHTML='<div class="qhead" style="display:flex;align-items:center;gap:12px">Quantities billed on invoice '+(iv.no?('#'+esc(iv.no)):('#'+(ii+1)))+(iv.range?' · '+esc(iv.range):'')+
   '<span class="spacer" style="flex:1"></span><button class="ghost no-print" id="qclear" style="border-color:#E9C4BE;color:var(--crit);padding:5px 12px">&#10006; Clear hours</button></div>'+body;
 $('qclear').onclick=function(){
  if(!confirm('Clear ALL quantities entered on invoice '+(iv.no?('#'+iv.no):('#'+(ii+1)))+'? The line items and prices stay — only the billed hours go back to 0.'))return;
  iv.qty={};save();renderInvoices();renderLines();renderCards();};
 ed.querySelectorAll('input[data-qiv]').forEach(el=>el.addEventListener('input',function(){var iv2=+this.dataset.qiv,li=+this.dataset.ql;
   var IV=cur.invoices[iv2];IV.qty=IV.qty||{};IV.price=IV.price||{};
   IV.qty[li]=n(this.value);if(IV.price[li]==null)IV.price[li]=n(cur.lines[li].rate);
   save();
   // update the invoice row amount + line/cards without rebuilding the editor (keep focus)
   var amt=0;cur.lines.forEach(function(r,l){amt+=n((IV.qty||{})[l])*invPrice(IV,l,r);});
   var cell=$('invRows').children[iv2];if(cell)cell.querySelectorAll('td')[3].textContent=money(amt);
   var t=0;cur.invoices.forEach(function(v){cur.lines.forEach(function(r,l){t+=n((v.qty||{})[l])*invPrice(v,l,r);});});
   $('invFoot').innerHTML='<tr class="grand"><td class="l" colspan="3">Total invoiced (ex GST)</td><td>'+money(t)+'</td><td class="no-print"></td></tr>';
   // live per-group Total Hrs
   var tots={DAY:0,NIGHT:0,ASSET:0,OTHER:0};
   ed.querySelectorAll('input[data-qiv]').forEach(function(inp){tots[inp.dataset.cat]=(tots[inp.dataset.cat]||0)+n(inp.value);});
   ['DAY','NIGHT','ASSET','OTHER'].forEach(function(c){var s=document.getElementById('qtot'+c);if(s)s.textContent=numf(tots[c]);});
   renderLines();renderCards();}));
}
$('addInv').onclick=function(){cur.invoices=cur.invoices||[];cur.invoices.push({no:'',range:'',qty:{}});openInv=cur.invoices.length-1;save();renderInvoices();};

function renderCards(){var t=jobTotals(cur),s=jobStatus(cur);
 $('jobCards').innerHTML=
  card('Quote / PO Value',money(t.po),'ex GST · client cap','accent')+
  card('Invoiced',money(t.inv),numf(t.pct.toFixed(1))+'% of PO',t.pct>=99.5?'good':'')+
  card('Remaining',money(t.rem),t.over>0?(t.over+' line(s) over PO'):'still to invoice',t.over>0?'crit':(t.pct>=90?'warn':''))+
  card('Status',s.t,(cur.invoices||[]).length+' invoice(s)',s.cls==='crit'?'crit':(s.cls==='good'?'good':''));
 if(typeof renderIssues==='function')renderIssues();
}
function renderCloud(){var el=$('cloudRef');var c=CLOUD[cur.job];
 if(!c){el.classList.add('hidden');el.textContent='';return;}
 el.classList.remove('hidden');
 if(c.test){el.innerHTML='<b>&#9888; Calculator note:</b> the saved online quote for '+esc(cur.job)+' is <b>test data</b> — ignore for finance.';return;}
 var t=jobTotals(cur);
 var head=[];
 if(c.qv)head.push('Online quote <b>'+money(c.qv)+'</b>');
 if(c.pv)head.push('recorded PO <b>'+money(c.pv)+'</b>');
 if(c.status)head.push('status <b>'+esc(c.status)+'</b>');
 var line='<b>&#9729;&#65039; Cloud quote system:</b> '+head.join(' &nbsp;·&nbsp; ');
 if(c.grand){line+='<br><span style="color:var(--muted)">Saved quote detail: Labour '+money(c.labour)+' · '+(c.pers||0)+' personnel · '+(c.ds_sh||0)+' day / '+(c.ns_sh||0)+' night shifts'+(c.file?(' — '+esc(c.file)):'')+(c.quoted_at?(' ('+esc(c.quoted_at)+')'):'')+'</span>';}
 if(c.qv){var diff=t.po-n(c.qv);line+='<br>PO tracker here (<b>'+money(t.po)+'</b>) vs online quote (<b>'+money(c.qv)+'</b>): <b style="color:'+(Math.abs(diff)>1?'var(--warn)':'var(--good)')+'">'+(diff>=0?'+':'')+money(diff)+'</b> difference'+(Math.abs(diff)<=1?' &#10003;':'');}
 if(c.asof)line+=' <span style="color:var(--muted)">· snapshot as of '+esc(c.asof)+'</span>';
 el.innerHTML=line;}

/* ----- timesheet actuals ----- */
function renderTS(){var d=TS[cur.job];
 if(!d){$('tsPanel').classList.add('hidden');return;}
 $('tsPanel').classList.remove('hidden');
 $('tsWeek').classList.add('hidden');           /* superseded by the red date-range bar */
 var pc=cur.posConfirm||{};
 if(pc.cleared){$('tsWk').textContent='cleared';
  $('tsBody').innerHTML='<div class="hint" style="margin:0">&#10006; Hours cleared by Finance — pick a start &amp; end date in the red bar above to show and count them again.</div>';
  return;}
 drawTS(pc.from||null,pc.to||null);
}
function posMapUI(){if(!TS[cur.job])return '';
 if(!cur.posConfirm)return '<div style="border:1px solid #E4D5A8;border-left:4px solid var(--warn);background:var(--warn-bg);border-radius:8px;padding:12px 14px;margin-bottom:14px">'+
  '<b>&#9888; Position matching not confirmed.</b> Review how these timesheet positions map to the quote lines — Actual Hrs stay empty until you confirm. '+
  '<a style="color:var(--steel);cursor:pointer;font-weight:700" onclick="openMatch()">Review &amp; confirm now</a></div>';
 var pc=cur.posConfirm;
 return '<div class="hint" style="margin:0 0 12px">&#10003; Matching confirmed for <b>'+esc(pc.from)+' &rarr; '+esc(pc.to)+'</b> ('+esc(pc.at||'')+'). <a style="color:var(--steel);cursor:pointer" onclick="openMatch()">Edit matching / period</a></div>';}
function drawTS(from,to){var d=TS[cur.job];var rows=[];
 Object.keys(d).forEach(function(dt){if(from&&dt<from)return;if(to&&dt>to)return;rows=rows.concat(d[dt]);});
 $('tsWk').textContent=(from||to)?((from||'start')+' → '+(to||'now')):'all dates';
 var agg={},td=0,tn=0;
 var map=(cur.posConfirm&&cur.posConfirm.map)||{};
 rows.forEach(function(r){var e=agg[r.pos]=agg[r.pos]||{ds:0,ns:0};e.ds+=n(r.ds);e.ns+=n(r.ns);});
 var ks=Object.keys(agg).sort();
 var h=posMapUI();
 h+='<div class="table-scroll"><table><thead><tr><th class="l">Position</th><th>Day Hrs</th><th>Night Hrs</th><th>Total</th><th class="no-print"></th></tr></thead><tbody>';
 if(ks.length)ks.forEach(function(p){var a=agg[p];var ex=map[p]==='__ignore';
   if(!ex){td+=a.ds;tn+=a.ns;}
   h+='<tr'+(ex?' style="opacity:.5"':'')+'><td class="l"'+(ex?' style="text-decoration:line-through"':'')+'>'+esc(p)+(ex?' <span class="pill zero">excluded</span>':'')+'</td>'+
    '<td>'+numf(a.ds)+'</td><td>'+numf(a.ns)+'</td><td>'+numf(a.ds+a.ns)+'</td>'+
    '<td class="l no-print">'+(cur.posConfirm?(ex
      ?'<a style="color:var(--steel);cursor:pointer;font-size:12px" data-restore="'+esc(p)+'">restore</a>'
      :'<button class="rm" data-excl="'+esc(p)+'" title="Exclude these hours — they stop counting in Actual Hrs and the totals">&times;</button>'):'')+'</td></tr>';});
 else h+='<tr><td class="l" colspan="5" style="color:var(--muted)">No timesheet hours in this period.</td></tr>';
 h+='</tbody><tfoot><tr class="grand"><td class="l">Total actual (excluded not counted)</td><td>'+numf(td)+'</td><td>'+numf(tn)+'</td><td>'+numf(td+tn)+'</td><td class="no-print"></td></tr></tfoot></table></div>'+
  '<div class="hint">Actual hours booked to <b>Project = '+esc(cur.job)+'</b> from the Azure weekly pipeline (merged.parquet), <b>de-duplicated</b> for the roster fan-out issue. &times; excludes a position from all Actual-Hrs maths (restore any time) — the underlying payroll record is untouched.</div>';
 $('tsBody').innerHTML=h;
 $('tsBody').querySelectorAll('[data-excl]').forEach(function(b){b.onclick=function(){
   cur.posConfirm.map[this.dataset.excl]='__ignore';save();renderAll();};});
 $('tsBody').querySelectorAll('[data-restore]').forEach(function(b){b.onclick=function(){
   var p=this.dataset.restore;var k=autoKeyFor(p,lineCand());
   cur.posConfirm.map[p]=k||'';save();renderAll();};});
}
/* ----- per-job PO PDF attachments (IndexedDB — bigger + binary-safe vs localStorage) ----- */
function idb(){return new Promise(function(res,rej){var q=indexedDB.open('demo_po_files',1);
 q.onupgradeneeded=function(e){e.target.result.createObjectStore('files',{keyPath:'id',autoIncrement:true}).createIndex('sheet','sheet');};
 q.onsuccess=function(e){res(e.target.result);};q.onerror=function(){rej(q.error);};});}
function poDocAddLocal(file){return file.arrayBuffer().then(function(buf){return idb().then(function(db){
 return new Promise(function(res,rej){var tx=db.transaction('files','readwrite');
  tx.objectStore('files').add({sheet:cur.sheet,name:file.name,size:file.size,at:new Date().toISOString().slice(0,10),data:buf});
  tx.oncomplete=res;tx.onerror=function(){rej(tx.error);};});});});}
function poDocAdd(file){var path='docs/'+cur.sheet+'/'+Date.now()+'_'+file.name;
 return cloudPutBlob(path,file,'application/pdf')
  .catch(function(){return poDocAddLocal(file);});}   /* offline -> keep on this device */
function poDocList(sheet){return idb().then(function(db){return new Promise(function(res){var out=[];
 var cr=db.transaction('files').objectStore('files').index('sheet').openCursor(IDBKeyRange.only(sheet));
 cr.onsuccess=function(e){var c=e.target.result;if(c){out.push(c.value);c.continue();}else res(out);};
 cr.onerror=function(){res(out);};});});}
function poDocDel(id){return idb().then(function(db){return new Promise(function(res){
 var tx=db.transaction('files','readwrite');tx.objectStore('files').delete(id);tx.oncomplete=res;});});}
function poDocGet(id){return idb().then(function(db){return new Promise(function(res){
 var g=db.transaction('files').objectStore('files').get(id);g.onsuccess=function(){res(g.result);};g.onerror=function(){res(null);};});});}
function fmtKB(b){return b>1048576?(b/1048576).toFixed(1)+' MB':Math.round(b/1024)+' KB';}
function poDocRows(files){return '<div class="table-scroll"><table><thead><tr><th class="l">File</th><th class="l">Added</th><th>Size</th><th class="l no-print"></th></tr></thead><tbody>'+
 files.map(function(f,i){return '<tr><td class="l" style="color:var(--steel);cursor:pointer;font-weight:600" data-view="'+i+'">&#128196; '+esc(f.disp)+(f.local?' <span class="pill zero">this device only</span>':'')+'</td>'+
  '<td class="l">'+esc(f.at)+'</td><td>'+fmtKB(f.size)+'</td>'+
  '<td class="l no-print"><button class="ghost" data-use="'+i+'" style="border-color:var(--line);color:var(--steel);padding:4px 9px">Extract PO lines</button> <button class="rm" data-del="'+i+'">&times;</button></td></tr>';}).join('')+
 '</tbody></table></div>';}
function renderPoDocs(){if(!cur)return;var sheet=cur.sheet;
 var pCloud=cloudList('docs/'+sheet+'/').catch(function(){return [];});
 var pLocal=poDocList(sheet).catch(function(){return [];});
 Promise.all([pCloud,pLocal]).then(function(res){if(!cur||cur.sheet!==sheet)return;
  var files=res[0].map(function(b){var base=b.name.split('/').pop();
    return {kind:'cloud',path:b.name,disp:base.replace(/^\d+_/,''),size:b.size,
      at:(b.modified?new Date(b.modified).toISOString().slice(0,10):''),local:false};});
  res[1].forEach(function(r){files.push({kind:'idb',id:r.id,disp:r.name,size:r.size,at:r.at,local:true,data:r.data});});
  $('poDocCount').textContent=files.length+' file(s)';
  $('poDocList').innerHTML=files.length?poDocRows(files):'<div class="hint" style="margin:0">No PO document attached to this job yet.</div>';
  function getBlob(f){return f.kind==='cloud'
    ?fetch(cu(f.path)).then(function(r){if(!r.ok)throw new Error('download failed');return r.blob();})
    :Promise.resolve(new Blob([f.data],{type:'application/pdf'}));}
  $('poDocList').querySelectorAll('[data-view]').forEach(function(el){el.onclick=function(){
   var f=files[+this.dataset.view];
   if(f.kind==='cloud')window.open(cu(f.path),'_blank');
   else window.open(URL.createObjectURL(new Blob([f.data],{type:'application/pdf'})),'_blank');};});
  $('poDocList').querySelectorAll('[data-del]').forEach(function(el){el.onclick=function(){
   var f=files[+this.dataset.del];
   if(!confirm('Remove '+f.disp+' from this job'+(f.local?'':' for the whole team')+'?'))return;
   Promise.resolve(f.kind==='cloud'?cloudDel(f.path):poDocDel(f.id)).then(renderPoDocs);};});
  $('poDocList').querySelectorAll('[data-use]').forEach(function(el){el.onclick=function(){
   var f=files[+this.dataset.use];
   getBlob(f).then(function(blob){return extractPO(blob,function(t){setSync('&#128269; '+t);});}).then(function(po){
     if(!po.items.length){alert('No PO line items found in this PDF (is it the standard PO layout?).');return;}
     applyParsedPO(po,f.disp);
   }).catch(function(err){alert('Could not read this PDF: '+(err.message||err));});};});
 });}
(function(){var dz=$('poDocDrop'),fi=$('poDocFile');
 dz.onclick=function(){fi.click();};
 ['dragover','dragenter'].forEach(function(e){dz.addEventListener(e,function(ev){ev.preventDefault();dz.classList.add('hot');});});
 ['dragleave','drop'].forEach(function(e){dz.addEventListener(e,function(ev){ev.preventDefault();dz.classList.remove('hot');});});
 function addAll(list){var arr=[].slice.call(list||[]).filter(function(f){return /pdf$/i.test(f.name)||f.type==='application/pdf';});
  if(!arr.length)return;
  arr.reduce(function(p,f){return p.then(function(){return poDocAdd(f);});},Promise.resolve()).then(renderPoDocs);}
 dz.addEventListener('drop',function(ev){addAll(ev.dataTransfer.files);});
 fi.onchange=function(e){addAll(e.target.files);fi.value='';};})();

$('reset').onclick=function(){if(confirm('Reset '+cur.job+' to the workbook values? Your edits for this sheet are lost.')){localStorage.removeItem(keyFor(cur.sheet));openJob(cur.sheet);}};
$('archJob').onclick=function(){var toArch=!cur.archived;
 if(!confirm(toArch
   ?('Archive '+cur.job+'? It is hidden from the portfolio list and totals — tick "show archived / OLD" on the portfolio to see it again, then Unarchive any time.')
   :('Unarchive '+cur.job+'? It goes back into the active portfolio list and totals.')))return;
 cur.archived=toArch;save();syncMeta();
 if(toArch)showDash();};
$('delJob').onclick=function(){if(!cur.imported)return;
 if(!confirm('Delete '+cur.job+' ('+(cur.proj||'')+')? This removes the job and all its data for the whole team.'))return;
 var sheet=cur.sheet;
 localStorage.removeItem(keyFor(sheet));
 localStorage.setItem('demo_imported_index',JSON.stringify(loadImported().filter(function(m){return m.sheet!==sheet;})));
 clearTimeout(_syncTimers[sheet]);cloudDel('state/'+sheet+'.json');pushImportedIndex();
 cloudList('docs/'+sheet+'/').then(function(bs){bs.forEach(function(b){cloudDel(b.name);});}).catch(function(){});
 var i=JOBS.findIndex(function(j){return j.sheet===sheet;});if(i>=0)JOBS.splice(i,1);
 byId=defaultBy();jobSelOpts();qregOptions();cur=null;showDash();};

/* ----- export current view ----- */
$('csv').onclick=function(){var rows,head,name;
 if($('detail').classList.contains('hidden')){
   head=['Job','Project','Client','PO ex GST','Invoiced','Remaining','% Inv','#Inv','Online Quote','Status'];
   rows=dashData().map(d=>[d.j.job,d.j.proj,d.j.client,d.po.toFixed(2),d.inv.toFixed(2),d.rem.toFixed(2),d.pct.toFixed(1),d.ninv,(d.quote!==''?d.quote.toFixed(2):''),d.status]);name='Portfolio';
 }else{head=['Line','Item','Description','Rate','Quoted Hrs','Quote/PO $','Invoiced Qty','Actual Hrs','Invoiced $','Remaining Qty','Remaining $'];
   var effX=effConfirmed();
   rows=cur.lines.map(function(r,li){var c=lineCalc(cur,r,li);var a=actualFor(r,effX);
     return [r.ln,r.item,r.desc,n(r.rate),n(r.qhrs),c.qval.toFixed(2),c.invQty,(a==null?'':a),c.invAmt.toFixed(2),c.remQty,c.remAmt.toFixed(2)];});name=cur.job;}
 var csv=[head].concat(rows).map(row=>row.map(x=>{x=(x==null?'':String(x));return /[",\n]/.test(x)?'"'+x.replace(/"/g,'""')+'"':x;}).join(',')).join('\r\n');
 var b=new Blob(['﻿'+csv],{type:'text/csv'});var a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=name+'.csv';a.click();};
$('prt').onclick=()=>window.print();
$('saveNow').onclick=function(){var btn=this;btn.disabled=true;setSync('&#9729;&#65039; saving&hellip;');
 flushAllSaves().then(function(){syncOK=true;btn.disabled=false;
   setSync('<span style="color:#8FE3B0">&#10003; all changes saved to the shared store '+stamp()+'</span>');})
 .catch(function(){syncOK=false;btn.disabled=false;
   setSync('<span style="color:#F5C063">&#9888; cloud unreachable — saved on this device only</span>');
   alert('Could not reach the shared cloud store right now.\n\nYour changes ARE saved on this device and will upload automatically once the connection is back (or press Save again).');});};

/* ================= IMPORT PO PDF ================= */
pdfjsLib.GlobalWorkerOptions.workerSrc=(function(){var bin=atob(PDFW_B64);var a=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)a[i]=bin.charCodeAt(i);
  return URL.createObjectURL(new Blob([a],{type:'text/javascript'}));})();
let lastPO=null;
/* Azure Document Intelligence OCR fallback for scanned (image-only) PDFs. F0 free tier: 500 pages/month. */
const OCR_EP="__OCREP__", OCR_KEY="__OCRKEY__";
async function ocrAnalyze(buf,onStatus){
  if(!OCR_EP||!OCR_KEY)throw new Error('This looks like a scanned PDF and OCR is not configured.');
  if(onStatus)onStatus('Scanned PDF detected &mdash; reading it with Azure OCR&hellip;');
  const r=await fetch(OCR_EP+'formrecognizer/documentModels/prebuilt-layout:analyze?api-version=2023-07-31',
    {method:'POST',headers:{'Ocp-Apim-Subscription-Key':OCR_KEY,'Content-Type':'application/pdf'},body:buf});
  if(!r.ok)throw new Error('OCR start failed ('+r.status+')');
  const op=r.headers.get('operation-location')||r.headers.get('Operation-Location');
  if(!op)throw new Error('OCR gave no operation location');
  for(let i=0;i<80;i++){
    await new Promise(res=>setTimeout(res,1500));
    const g=await fetch(op,{headers:{'Ocp-Apim-Subscription-Key':OCR_KEY}});
    const j=await g.json();
    if(j.status==='succeeded')return j.analyzeResult||{};
    if(j.status==='failed')throw new Error('OCR failed on this document');
    if(onStatus&&i%2)onStatus('OCR running&hellip; '+Math.round(i*1.5)+'s');
  }
  throw new Error('OCR timed out');
}
/* Parse the OCR LAYOUT result: each PO line is a little table (Line #|...|Qty|Unit Price|Subtotal).
   Descriptions sit in the text as "<desc>\nGeneric Service", in document order. */
function parsePOLayout(ar){
  const num=s=>parseFloat(String(s).replace(/[^0-9.\-]/g,''))||0;
  const items=[];
  const lines=(ar.content||'').split('\n');
  const descs=[];
  for(let i=1;i<lines.length;i++){
    if(/^Generic Service/i.test(lines[i].trim())&&!/^Generic/i.test(lines[i-1].trim())){
      var d=lines[i-1].trim();
      if(/^Line #/i.test(d)&&i>=2)d=lines[i-2].trim();
      descs.push(d.replace(/^Line #\s*[\d.]*\s*/i,''));}}
  (ar.tables||[]).forEach(function(t){
    const hdr={};
    t.cells.filter(c=>c.rowIndex===0).forEach(function(c){const h=c.content.toLowerCase();
      if(h.indexOf('line #')>=0)hdr.line=c.columnIndex;
      else if(h.indexOf('qty')>=0)hdr.qty=c.columnIndex;
      else if(h.indexOf('price')>=0)hdr.price=c.columnIndex;
      else if(h.indexOf('subtotal')>=0)hdr.sub=c.columnIndex;});
    if(hdr.line==null||hdr.sub==null)return;
    const cell=(r,c)=>{const x=t.cells.find(cc=>cc.rowIndex===r&&cc.columnIndex===c);return x?x.content.trim():'';};
    for(let r=1;r<t.rowCount;r++){
      const ln=cell(r,hdr.line);
      if(!/^\d+\.\d+$/.test(ln))continue;
      const qm=cell(r,hdr.qty).match(/([\d,.]+)\s*\((\w+)\)/);
      items.push({line:ln,qty:qm?num(qm[1]):num(cell(r,hdr.qty)),unit:qm?qm[2]:'',
        rate:num(cell(r,hdr.price)),subtotal:num(cell(r,hdr.sub)),desc:''});}});
  items.forEach(function(it,i){it.desc=(descs[i]||'').replace(/\s+/g,' ').trim();});
  const g=re=>{const m=(ar.content||'').match(re);return m?m[1].trim():'';};
  return {po:g(/Purchase Order:?\s*(?:\(New\))?\s*(\d{8,12})/)||g(/\(New\)\s*(\d{8,12})/)||g(/\b(30\d{8})\b/),
    contract:g(/(CW\d+)/),amount:g(/Amount:\s*\$\s*([\d,]+\.\d+)/),
    buyer:g(/CLIENT-CONTACT\s+([A-Za-z][A-Za-z .]+?)\s+Email/i),email:g(/([\w.]+@example\.com)/i),
    need_by:'',items:items,subtotal:items.reduce((a,x)=>a+x.subtotal,0),ocr:true};
}
async function extractPO(file,onStatus){
  const buf=await file.arrayBuffer();
  const ocrBuf=buf.slice(0);                       /* pdf.js may detach the buffer */
  let text='';
  try{
    const pdf=await pdfjsLib.getDocument({data:buf}).promise;
    for(let p=1;p<=pdf.numPages;p++){const pg=await pdf.getPage(p);const c=await pg.getTextContent();text+=' '+c.items.map(i=>i.str).join(' ');}
  }catch(e){text='';}
  if(text.replace(/\s+/g,'').length<200){          /* no real text layer -> scanned -> OCR layout */
    const ar=await ocrAnalyze(ocrBuf,onStatus);
    return parsePOLayout(ar);
  }
  return parsePO(text);
}
function parsePO(t){
  const num=s=>parseFloat(String(s).replace(/,/g,''))||0;
  const g=(re)=>{const m=t.match(re);return m?m[1].trim():'';};
  const items=[];
  const re=/(\d+\.\d+)\s+(?:Service\s+)?([\d,]+\.?\d*)\s*\((\w+)\)\s*\$([\d,]+\.\d+)\s*AUD\s*\$([\d,]+\.\d+)\s*AUD\s+([A-Za-z0-9][^$]*?)\s+Generic\s+[Ss]ervice/gi;
  let m;while((m=re.exec(t))){var d=m[6].replace(/\s+/g,' ').replace(/(\s+Service)+$/i,'').trim();
    items.push({line:m[1],qty:num(m[2]),unit:m[3],rate:num(m[4]),subtotal:num(m[5]),desc:d});}
  return {po:g(/Purchase Order:\s*(\d+)/),contract:g(/(CW\d+)/),amount:g(/Amount:\s*\$\s*([\d,]+\.\d+)/),
    buyer:g(/CLIENT-CONTACT\s+([A-Za-z][A-Za-z .]+?)\s+Email/),email:g(/Email:\s*([\w.]+@example\.com)/),
    need_by:g(/Subtotal\s+Tax\s+\d+\s+\d+\s+(?:Service\s+)?(\d{1,2}\s+\w{3}\s+\d{4})/),
    items:items,subtotal:items.reduce((a,x)=>a+x.subtotal,0)};
}
function shiftOf(ln){var p=String(ln).split('.')[0];return p==='10'?'Day Shift':p==='20'?'Night Shift':p==='30'?'Asset':'';}
function poToLines(po){return po.items.map(it=>({ln:it.line,item:it.desc,desc:shiftOf(it.line),rate:it.rate,qhrs:it.qty,qval:it.subtotal,_dirty:true,invAmt:0,invTot:0}));}

/* ----- apply a parsed PO to the open job -----
   same PO number  -> revision: replace, invoiced qty follows its Line # onto the new lines
   different / none -> ask finance: append (variation PO) or replace */
function poNumOf(x){return String(x==null?'':x).replace(/\D/g,'');}
function poReplaceLines(po){
 var old=cur.lines,fresh=poToLines(po);
 var lnIdx={};fresh.forEach(function(r,i){var k=String(r.ln==null?'':r.ln).trim();if(k&&lnIdx[k]==null)lnIdx[k]=i;});
 var dropped={};
 (cur.invoices||[]).forEach(function(iv){var q=iv.qty||{},nq={};
  Object.keys(q).forEach(function(li){if(!n(q[li]))return;var r=old[+li];
   var ni=(r&&r.ln!=null)?lnIdx[String(r.ln).trim()]:undefined;
   if(ni==null){if(r)dropped[String(r.ln||'?')+'  '+(r.item||'')]=1;return;}
   nq[ni]=n(nq[ni])+n(q[li]);});
  iv.qty=nq;});
 cur.lines=fresh;if(po.po)cur.po_no=po.po;if(po.contract)cur.contract=po.contract;
 var gone=Object.keys(dropped);
 if(gone.length)alert('Heads up — these line(s) had invoiced qty but are not in the new PO version, so that qty was removed:\n\n'+gone.join('\n'));
 save();renderAll();syncMeta();window.scrollTo(0,0);
}
function poAppendLines(po){
 cur.lines=cur.lines.concat(poToLines(po));
 if(po.po){if(!cur.po_no)cur.po_no=po.po;else if(String(cur.po_no).indexOf(po.po)<0)cur.po_no=String(cur.po_no)+' + '+po.po;}
 save();renderAll();syncMeta();window.scrollTo(0,0);
}
var _pamPO=null;
function pamClose(){$('poApplyModal').classList.add('hidden');_pamPO=null;}
function applyParsedPO(po,src){
 var same=poNumOf(po.po)&&poNumOf(po.po)===poNumOf(cur.po_no);
 if(same){
  if(confirm('This looks like a REVISED version of PO '+po.po+' (same PO number as this job).\n\nReplace the current '+cur.lines.length+' line(s) with the '+po.items.length+' line(s) parsed from '+src+'?\nParsed subtotal: '+money(po.subtotal)+'\n\nInvoiced quantities you have already entered follow their Line # onto the new lines; any invoiced line missing from the new version is flagged.'))poReplaceLines(po);
  return;
 }
 _pamPO=po;
 $('pamJob').textContent=cur.job;
 $('pamInfo').textContent=src+' — '+po.items.length+' line item(s), subtotal '+money(po.subtotal)+(po.po?(', PO number '+po.po):', no PO number detected')+(cur.po_no?('. This job currently has PO '+cur.po_no+'.'):'');
 $('pamMsg').innerHTML=
  (po.po&&cur.po_no?'<p style="margin:0 0 12px;color:var(--warn);font-weight:600">The parsed PO number is different from the one on this job &mdash; it may be an additional / variation PO rather than a re-issue.</p>':'')+
  '<p style="margin:0 0 8px"><b>&#65291; Append</b> &mdash; keep the current '+cur.lines.length+' line(s) and add the '+po.items.length+' parsed line(s) below them. Use for an <b>additional / variation PO</b>. Invoiced quantities already entered are untouched.</p>'+
  '<p style="margin:0"><b>Replace</b> &mdash; discard the current line(s) and keep only the parsed ones. Use when the client <b>re-issued the whole PO</b>. Invoiced quantities follow their Line # onto the new lines; invoiced lines that disappear are flagged.</p>';
 $('poApplyModal').classList.remove('hidden');
}
$('pamCancel').onclick=pamClose;
$('poApplyModal').addEventListener('click',function(e){if(e.target===this)pamClose();});
$('pamAppend').onclick=function(){var po=_pamPO;pamClose();if(po)poAppendLines(po);};
$('pamReplace').onclick=function(){var po=_pamPO;pamClose();if(po)poReplaceLines(po);};

const drop=$('drop'),poFile=$('poFile');
drop.onclick=()=>poFile.click();
['dragover','dragenter'].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.add('hot');}));
['dragleave','drop'].forEach(e=>drop.addEventListener(e,ev=>{ev.preventDefault();drop.classList.remove('hot');}));
drop.addEventListener('drop',ev=>{const f=ev.dataTransfer.files[0];if(f)handlePO(f);});
poFile.onchange=e=>{const f=e.target.files[0];if(f)handlePO(f);};
async function handlePO(file){
  $('impStatus').innerHTML='Reading <b>'+esc(file.name)+'</b>…';$('impResult').classList.add('hidden');$('impDone').textContent='';
  try{const po=await extractPO(file,function(t){$('impStatus').innerHTML=t;});lastPO=po;
    if(!po.items.length){$('impStatus').innerHTML='<span style="color:var(--crit)">No PO line items found — is this the standard PO layout?</span>';return;}
    $('impStatus').innerHTML='Parsed <b>'+po.items.length+'</b> line items from <b>'+esc(file.name)+'</b>.';
    $('impHd').innerHTML=[['PO Number',po.po],['Contract',po.contract],['Buyer',po.buyer],['Buyer Email',po.email],['Need By',po.need_by],['PO Amount',po.amount?('$'+po.amount):'']]
      .map(f=>'<div class="f"><b>'+f[0]+'</b>'+(esc(f[1])||'—')+'</div>').join('');
    $('impRows').innerHTML=po.items.map(it=>'<tr><td class="l">'+esc(it.line)+'</td><td class="l">'+esc(it.desc)+'</td><td class="l">'+shiftOf(it.line)+'</td><td>'+numf(it.qty)+'</td><td class="l">'+esc(it.unit)+'</td><td>'+money(it.rate)+'</td><td>'+money(it.subtotal)+'</td></tr>').join('');
    $('impFoot').innerHTML='<tr class="grand"><td class="l" colspan="6">Subtotal (ex GST)</td><td>'+money(po.subtotal)+'</td></tr>';
    $('impTarget').innerHTML=activeListAll().map(j=>'<option value="'+esc(j.sheet)+'">'+esc(j.job)+(j.variant?' ('+j.variant+')':'')+'</option>').join('');
    $('impResult').classList.remove('hidden');
  }catch(err){$('impStatus').innerHTML='<span style="color:var(--crit)">Could not read this PDF: '+esc(err.message||err)+'</span>';}
}
$('impNew').onclick=function(){if(!lastPO)return;var po=lastPO;var sheet='PO '+(po.po||('import-'+Date.now()));
  var job={sheet:sheet,job:po.po||sheet,client:'Example Mining Co',po_no:po.po,contract:po.contract,date_recv:po.need_by||'',
    rep:'',proj:'Imported PO '+(po.po||''),contact:po.buyer,phone:'',email:po.email,
    po_val:round2(po.subtotal),invoiced:0,remaining:round2(po.subtotal),gst:10,archived:false,variant:'',hdr_blank:false,imported:true,
    lines:poToLines(po),invoices:[],_po_ok:true,_inv_ok:true};
  saveImported(job);openJob(sheet);
};
$('impMerge').onclick=function(){if(!lastPO)return;var sheet=$('impTarget').value;var st=load(sheet);
  st.lines=poToLines(lastPO);if(lastPO.po)st.po_no=lastPO.po;if(lastPO.contract)st.contract=lastPO.contract;
  localStorage.setItem(keyFor(sheet),JSON.stringify(st));
  $('impDone').textContent='✓ Merged into '+sheet;openJob(sheet);
};
function round2(x){return Math.round(x*100)/100;}
function saveImported(job){job._saved_at=new Date().toISOString();
  localStorage.setItem(keyFor(job.sheet),JSON.stringify(job));scheduleCloudSave(job.sheet);
  var idx=loadImported().filter(m=>m.sheet!==job.sheet);idx.push(job);localStorage.setItem('demo_imported_index',JSON.stringify(idx));
  pushImportedIndex();
  if(!JOBS.find(j=>j.sheet===job.sheet)){job._i=JOBS.length;JOBS.push(job);}byId=defaultBy();jobSelOpts();}
function loadImported(){try{return JSON.parse(localStorage.getItem('demo_imported_index'))||[];}catch(e){return[];}}
function mergeImported(){loadImported().forEach(m=>{if(!JOBS.find(j=>j.sheet===m.sheet)){m._i=JOBS.length;JOBS.push(m);}});byId=defaultBy();}

/* ================= CREATE NEW JOB FROM ONLINE QUOTE ================= */
function trackedIds(){var s={};JOBS.forEach(function(j){s[(j.job||'').toUpperCase()]=1;});return s;}
function qregOptions(){var q=($('qregSearch').value||'').trim().toLowerCase();var t=trackedIds();
 var list=QREG.filter(function(r){return r.id&&!t[r.id.toUpperCase()];});
 if(q)list=list.filter(function(r){return (r.id+' '+r.title+' '+r.client+' '+r.status).toLowerCase().indexOf(q)>=0;});
 list.sort(function(a,b){var qa=QNEW[a.id]?0:1,qb=QNEW[b.id]?0:1;if(qa!==qb)return qa-qb;   /* saved quotes first */
   if(a.open!==b.open)return a.open?-1:1;                                                   /* then open jobs */
   return a.id<b.id?1:(a.id>b.id?-1:0);});                                                  /* newest id first */
 $('qregSel').innerHTML=list.slice(0,300).map(function(r){
   return '<option value="'+esc(r.id)+'">'+(QNEW[r.id]?'★ ':'')+esc(r.id)+' — '+esc(r.title||'')+(r.client?' ('+esc(r.client)+')':'')+'</option>';}).join('')
  ||'<option value="">(no match)</option>';
 qregInfo();}
function qregInfo(){var id=$('qregSel').value;var el=$('qregInfo');if(!id){el.innerHTML='';return;}
 var r=null;QREG.forEach(function(x){if(x.id===id)r=x;});r=r||{};
 var qn=QNEW[id];var bits=[];
 if(r.status)bits.push('Register status <b>'+esc(r.status)+'</b>');
 if(r.qv)bits.push('register quote value <b>'+money(r.qv)+'</b>');
 if(r.pv)bits.push('recorded PO <b>'+money(r.pv)+'</b>');
 if(r.client_po)bits.push('client PO # <b>'+esc(r.client_po)+'</b>');
 if(r.start)bits.push('start '+esc(r.start));
 var h=bits.join(' &middot; ');
 if(qn)h+='<br><b>&#9733; Saved online quote:</b> '+money(qn.grand)+' &mdash; '+qn.lines.length+' line items will be generated automatically ('+esc(qn.file)+', '+esc(qn.at)+').';
 else h+='<br>No saved calculator quote for this job &mdash; it will start with the register header only; add lines by hand or merge the PO PDF (step 2).';
 if(TS[id])h+='<br><b>Timesheet:</b> hours are already booked to '+esc(id)+' &mdash; they will attach automatically.';
 el.innerHTML=h;}
$('qregSearch').addEventListener('input',qregOptions);
$('qregSel').addEventListener('change',qregInfo);
$('qregCreate').onclick=function(){var id=$('qregSel').value;if(!id)return;
 if(trackedIds()[id.toUpperCase()]){alert(id+' is already tracked.');return;}
 var r=null;QREG.forEach(function(x){if(x.id===id)r=x;});r=r||{};
 var qn=QNEW[id];
 var lines=qn?JSON.parse(JSON.stringify(qn.lines)):[];
 var pv=lines.reduce(function(a,l){return a+n(l.qval);},0)||n(r.qv);
 var job={sheet:'NEW '+id,job:id,client:(qn&&qn.client)||r.client||'',po_no:r.client_po||'',contract:'',
  date_recv:r.start||'',rep:'',proj:(qn&&qn.title)||r.title||'',contact:'',phone:'',email:'',
  po_val:round2(pv),invoiced:0,remaining:round2(pv),gst:10,
  archived:false,variant:'',hdr_blank:false,imported:true,issues:[],
  lines:lines,invoices:[],_po_ok:true,_inv_ok:true};
 saveImported(job);$('qregDone').textContent='✓ Created '+id;qregOptions();openJob('NEW '+id);
};

/* boot */
mergeImported();jobSelOpts();qregOptions();renderDash();
setSync('&#9729;&#65039; syncing&hellip;');syncBoot();
</script></body></html>"""
import base64
pdflib=open(os.path.join(sc,'pdf.min.js'),encoding='utf-8').read()
pdfworker_b64=base64.b64encode(open(os.path.join(sc,'pdf.worker.min.js'),'rb').read()).decode('ascii')
HTML=HTML.replace("__CSS__",CSS).replace("__JOBS__",emb(JOBS)).replace("__TS__",emb(TS)).replace("__CLOUD__",emb(CLOUD))
HTML=HTML.replace("__QREG__",emb(QREG)).replace("__QNEW__",emb(QNEW))
# Azure Document Intelligence OCR (F0 free: 500 pages/month) for scanned PO PDFs
try:
    ep,key=[x.strip() for x in open(os.path.join(sc,'.ocrkey')).read().strip().split('\n')[:2]]
    HTML=HTML.replace("__OCREP__",ep).replace("__OCRKEY__",key)
    print("OCR: endpoint injected (%s)"%ep)
except Exception as ex:
    HTML=HTML.replace("__OCREP__","").replace("__OCRKEY__","")
    print("OCR DISABLED:",ex)
# shared cloud save: container SAS (read/write/list/delete on YOUR-CONTAINER only, expires 2027-12-31)
try:
    sas=open(os.path.join(sc,'.statesas')).read().strip()
    HTML=HTML.replace("__SYNCBASE__","https://YOURSTORAGEACCOUNT.blob.core.windows.net/YOUR-CONTAINER").replace("__SYNCSAS__",sas)
    print("cloud sync: SAS injected (len %d)"%len(sas))
except Exception as ex:
    HTML=HTML.replace("__SYNCBASE__","").replace("__SYNCSAS__","")
    print("cloud sync DISABLED:",ex)
HTML=HTML.replace("__PDFLIB__",pdflib).replace("__PDFWORKER_B64__",pdfworker_b64)
# Entra sign-in gate: embed msal-browser (page stays a single offline file)
HTML=HTML.replace("__MSALLIB__",open(os.path.join(sc,'msal-browser.min.js'),encoding='utf-8').read().replace("</script","<\\/script"))
open(os.path.join(outdir,'PO Tracker.html'),'w',encoding='utf-8').write(HTML)
print("wrote PO Tracker.html",len(HTML),"bytes")
