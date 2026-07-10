# Parse EVERY job sheet from the PO Tracker workbook into all_jobs.json  (inclusive rewrite)
import openpyxl, json, os, datetime, re
sc=os.path.dirname(os.path.abspath(__file__))       # this folder (all_jobs.json is written here)
f=os.path.join(os.path.dirname(sc),'po-tracker-workbook.xlsx')   # workbook lives in the Finance folder
wb=openpyxl.load_workbook(f,data_only=True)

INV_STARTS=[10+4*k for k in range(30)]              # PRICE cols J,N,R,... up to 30 invoice blocks
SKIP_NAMES={'All quotes summary','TEMPLATE'}
BLANK_HDR={'','JOB NUMBER','PROJECT NAME','PO VALUE EX GST','INVOICED EX GST'}

def num(v): return float(v) if isinstance(v,(int,float)) else 0.0
def s(v):
    if v is None: return ''
    if isinstance(v,datetime.datetime): return v.strftime('%d/%m/%Y')
    return str(v).strip()

def clean_id(name):
    n=re.sub(r'\s*\((PO|QUOTED)\)\s*$','',name,flags=re.I)
    n=re.sub(r'\s*[-(]\s*OLD\s*\)?\s*$','',n,flags=re.I)
    n=re.sub(r'^RH\s+','',n)
    return n.strip()

def find_header(ws):
    for r in range(1,24):
        if s(ws.cell(r,2).value).upper().startswith('LINE NUMBER'): return r
    return None

def find_end(ws,hrow):
    # SUBTOTAL row in col J
    for r in range(hrow+1,hrow+80):
        if s(ws.cell(r,10).value).upper()=='SUBTOTAL': return r
    # else: first row where 'enter tax rate'/GST appears in col F/J, or long empty run
    empty=0
    for r in range(hrow+1,hrow+80):
        bl=s(ws.cell(r,2).value); it=s(ws.cell(r,3).value); rate=num(ws.cell(r,5).value); qv=num(ws.cell(r,7).value)
        fcol=s(ws.cell(r,6).value).lower(); jcol=s(ws.cell(r,10).value).lower()
        if 'enter' in fcol or jcol in ('gst %','total','subtotal'): return r
        if not bl and not it and rate==0 and qv==0:
            empty+=1
            if empty>=4: return r-3
        else: empty=0
    return hrow+45

def parse_sheet(name):
    ws=wb[name]
    if name in SKIP_NAMES: return None
    hrow=find_header(ws)
    if not hrow: return None
    srow=find_end(ws,hrow)
    # invoice blocks (relative meta rows: number = hrow-2, date range = hrow-1)
    blocks=[]
    for c in INV_STARTS:
        if c>ws.max_column: break
        if s(ws.cell(hrow,c).value).upper()!='PRICE': continue
        blocks.append({"col":c,"no":s(ws.cell(hrow-2,c+2).value) or s(ws.cell(hrow-2,c).value),
                       "range":s(ws.cell(hrow-1,c+1).value)})
    lines=[]
    for r in range(hrow+1,srow):
        ln=s(ws.cell(r,2).value); item=s(ws.cell(r,3).value); desc=s(ws.cell(r,4).value)
        rate=num(ws.cell(r,5).value); qhrs=num(ws.cell(r,6).value); qval=num(ws.cell(r,7).value)
        invq=[]; invd=[]; invp=[]
        for b in blocks:
            q=round(num(ws.cell(r,b["col"]+1).value),4)
            d=round(num(ws.cell(r,b["col"]+2).value),4)
            p=round(num(ws.cell(r,b["col"]).value),4)
            if p==0 and q: p=round(d/q,6)
            invq.append(q); invd.append(d); invp.append(p)
        if not (ln or item) and rate==0 and qhrs==0 and qval==0 and not any(invd): continue
        lines.append({"ln":ln,"item":item,"desc":desc,"rate":round(rate,4),
                      "qhrs":round(qhrs,4),"qval":round(qval,2),"invq":invq,"invd":invd,"invp":invp})
    # is this a real job? need at least one value line or invoice
    hasval=any(l["qval"] for l in lines) or any(any(l["invd"]) for l in lines) or num(ws['F7'].value)>0
    if not hasval: return None
    used=[bi for bi in range(len(blocks)) if any(l["invd"][bi] or l["invq"][bi] for l in lines)]
    invoices=[]
    for bi in used:
        b=blocks[bi]; amt=round(sum(l["invd"][bi] for l in lines),2)
        qty={}; price={}
        for i,l in enumerate(lines):
            if l["invq"][bi] or l["invd"][bi]:
                qty[str(i)]=l["invq"][bi]; price[str(i)]=l["invp"][bi]
        invoices.append({"no":b["no"],"range":b["range"],"amount":amt,"qty":qty,"price":price})
    for l in lines:
        l["invTot"]=round(sum(l["invq"][bi] for bi in used),4)
        l["invAmt"]=round(sum(l["invd"][bi] for bi in used),2)
        del l["invq"]; del l["invd"]; del l["invp"]
    # header meta (fall back to sheet name / line sums when blank)
    b3=s(ws['B3'].value); b5=s(ws['B5'].value); proj=b5 if b5.upper() not in BLANK_HDR else ''
    jid=b3 if b3 and b3.upper() not in BLANK_HDR else clean_id(name)
    # if the fallback id is really a $ amount / bare number (someone named the tab that way), use the project instead
    if re.match(r'^\$?[\d,]+\.?\d*$', jid.strip()):
        jid = proj or jid
    f7=ws['F7'].value; g7=ws['G7'].value; h7=ws['H7'].value
    lineSumPO=round(sum(l["qval"] for l in lines),2); invSum=round(sum(iv["amount"] for iv in invoices),2)
    po_val=num(f7) if num(f7)>0 else lineSumPO
    invoiced=num(g7) if isinstance(g7,(int,float)) else invSum
    remaining=num(h7) if isinstance(h7,(int,float)) and (num(f7)>0) else round(po_val-invoiced,2)
    gst=ws.cell(srow+1,12).value
    meta={"sheet":name,"job":jid,"client":s(ws['C3'].value),"po_no":s(ws['E3'].value),
        "date_recv":s(ws['G3'].value),"rep":s(ws['H3'].value),"proj":proj,
        "contact":s(ws['C7'].value),"phone":s(ws['C8'].value),"email":s(ws['C9'].value),
        "po_val":round(po_val,2),"invoiced":round(invoiced,2),"remaining":round(remaining,2),
        "gst":(num(gst)*100 if isinstance(gst,(int,float)) and gst<1 else (num(gst) if gst else 10)),
        "archived":bool(re.search(r'OLD',name,re.I)),
        "variant":("PO" if "(PO)" in name else ("QUOTED" if "(QUOTED)" in name else "")),
        "hdr_blank":(b3.upper() in BLANK_HDR or b5.upper() in BLANK_HDR),
        "lines":lines,"invoices":invoices}
    meta["_chk_po"]=lineSumPO; meta["_chk_inv"]=invSum
    meta["_po_ok"]=abs(lineSumPO-meta["po_val"])<1.0
    meta["_inv_ok"]=abs(invSum-meta["invoiced"])<1.0
    f2=lambda x:format(round(x,2),',.2f')
    issues=[]
    if not meta["_po_ok"]:
        d=lineSumPO-meta["po_val"]
        issues.append("PO total doesn't add up. The line items below total $%s, but the workbook's PO header says $%s — a $%s gap. ACTION: the Excel PO-total formula likely missed a line (e.g. equipment or transport). Confirm the correct PO figure against the client PO, then fix it here."%(f2(lineSumPO),f2(meta["po_val"]),f2(abs(d))))
    if not meta["_inv_ok"]:
        d=invSum-meta["invoiced"]
        issues.append("Invoiced total doesn't add up. The invoices listed below sum to $%s, but the header says $%s — a $%s gap. ACTION: check the invoices below against the client statement — one may be missing from the workbook total or counted twice."%(f2(invSum),f2(meta["invoiced"]),f2(abs(d))))
    meta["issues"]=issues
    return meta

jobs=[]; excluded=[]
for name in wb.sheetnames:
    try: m=parse_sheet(name)
    except Exception as ex: excluded.append((name,'ERR '+str(ex))); continue
    if m: jobs.append(m)
    else: excluded.append((name,'no data / template'))

print("parsed jobs:",len(jobs))
print("excluded:",[e[0] for e in excluded])
probs=[m for m in jobs if not m["_po_ok"] or not m["_inv_ok"]]
print("reconcile mismatches:",len(probs))
for m in probs: print("   %-16s PO %.2f vs %.2f | INV %.2f vs %.2f"%(m["sheet"],m["_chk_po"],m["po_val"],m["_chk_inv"],m["invoiced"]))
act=[m for m in jobs if not m["archived"] and m["variant"]!="QUOTED"]
print("ACTIVE jobs:",len(act),"| PO %.2f | invoiced %.2f"%(sum(m["po_val"] for m in act),sum(m["invoiced"] for m in act)))
json.dump(jobs,open(os.path.join(sc,'all_jobs.json'),'w',encoding='utf-8'),ensure_ascii=False)
print("wrote all_jobs.json")
