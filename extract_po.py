# Extract structured data from a SAP-Ariba PO PDF
import pdfplumber, re, sys, json

def extract(path):
    with pdfplumber.open(path) as pdf:
        txt='\n'.join(pg.extract_text() or '' for pg in pdf.pages)
    lines=txt.split('\n')
    # line item: "<lineno> Service <qty> (UNIT) $<price> AUD $<subtotal> AUD"  desc on next line
    item_re=re.compile(r'^(\d+\.\d+)\s+Service\s+([\d,]+\.?\d*)\s*\((\w+)\)\s*\$([\d,]+\.\d+)\s*AUD\s*\$([\d,]+\.\d+)\s*AUD')
    num=lambda s:float(s.replace(',',''))
    items=[]
    for i,l in enumerate(lines):
        m=item_re.match(l.strip())
        if m:
            desc=lines[i+1].strip() if i+1<len(lines) else ''
            items.append({"line":m.group(1),"qty":num(m.group(2)),"unit":m.group(3),
                          "rate":num(m.group(4)),"subtotal":num(m.group(5)),"desc":desc})
    def find(pat):
        m=re.search(pat,txt);return m.group(1).strip() if m else ''
    hdr={
        "po_no":find(r'Purchase Order:\s*(\d+)'),
        "amount":find(r'Amount:\s*\$\s*([\d,]+\.\d+)'),
        "contract":find(r'Contract Number\s*\n\s*(CW\d+)') or find(r'(CW\d+)'),
        "buyer":find(r'CLIENT-CONTACT\s*\n\s*([A-Za-z ]+)'),
        "buyer_email":find(r'Email:\s*([\w.]+@example\.com)'),
        "ship_to":find(r'SHIP ALL ITEMS TO.*\n\s*(\w[\w ]+)'),
        "need_by":find(r'Need By[^\n]*\n\d+\s+\d+\s+Service\s+(\d{1,2} \w{3} \d{4})'),
    }
    return {"header":hdr,"items":items,"subtotal":round(sum(x['subtotal'] for x in items),2)}

if __name__=='__main__':
    p=sys.argv[1] if len(sys.argv)>1 else 'sample_po.pdf'
    d=extract(p)
    print('HEADER:',json.dumps(d['header'],ensure_ascii=False,indent=1))
    print('ITEMS:',len(d['items']),' SUBTOTAL: %.2f'%d['subtotal'])
    for it in d['items']:
        print('  %-7s %-28s qty %-9.3f %-4s $%-9.2f = $%.2f'%(it['line'],it['desc'][:28],it['qty'],it['unit'],it['rate'],it['subtotal']))
