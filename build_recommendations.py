import csv, shutil, json, collections, datetime, pathlib, math
from pathlib import Path
O=Path(__file__).resolve().parent; O.mkdir(exist_ok=True)
src=O


with (O/'retail-sales-raw.csv').open(newline='',encoding='utf-8-sig') as f: rows=list(csv.DictReader(f))
fields=list(rows[0])
def validate(r):
    if not r or not all(str(r.get(k,'')).strip() for k in fields): return 'missing input'
    try:
        datetime.date.fromisoformat(r['date'])
        q=int(r['quantity']); p=float(r['unit_price']); c=float(r['unit_cost']); ret=int(r['returned'])
        if q<=0 or not math.isfinite(p) or not math.isfinite(c) or p<=0 or c<0 or ret not in (0,1): return 'constraint violation'
    except (ValueError,TypeError): return 'constraint violation'
    return 'valid'
groups=collections.defaultdict(list)
for r in rows:
    r['category']=r['category'].strip().title()
    groups[r['order_id']].append(r)
clean=[]; rejected=collections.Counter()
for id,rs in groups.items():
    if any(r!=rs[0] for r in rs[1:]):
        rejected['conflicting ID rows']+=len(rs); continue
    rejected['duplicate rows']+=len(rs)-1
    reason=validate(rs[0])
    if reason!='valid': rejected[reason]+=1; continue
    clean.append(rs[0])
def write(name,heads,rs):
    with (O/name).open('w',newline='',encoding='utf-8') as f:
        w=csv.DictWriter(f,fieldnames=heads); w.writeheader(); w.writerows(rs)
write('retail-sales-clean.csv',fields,clean)
rev=cost=retprofit=0; cats=collections.defaultdict(lambda:[0,0])
for r in clean:
    q=int(r['quantity']); p=float(r['unit_price']); c=float(r['unit_cost'])
    if int(r['returned']): retprofit+=q*(p-c)
    else:
        rev+=q*p; cost+=q*c
        cats[r['category']][0]+=q*p; cats[r['category']][1]+=q*c
bestprice=max(cats,key=lambda k:cats[k][0]); bestcost=max(cats,key=lambda k:cats[k][1])
sc=[(f'Raise {bestprice} prices by 2%',cats[bestprice][0]*.02,'2% of retained category revenue; unchanged demand'),(f'Reduce {bestcost} unit costs by 3%',cats[bestcost][1]*.03,'3% of retained category cost; unchanged volume'),('Prevent 25% of returns',retprofit*.25,'25% of returned gross profit recovered; no prevention cost')]
sc.sort(key=lambda x:x[1],reverse=True)
money=lambda x:f'{x:,.2f}'
tests=[]
for tid,case,inp,expected in [('T01','Normal input',clean[0],'valid'),('T02','Missing or empty input',{},'missing input'),('T03','Constraint violation',{**clean[0],'quantity':'-1'},'constraint violation')]:
    got=validate(inp); tests.append(dict(test_id=tid,test_case=case,expected=expected,observed=got,pass_fail='PASS' if got==expected else 'FAIL',evidence='validate() returned '+got))
write('validation.csv',list(tests[0]),tests)
summary={'raw_rows':len(rows),'clean_rows':len(clean),'excluded':dict(rejected),'retained_revenue':round(rev,2),'retained_cost':round(cost,2),'gross_profit':round(rev-cost,2),'gross_margin_pct':round(100*(rev-cost)/rev,2),'returned_gross_profit':round(retprofit,2),'categories':dict(cats),'scenarios':sc}
(O/'results.json').write_text(json.dumps(summary,indent=2))
lines=['Decision memo | Retail profitability','Decision requested: Pilot the highest-ranked action, then validate actual net impact.','',f'Observed: {len(clean)} valid unique orders from {len(rows)} input rows.',f'Retained revenue {money(rev)} | Gross profit {money(rev-cost)} | Margin {100*(rev-cost)/rev:.2f}%','', 'Ranked scenarios (currency units; illustrative, not forecasts)']
for i,(name,impact,assump) in enumerate(sc,1): lines += [f'{i}. {name} | +{money(impact)}', '   '+assump]
lines += ['', 'Risks: Price changes may reduce demand. Supplier savings may affect quality. Returns prevention has costs.', 'Next steps: Run a limited pilot, track margin and volume, and review net costs before scaling.', 'Scenarios are independent and should not be added. Returned orders contribute zero to retained results.']
(O/'decision-memo.md').write_text('\n'.join(lines),encoding='utf-8')
# Minimal portable PDF, using standard Helvetica.
def pdf(path,lines):
    def esc(s): return s.replace('\\','\\\\').replace('(','\\(').replace(')','\\)')
    stream='BT /F1 11 Tf 48 790 Td 16 TL '+ ' '.join('('+esc(s)+') Tj T*' for s in lines)+' ET'
    data=stream.encode('latin1','replace')
    objs=[b'<< /Type /Catalog /Pages 2 0 R >>',b'<< /Type /Pages /Kids [3 0 R] /Count 1 >>',b'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 842] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>',b'<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',b'<< /Length '+str(len(data)).encode()+b' >>\nstream\n'+data+b'\nendstream']
    out=bytearray(b'%PDF-1.4\n'); offsets=[0]
    for j,obj in enumerate(objs,1): offsets.append(len(out)); out.extend(f'{j} 0 obj\n'.encode()+obj+b'\nendobj\n')
    pos=len(out); out.extend(f'xref\n0 {len(offsets)}\n0000000000 65535 f \n'.encode())
    for off in offsets[1:]: out.extend(f'{off:010d} 00000 n \n'.encode())
    out.extend(f'trailer << /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{pos}\n%%EOF'.encode()); path.write_bytes(out)
pdf(O/'decision-memo.pdf',lines)
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
prs=Presentation()
slides=[
('Business question','How can we improve retail gross profit?\nScope: fictional practice orders; retained sales only.'),
('Data preparation',f'{len(rows)} raw rows to {len(clean)} valid unique orders.\nExcluded: '+', '.join(f'{k}: {v}' for k,v in rejected.items() if v)+'.\nCategory names normalized.'),
('Validated KPIs',f'Retained revenue  {money(rev)}\nGross profit  {money(rev-cost)}\nGross margin  {100*(rev-cost)/rev:.2f}%'),
('Findings','Retained category revenue and cost determine pricing and sourcing targets.\nReturns are excluded from retained sales.\nReturned gross profit is a scenario base.'),
('Ranked recommendations','\n'.join(f'{i}. {n}  |  +{money(v)}' for i,(n,v,a) in enumerate(sc,1))),
('Limitations and next steps','Independent scenarios assume stable volume and no implementation cost.\nPilot the top action and measure realized margin and demand.\nValidate supplier quality and returns prevention costs.')]
for title,body in slides:
    slide=prs.slides.add_slide(prs.slide_layouts[6])
    bg=slide.background.fill; bg.solid(); bg.fore_color.rgb=RGBColor(246,248,250)
    for x,y,w,h,txt,size,col in [(0.6,0.55,8.8,0.8,title,30,(20,50,75)),(0.6,1.65,8.8,4.8,body,20,(35,45,55))]:
        box=slide.shapes.add_textbox(Inches(x),Inches(y), Inches(w), Inches(h)); tf=box.text_frame; tf.word_wrap=True; tf.text=txt
        for para in tf.paragraphs:
            para.font.size=Pt(size); para.font.color.rgb=RGBColor(*col)
prs.save(O/'presentation.pptx')
print(json.dumps(summary,indent=2))
