import csv,sys
from openpyxl import load_workbook
p='/mnt/project-files/tracker/Apex_Armorcoat_Business_Tracker.xlsx'; out='/mnt/project-files/tracker/graphify-repo/'
wb=load_workbook(p)
def rows(name,ncols):
    ws=wb[name]; hdr=[c.value for c in ws[1]][:ncols]; data=[]
    for r in ws.iter_rows(min_row=2,max_col=ncols,values_only=True):
        if r[1] or r[0] and not str(r[0]).startswith('='):
            if any(v not in (None,'') for v in r[1:4]): data.append(r)
    return hdr,data
def fmt(v):
    if v is None: return ''
    if hasattr(v,'strftime'): return v.strftime('%m/%d/%Y')
    if isinstance(v,str) and v.startswith('='): return ''
    if isinstance(v,(int,float)): return f'{v:,}'
    return str(v).replace('|','/').replace('\n',' ')
def table(hdr,data,skip=()):
    idx=[i for i,h in enumerate(hdr) if h not in skip]
    s='| '+' | '.join(hdr[i] for i in idx)+' |\n|'+'---|'*len(idx)+'\n'
    for r in data: s+='| '+' | '.join(fmt(r[i]) for i in idx)+' |\n'
    return s if data else s+'| '+' | '.join('' for _ in idx)+' |\n'
md='# Apex Epoxy Flooring Solutions + Armorcoat, Inc. — Customer & Quote Tracker\n\nMirror of Apex_Armorcoat_Business_Tracker.xlsx. Apex and Armorcoat customers are kept separate; the quote log is shared with a Company column. Not related to the Jarvis project.\n\n'
md+='## Apex Epoxy Flooring Solutions — Customers\n\n'+table(*rows('Apex Customers',13))+'\n'
md+='## Armorcoat, Inc. — Customers\n\n'+table(*rows('Armorcoat Customers',13))+'\n'
md+='## Quote Log (both companies)\n\n'+table(*rows('Quote Log',14),skip=('$ / Sq Ft',))+'\n'
md+='## Active Jobs\n\n'+table(*rows('Active Jobs',14),skip=('Balance Due',))
open(out+'README.md','w').write(md)
for name,n,f in (('Apex Customers',13,'apex_customers.csv'),('Armorcoat Customers',13,'armorcoat_customers.csv'),('Quote Log',14,'quote_log.csv'),('Active Jobs',14,'active_jobs.csv')):
    h,d=rows(name,n)
    with open(out+f,'w',newline='') as fh:
        w=csv.writer(fh); w.writerow(h); [w.writerow([fmt(v) for v in r]) for r in d]
