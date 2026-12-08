# Rebuilds the two .md files from the Excel sheets. Run: python3 update_md.py
import os,zipfile,re,csv,sys,posixpath
import xml.etree.ElementTree as ET
n={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
def col(r):
    v=0
    for ch in re.match('[A-Z]+',r)[0]: v=v*26+ord(ch)-64
    return v-1
def rels(z,p):
    q=posixpath.join(posixpath.dirname(p),'_rels',posixpath.basename(p)+'.rels')
    return {r.get('Id'):r.get('Target') for r in ET.fromstring(z.read(q))} if q in z.namelist() else {}
os.chdir(os.path.dirname(os.path.abspath(__file__)))
for f in ['2.Patterns Practice.xlsx','3.Problems for Revision.xlsx']:
    z=zipfile.ZipFile(os.path.join('4.practice-sheets',f))
    ss=[''.join(t.text or '' for t in s.iter('{%s}t'%n['m'])) for s in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('m:si',n)] if 'xl/sharedStrings.xml' in z.namelist() else []
    wr=rels(z,'xl/workbook.xml'); md=[]
    for s in ET.fromstring(z.read('xl/workbook.xml')).find('m:sheets',n):
        t=wr[s.get(R)]; p=t.lstrip('/') if t.startswith('/') else 'xl/'+t
        x=ET.fromstring(z.read(p)); sr=rels(z,p); g={}
        for c in x.iter('{%s}c'%n['m']):
            r=c.get('r'); v=c.findtext('m:v',None,n); ty=c.get('t')
            if ty=='s' and v: v=ss[int(v)]
            elif ty=='inlineStr': v=''.join(c.itertext())
            if v: g[int(re.search(r'\d+',r)[0]),col(r)]=v
        rows=max(r for r,_ in g); w=max(c for _,c in g)+1
        if rows<2: continue
        t=[[' '.join(g.get((r,c),'').split()).replace('|','\\|') for c in range(w)] for r in range(1,rows+1)]
        t=[t[0]]+[x for x in t[1:] if any(x)]
        t.insert(1,['---']*w)
        md.append('## '+s.get('name')+'\n\n'+''.join('| '+' | '.join(x)+' |\n' for x in t))
    open(f[:-5]+'.md','w',encoding='utf-8').write('# '+f[:-5]+'\n\n'+'\n'.join(md))
    print('Updated',f[:-5]+'.md')
