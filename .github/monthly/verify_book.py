import sys,json,re,zipfile,posixpath,datetime
from pathlib import Path
import xml.etree.ElementTree as E
p=Path(sys.argv[1]); plan=json.loads((p/'plan.json').read_text()); z=zipfile.ZipFile(p/'book.xlsx'); assert sum(i.file_size for i in z.infolist())<64*1024**2 and z.testzip() is None
ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
def read(n): return E.fromstring(z.read(n))
w=read('xl/workbook.xml'); sheets=w.findall('m:sheets/m:sheet',ns); assert len(sheets)==1 and sheets[0].get('name')=='다운로드상품'
rid=sheets[0].get('{'+ns['r']+'}id'); target=next(x.get('Target') for x in read('xl/_rels/workbook.xml.rels') if x.get('Id')==rid); name=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl',target)); assert name.startswith('xl/worksheets/')
def string(el): return ''.join(x.text or '' for x in el.iter('{'+ns['m']+'}t'))
ss=[string(x) for x in read('xl/sharedStrings.xml')] if 'xl/sharedStrings.xml' in z.namelist() else []
rows=[]
for row in read(name).findall('m:sheetData/m:row',ns):
    a=['']*7
    for c in row.findall('m:c',ns):
        assert c.find('m:f',ns) is None
        val=c.findtext('m:v','',ns); typ=c.get('t'); val=string(c) if typ=='inlineStr' else ss[int(val)] if typ=='s' else val
        if val=='':continue
        col=re.fullmatch(r'([A-G])[0-9]+',c.get('r')); assert col is not None; a[ord(col[1])-65]=val
    if any(a):rows.append(a)
assert rows[0]==['회사명','상품명','판매상태','작업일자','약관','사방서','요약서'] and len(rows)==1+len(plan['rows'])
for a,r in zip(rows[1:],plan['rows']):
    assert a[:3]==[r['company'],r['product'],r['status']] and a[4:]==[r['cells'][k] for k in ['약관','사방서','요약서']]
    dt=a[3]; base=datetime.date(1904,1,1) if (w.find('m:workbookPr',ns) is not None and w.find('m:workbookPr',ns).get('date1904') in ('1','true')) else datetime.date(1899,12,30)
    day='' if not dt else ((base+datetime.timedelta(days=int(float(dt)))).strftime('%Y%m%d') if re.fullmatch(r'\d+(?:\.0+)?',dt) and len(dt)!=8 else dt[:10].replace('-',''))
    assert day==r['checked'], 'checked date mismatch'
print('Verified workbook rows:',len(rows)-1)
