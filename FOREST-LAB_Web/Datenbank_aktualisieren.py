"""Optional: unverändertes V3-Schema aus Excel nach JavaScript und index.html exportieren.
Keine Drittanbieterpakete erforderlich. Aufruf: python Datenbank_aktualisieren.py
"""
from pathlib import Path
import zipfile, xml.etree.ElementTree as ET, json, posixpath
ROOT=Path(__file__).resolve().parent
P=ROOT/'data'/'FOREST-LAB_Arten_Datenbank_V3.xlsx'
NS={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
with zipfile.ZipFile(P) as z:
    wb=ET.fromstring(z.read('xl/workbook.xml'))
    rels=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    targets={r.get('Id'):r.get('Target') for r in rels}
    sheets={s.get('name'):targets[s.get('{'+REL+'}id')] for s in wb.findall('m:sheets/m:sheet',NS)}
    shared=[]
    if 'xl/sharedStrings.xml' in z.namelist():
        shared=[''.join(t.text or '' for t in s.iter('{'+NS['m']+'}t')) for s in ET.fromstring(z.read('xl/sharedStrings.xml'))]
    def read(name):
        t=sheets[name]; path=t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join('xl',t))
        root=ET.fromstring(z.read(path)); rows=[]
        for row in root.findall('m:sheetData/m:row',NS):
            d={}
            for c in row.findall('m:c',NS):
                j=0
                for a in c.get('r',''):
                    if a.isalpha(): j=j*26+ord(a.upper())-64
                typ=c.get('t'); v=c.findtext('m:v',default='',namespaces=NS)
                if typ=='inlineStr': v=''.join(t.text or '' for t in c.iter('{'+NS['m']+'}t'))
                elif typ=='s': v=shared[int(v)] if v else ''
                elif typ not in ('str','e','b') and v:
                    try: v=float(v); v=int(v) if v.is_integer() else v
                    except ValueError: pass
                d[j-1]=v if v!='' else None
            rows.append(d)
        headers={k:v for k,v in rows[0].items() if v is not None}
        return [{v:r.get(k) for k,v in headers.items()} for r in rows[1:] if any(x is not None for x in r.values())]
    names={'arten':'Artenliste','kompakt':'Robotik_Kern','toleranzen':'Wald_Toleranzen','klima':'Klima_Referenzen','naehrstoffe':'Naehrstoff_Referenzen','alpen':'Alpenprofile','quellen':'Quellen_und_Legende','phosphor':'Boden_P_Studie'}
    data={'version':'V3',**{k:read(v) for k,v in names.items()}}
    data['arten']=[r for r in data['arten'] if isinstance(r.get('art_id'),str) and r['art_id'].startswith('FL')]
    required=['art_id','name_de','name_wiss','typ','herkunftsstatus','L_ellenberg','T_ellenberg','R_ellenberg','F_ellenberg','N_ellenberg']
    if not data['arten'] or not all(k in data['arten'][0] for k in required): raise ValueError('V3-Schema nicht kompatibel')
    if len({r['art_id'] for r in data['arten']})!=len(data['arten']): raise ValueError('Doppelte Arten-ID')
    js='window.FOREST_DB = '+json.dumps(data,ensure_ascii=False,allow_nan=False).replace('</','<\\/')+';\n'
(ROOT/'data'/'pflanzen.js').write_text(js,encoding='utf-8')
html=(ROOT/'assets'/'index.template.html').read_text(encoding='utf-8')
html=html.replace('<link rel="stylesheet" href="assets/style.css">','<style>\n'+(ROOT/'assets'/'style.css').read_text(encoding='utf-8')+'\n</style>')
html=html.replace('<script src="data/pflanzen.js"></script>','<script>\n'+js+'\n</script>')
html=html.replace('<script src="assets/app.js"></script>','<script>\n'+(ROOT/'assets'/'app.js').read_text(encoding='utf-8')+'\n</script>')
(ROOT/'index.html').write_text(html,encoding='utf-8')
print(f"Export fertig: {len(data['arten'])} Arten, index.html aktualisiert.")
