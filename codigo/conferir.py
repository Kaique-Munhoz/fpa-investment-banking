"""Confere dados e documentos finais. Só requer a biblioteca padrão do Python."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
import csv, re, sys, math, io
P = Path(sys.argv[1]) if len(sys.argv)>1 else Path(__file__).resolve().parents[1]
def igual(a,b):
    assert math.isclose(float(a),float(b),abs_tol=1e-8), (a,b)
def ler(z,arq):
    return ET.fromstring(z.read(arq))
def valores(z,i):
    dados=ler(z,f'xl/worksheets/sheet{i}.xml')
    assert not [c.get('r') for c in dados.findall('.//{*}c') if c.get('t')=='e']
    return {c.get('r'):c.findtext('{*}v') for c in dados.findall('.//{*}c')}
with (P/'dados/Base_2025.csv').open(encoding='utf-8-sig') as f:
    registros=list(csv.reader(f,delimiter=';'))[1:]
assert len(registros)==len({(r[0],r[3]) for r in registros})==36
assert all(r[-1]=='Simulado' for r in registros)
with ZipFile(P/'excel/FPA_2025.xlsx') as z:
    assert z.testzip() is None
    sh=[valores(z,i) for i in range(1,8)]
    _,h,v,d,b,t,_=sh
    total=sum(len(ler(z,f'xl/worksheets/sheet{i}.xml').findall('.//{*}f')) for i in range(1,8))
    assert total==len(re.findall(r'^[A-Z]+[0-9]+ +=',(P/'docs/Formulas.md').read_text(encoding='utf-8'),re.M))==882
    for i,r in enumerate(registros,6):
        for l,a in zip('FGHIJKLMNOPQ',r[4:16]): igual(t[l+str(i)],a)
    for s in (d,b):
        for l in 'DEFGHIJK':
            for j in range(4):
                igual(s[l+str(j+22)],sum(float(s[l+str(7+j*3+k)]) for k in range(3)))
            igual(s[l+'26'],sum(float(s[l+str(i)]) for i in range(22,26)))
        igual(s['L26'],float(s['K26'])/float(s['E26']))
    for l in 'BCDEFGHIJKLM':
        if l in 'DEFGHIJK': assert d[l+'26'] and b[l+'26']
    igual(d['K26'],d['L41'])
    for r in ('K29','K30','K31','K32','C45'): igual(v[r],0)
    for r in ('B7','H7','N7'):igual(float(h[r])*1000000,v[{'B7':'D7','H7':'D12','N7':'D13'}[r]])
    igual(h['T7'],d['L26'])
    assert len([a for a in z.namelist() if re.match(r'xl/charts/chart(Ex)?\d+.xml$',a)])==5
    assert 'xl/pivotTables/pivotTable1.xml' in z.namelist()
    assert 'xl/tables/table1.xml' in z.namelist()
    assert len(ler(z,'xl/worksheets/sheet2.xml').findall('.//{*}dataValidation'))==2
    print('CSV, Excel, controles e inventário OK')
with ZipFile(P/'apresentacao/Resumo_2025.pptx') as z:
    assert z.testzip() is None
    assert len([a for a in z.namelist() if re.match('ppt/slides/slide[0-9]+.xml$',a)])==5
    textos=' '.join(' '.join(ler(z,f'ppt/slides/slide{i}.xml').itertext()) for i in range(1,6))
    expected=[[[s[l+'26'] for l in 'EJK'] for s in (b,d)],[[s['K'+str(i)] for i in range(22,26)] for s in (b,d)],[[v[l+str(i)] for i in range(21,24)] for l in 'HI']]
    for i,dupla in enumerate(expected,1):
        raiz=ler(z,f'ppt/slides/charts/chart{i}.xml')
        series=raiz.findall('.//{*}ser')
        assert len(series)==2
        with ZipFile(io.BytesIO(z.read(f'ppt/embeddings/chart-data-snapshot-{i:03d}.xlsx'))) as emb:
            cel=valores(emb,1)
            for l,ser,vetor in zip('BD',series,dupla):
                vals=ser.findall('.//{*}val//{*}pt/{*}v')
                assert len(vals)==len(vetor)
                for j,(pt,n) in enumerate(zip(vals,vetor),2):
                    igual(pt.text,float(n)/1e6)
                    igual(cel[l+str(j)],pt.text)
    print('Três gráficos e as três bases internas do PowerPoint OK')
readme=(P/'README.md').read_text(encoding='utf-8')
for a in ['5,628','3,420','2,208','8,084','4,269','16,608','10,391','149','43,81%','46,05%']:
    assert a in readme and a in textos,a
for a in ('C7','D7','C12','D12','C13','D13'):
    assert f'{float(v[a])/1e6:.3f}'.replace('.',',') in readme
for md in P.rglob('*.md'):
    for ref in re.findall(r'\]\(([^)]+)\)',md.read_text(encoding='utf-8')):
        if not ref.startswith(('http','#')): assert (md.parent/ref).is_file(),(md,ref)
assert len(re.findall(r'^### \d+\. ',(P/'docs/Guia_de_Estudos.md').read_text(encoding='utf-8'),re.M))==15
print('Texto do PowerPoint, README, 15 questões e links internos OK')

