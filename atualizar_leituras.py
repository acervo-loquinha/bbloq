"""Lê no AO3 o número de leituras (hits) de cada fic que tem link do AO3 e preenche a coluna
`leituras_ao3` do catalogo.xlsx. O site usa esse número para o bloco "Mais lidas no AO3".

Uso:   python atualizar_leituras.py            (todas as fics com link do AO3)
       python atualizar_leituras.py bones tss  (só estes ids)
Fecha o Excel antes. Faz uma pausa entre pedidos para não sobrecarregar o AO3 (demora uns minutos).
Se o AO3 bloquear o pedido, o script avisa; nesse caso escreve o número à mão na coluna `leituras_ao3`
(o número aparece em "Hits" na página da fic).
"""
import os,re,sys,time,urllib.error,urllib.request
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
os.chdir(os.path.dirname(os.path.abspath(__file__)))
so=[a for a in sys.argv[1:] if not a.startswith('--')]
wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; h=[c.value for c in ws[1]]; ix={k:i for i,k in enumerate(h)}
if 'leituras_ao3' not in ix: ws.cell(1,len(h)+1,'leituras_ao3'); h.append('leituras_ao3'); ix['leituras_ao3']=len(h)-1
def hits(wid):
    url=f'https://archiveofourown.org/works/{wid}?view_adult=true'
    for tentativa in (1,2):
        try:
            req=urllib.request.Request(url,headers={'User-Agent':'Mozilla/5.0 (uso pessoal; Biblioteca Loquinha)','Accept-Language':'pt-BR,en;q=0.8'})
            t=urllib.request.urlopen(req,timeout=40).read().decode('utf8','ignore')
            m=re.search(r'<dd class="hits">\s*([\d.,]+)\s*</dd>',t)
            return int(re.sub(r'\D','',m[1])) if m else None
        except urllib.error.HTTPError as e:
            if e.code==429 and tentativa==1: espera=int(e.headers.get('Retry-After') or 60); print(f'    AO3 pediu para esperar {espera}s…'); time.sleep(espera); continue
            print(f'    erro HTTP {e.code}'); return None
        except Exception as e: print('    erro:',e); return None
n=0
for r in ws.iter_rows(min_row=2):
    i=r[ix['id']].value; url=str(r[ix['ao3']].value or '')
    m=re.search(r'/works/(\d+)',url)
    if not i or not m or (so and i not in so): continue
    print(f'  … {i}',flush=True); v=hits(m[1])
    if v is None: print(f'  ✗ {i}: não consegui ler as leituras')
    else: r[ix['leituras_ao3']].value=v; n+=1; print(f'  ✓ {i}: {v} leituras')
    time.sleep(8)
try: wb.save('catalogo.xlsx')
except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
print(f'\nPronto: {n} fic(s) atualizada(s).')
