"""Lê no AO3 o número de leituras (hits) de cada fic que tem link do AO3 e preenche a coluna
`leituras_ao3` do catalogo.xlsx. O site usa esse número para o bloco "Mais lidas no AO3".

Uso:   python atualizar_leituras.py            só as fics que ainda não têm número (retoma de onde parou)
       python atualizar_leituras.py --todas    refaz todas (para atualizar os números)
       python atualizar_leituras.py bones tss  só estes ids
Fecha o Excel antes. Há uma pausa entre pedidos para não sobrecarregar o AO3 (65 fics ≈ 10 minutos).
Grava o Excel a cada 5 fics e ao carregar Ctrl+C, por isso não perdes o que já leu.
Se o AO3 bloquear o pedido (erro 403/429), espera uns minutos e corre outra vez, ou escreve o número à mão
na coluna `leituras_ao3` (aparece em "Hits" na página da fic).
"""
import os,re,sys,time,urllib.error,urllib.request
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
os.chdir(os.path.dirname(os.path.abspath(__file__)))
def validacoes(ws,h):
    """Refaz as listas suspensas (ship, fandom, classificação, status, mostrar, oneshot) com opções dentro da própria célula,
    que funcionam no Excel, Google Sheets e LibreOffice. Podes escrever outro valor se quiseres (a lista é só sugestão)."""
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter as L
    ws.data_validations.dataValidation=[]
    listas={'mostrar':'sim,não','ship':'Loquinha (Lorena e Juquinha),Medveguillen,Juminha (Juma e Juquinha),Outro','fandom':'Loquinha,Medveguillen,Pantanal,Outro',
            'classif':'Livre,+16,+18,Gatilho emocional','status':'Concluída,Em andamento','oneshot':'sim,não'}
    for nome,ops in listas.items():
        if nome in h:
            dv=DataValidation(type='list',formula1='"'+ops+'"',allow_blank=True,showErrorMessage=False); ws.add_data_validation(dv); c=L(h.index(nome)+1); dv.add(f'{c}2:{c}1000')
todas='--todas' in sys.argv; so=[a for a in sys.argv[1:] if not a.startswith('--')]
wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; h=[c.value for c in ws[1]]
if 'leituras_ao3' not in h: ws.cell(1,len(h)+1,'leituras_ao3'); h.append('leituras_ao3')
ix={k:i for i,k in enumerate(h)}
def gravar():
    validacoes(ws,h)
    try: wb.save('catalogo.xlsx'); return True
    except PermissionError: print('  (fecha o catalogo.xlsx no Excel para eu poder gravar)'); return False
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
fila=[]
for r in ws.iter_rows(min_row=2):
    i=r[ix['id']].value; m=re.search(r'/works/(\d+)',str(r[ix['ao3']].value or ''))
    if not i or not m or (so and i not in so): continue
    if r[ix['leituras_ao3']].value not in (None,'') and not todas and not so: continue
    fila.append((r,i,m[1]))
print(f'{len(fila)} fic(s) para ler no AO3…\n'); n=0
try:
    for k,(r,i,wid) in enumerate(fila,1):
        print(f'  [{k}/{len(fila)}] {i}…',end=' ',flush=True); v=hits(wid)
        if v is None: print('✗ não consegui ler')
        else: r[ix['leituras_ao3']].value=v; n+=1; print(f'✓ {v} leituras')
        if k%5==0: gravar()
        time.sleep(8)
except KeyboardInterrupt: print('\nInterrompido; a gravar o que já tenho…')
gravar(); print(f'\nPronto: {n} fic(s) atualizada(s).')
