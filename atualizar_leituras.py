"""Lê no AO3 e no Wattpad os números de cada fic e preenche o catalogo.xlsx:
  - leituras_ao3 : hits do AO3 (o site usa para o bloco "Queridinhas do AO3")
  - capitulos    : nº de capítulos publicados (AO3 tem prioridade; se a fic só tem Wattpad, usa as "partes" do Wattpad)
  - tipo/oneshot : 1 capítulo = Oneshot e 2 ou mais = Fic, recalculado de cada vez (as fics com tipo AU não são mexidas)

Uso:   python atualizar_leituras.py            só as fics a que ainda falta número (retoma de onde parou)
       python atualizar_leituras.py --todas    refaz todas (atualiza hits e capítulos; sobrescreve os números que escreveste à mão)
       python atualizar_leituras.py bones tss  só estes ids
Fecha o Excel antes. Há uma pausa entre pedidos para não sobrecarregar os sites (65 fics ≈ 10 minutos).
Grava o Excel a cada 5 fics e ao carregar Ctrl+C, por isso não perdes o que já leu.
Se o AO3 bloquear o pedido (erro 403/429), espera uns minutos e corre outra vez, ou escreve o número à mão
(no AO3 aparece em "Hits" e "Chapters"; no Wattpad, em "Parts").
"""
import json,os,re,sys,time,urllib.error,urllib.request
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
os.chdir(os.path.dirname(os.path.abspath(__file__)))
def validacoes(ws,h):
    """Refaz as listas suspensas (ship, fandom, classificação, status, mostrar, oneshot, tipo) com opções dentro da própria célula,
    que funcionam no Excel, Google Sheets e LibreOffice. Podes escrever outro valor se quiseres (a lista é só sugestão)."""
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter as L
    ws.data_validations.dataValidation=[]
    listas={'mostrar':'sim,não','ship':'Loquinha (Lorena e Juquinha),Medveguillen,Juminha (Juma e Juquinha),Outro','fandom':'Loquinha,Medveguillen,Pantanal,Outro',
            'classif':'Livre,+16,+18,Gatilho emocional','status':'Concluída,Em andamento','oneshot':'sim,não','tipo':'Oneshot,Fic,AU'}
    for nome,ops in listas.items():
        if nome in h:
            dv=DataValidation(type='list',formula1='"'+ops+'"',allow_blank=True,showErrorMessage=False); ws.add_data_validation(dv); c=L(h.index(nome)+1); dv.add(f'{c}2:{c}1000')
todas='--todas' in sys.argv; so=[a for a in sys.argv[1:] if not a.startswith('--')]
wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; h=[c.value for c in ws[1]]
for col in ('leituras_ao3','capitulos','tipo'):
    if col not in h: ws.cell(1,len(h)+1,col); h.append(col)
ix={k:i for i,k in enumerate(h) if k}
def gravar():
    validacoes(ws,h)
    try: wb.save('catalogo.xlsx'); return True
    except PermissionError: print('  (fecha o catalogo.xlsx no Excel para eu poder gravar)'); return False
UA={'User-Agent':'Mozilla/5.0 (uso pessoal; Biblioteca Loquinha)','Accept-Language':'pt-BR,en;q=0.8'}
def pedir(url,espera_ok=True):
    for tentativa in (1,2):
        try: return urllib.request.urlopen(urllib.request.Request(url,headers=UA),timeout=40).read().decode('utf8','ignore')
        except urllib.error.HTTPError as e:
            if e.code==429 and tentativa==1 and espera_ok:
                espera=int(e.headers.get('Retry-After') or 60); print(f'    o site pediu para esperar {espera}s…'); time.sleep(espera); continue
            print(f'    erro HTTP {e.code}'); return None
        except Exception as e: print('    erro:',e); return None
def num(m): return int(re.sub(r'\D','',m[1])) if m else None
def ler_ao3(wid):
    """devolve (hits, capítulos publicados) da página da fic no AO3"""
    t=pedir(f'https://archiveofourown.org/works/{wid}?view_adult=true')
    if not t: return None,None
    return num(re.search(r'<dd class="hits">\s*([\d.,]+)\s*</dd>',t)), num(re.search(r'<dd class="chapters">\s*([\d.,]+)\s*/',t))
def ler_wattpad(sid):
    """devolve o nº de partes (capítulos) da história no Wattpad"""
    t=pedir(f'https://www.wattpad.com/story/{sid}') or ''
    for p in (r'"numParts"\s*:\s*(\d+)',r'"numberOfParts"\s*:\s*(\d+)',r'(\d[\d.,]*)\s+Parts?\b',r'(\d[\d.,]*)\s+Cap[ií]tulos?\b'):
        v=num(re.search(p,t))
        if v: return v
    j=pedir(f'https://www.wattpad.com/api/v3/stories/{sid}?fields=numParts',False)
    try: return int(json.loads(j)['numParts'])
    except Exception: return None
def vazio(v): return v in (None,'')
fila=[]
for r in ws.iter_rows(min_row=2):
    i=r[ix['id']].value
    if not i or (so and i not in so): continue
    ao3=re.search(r'/works/(\d+)',str(r[ix['ao3']].value or '')); wp=re.search(r'wattpad\.com/story/(\d+)',str(r[ix['wattpad']].value or ''))
    if not ao3 and not wp: continue
    falta=vazio(r[ix['capitulos']].value) or (ao3 and vazio(r[ix['leituras_ao3']].value))
    if falta or todas or so: fila.append((r,i,ao3[1] if ao3 else None,wp[1] if wp else None))
print(f'{len(fila)} fic(s) para ler no AO3/Wattpad…\n'); n=0
try:
    for k,(r,i,wid,sid) in enumerate(fila,1):
        print(f'  [{k}/{len(fila)}] {i}…',end=' ',flush=True); hit=cap=None; fonte=''
        if wid:
            hit,cap=ler_ao3(wid); fonte='AO3'; time.sleep(8)
        if cap is None and sid:
            cap=ler_wattpad(sid); fonte='Wattpad'; time.sleep(3)
        if hit is None and cap is None: print('✗ não consegui ler'); continue
        partes=[]
        if hit is not None: r[ix['leituras_ao3']].value=hit; partes.append(f'{hit} leituras')
        if cap is not None:
            r[ix['capitulos']].value=cap; partes.append(f'{cap} capítulo(s) ({fonte})')
            if str(r[ix['tipo']].value or '').strip().upper()!='AU':
                r[ix['tipo']].value='Oneshot' if cap==1 else 'Fic'
                if 'oneshot' in ix: r[ix['oneshot']].value='sim' if cap==1 else 'não'
        n+=1; print('✓ '+', '.join(partes))
        if k%5==0: gravar()
except KeyboardInterrupt: print('\nInterrompido; a gravar o que já tenho…')
gravar(); print(f'\nPronto: {n} fic(s) atualizada(s).')
