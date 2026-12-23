"""Lê no AO3 o número de leituras (hits) e de capítulos publicados de cada fic que tem link do AO3 e preenche as colunas
`leituras_ao3` e `capitulos` do catalogo.xlsx (os capítulos só sobem: nunca apaga um número que já lá esteja). O site usa esse número para o bloco "Mais lidas no AO3".

Uso:   python atualizar_leituras.py            só as fics que ainda não têm número (retoma de onde parou)
       python atualizar_leituras.py --todas    refaz todas (para atualizar os números)
       python atualizar_leituras.py bones tss  só estes ids
       python atualizar_leituras.py --listar   só mostra o que ia ler (e as linhas ignoradas), sem ir ao AO3
Fecha o Excel antes. Há uma pausa entre pedidos para não sobrecarregar o AO3 (cerca de 8 segundos por fic).
Grava o Excel a cada 5 fics e ao carregar Ctrl+C, por isso não perdes o que já leu.
O script lê as LINHAS do catalogo.xlsx (não as pastas). Ignora linhas com mostrar = não, e linhas antigas repetidas
(por exemplo "sob-proteção" quando já existe "sob-protecao"), e lê cada fic do AO3 uma só vez.
Se o AO3 bloquear o pedido (erro 403/429), espera uns minutos e corre outra vez, ou escreve o número à mão
na coluna `leituras_ao3` (aparece em "Hits" na página da fic).
"""
import os,re,sys,time,unicodedata,urllib.error,urllib.request
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
os.chdir(os.path.dirname(os.path.abspath(__file__)))
def formatar_links(ws,h,reverter=False,cliques=True):
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter as L
    rot={'wattpad':'Link Wattpad','ao3':'Link AO3','site':'Site próprio'}
    for nome,r_ in rot.items():
        if nome not in h: continue
        c=h.index(nome)+1; fmt='General' if reverter else ';;;"%s"'%r_
        ws.column_dimensions[L(c)].number_format=fmt
        for r in range(2,max(ws.max_row,300)+1):
            x=ws.cell(r,c); x.number_format=fmt; v=x.value
            if isinstance(v,str) and v.strip().startswith(('http://','https://','assets/')):
                if not reverter:
                    if cliques:
                        if not x.hyperlink or x.hyperlink.target!=v.strip(): x.hyperlink=v.strip()
                    else: x.hyperlink=None
                    x.font=Font(name=x.font.name,sz=x.font.sz,b=x.font.b,i=x.font.i,color='0563C1',underline='single')
                else: x.font=Font(name=x.font.name,sz=x.font.sz,b=x.font.b,i=x.font.i)
def validacoes(ws,h):
    """Refaz as listas suspensas (ship, fandom, classificação, status, mostrar, oneshot) com opções dentro da própria célula,
    que funcionam no Excel, Google Sheets e LibreOffice. Podes escrever outro valor se quiseres (a lista é só sugestão).
    A coluna classif fica em formato Texto: sem isso o Excel transforma "+18" no número 18 e o site deixa de reconhecer a classificação."""
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter as L
    ws.data_validations.dataValidation=[]
    listas={'mostrar':'sim,não','ship':'Loquinha (Lorena e Juquinha),Medveguillen,Juminha (Juma e Juquinha),Florina (Flora e Celina),Outro','fandom':'Loquinha,Medveguillen,Pantanal,Vermelho Sangue,Outro',
            'classif':'Livre,+16,+18,Gatilho emocional','status':'Concluída,Em andamento','oneshot':'sim,não'}
    for nome,ops in listas.items():
        if nome in h:
            dv=DataValidation(type='list',formula1='"'+ops+'"',allow_blank=True,showErrorMessage=False); ws.add_data_validation(dv); c=L(h.index(nome)+1); dv.add(f'{c}2:{c}1000')
    if 'classif' in h:
        col=h.index('classif')+1
        for r in range(2,max(ws.max_row,300)+1):
            c=ws.cell(r,col)
            if isinstance(c.value,(int,float)) and int(c.value) in (16,18): c.value='+%d'%int(c.value)
            c.number_format='@'
    formatar_links(ws,h)
todas='--todas' in sys.argv; so=[a for a in sys.argv[1:] if not a.startswith('--')]
wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; h=[c.value for c in ws[1]]
if 'leituras_ao3' not in h: ws.cell(1,len(h)+1,'leituras_ao3'); h.append('leituras_ao3')
ix={k:i for i,k in enumerate(h)}
def gravar():
    validacoes(ws,h)
    try: wb.save('catalogo.xlsx'); return True
    except PermissionError: print('  (fecha o catalogo.xlsx no Excel para eu poder gravar)'); return False
def ler_pagina(t):
    m=re.search(r'<dd class="hits">\s*([\d.,]+)\s*</dd>',t); c=re.search(r'<dd class="chapters">\s*(\d+)\s*/\s*([\d?]+)\s*</dd>',t)
    return (int(re.sub(r'\D','',m[1])) if m else None, int(c[1]) if c else None)
def hits(wid,tipo='works'):
    url=f'https://archiveofourown.org/{tipo}/{wid}?view_adult=true'
    for tentativa in (1,2):
        try:
            req=urllib.request.Request(url,headers={'User-Agent':'Mozilla/5.0 (uso pessoal; Biblioteca Loquinha)','Accept-Language':'pt-BR,en;q=0.8'})
            return ler_pagina(urllib.request.urlopen(req,timeout=40).read().decode('utf8','ignore'))
        except urllib.error.HTTPError as e:
            if e.code==429 and tentativa==1: espera=int(e.headers.get('Retry-After') or 60); print(f'    AO3 pediu para esperar {espera}s…'); time.sleep(espera); continue
            print(f'    erro HTTP {e.code}'); return (None,None)
        except Exception as e: print('    erro:',e); return (None,None)
def slug(t): t=unicodedata.normalize('NFKD',str(t)).encode('ascii','ignore').decode().lower(); return re.sub(r'-+','-',re.sub(r'[^a-z0-9]+','-',t)).strip('-')
linhas=[r for r in ws.iter_rows(min_row=2) if r[ix['id']].value]
grupos={}
for r in linhas: grupos.setdefault(slug(r[ix['id']].value),[]).append(r)
fila=[];ignoradas=[];por_obra={}
for r in linhas:
    i=str(r[ix['id']].value).strip(); m=re.search(r'/(works|chapters)/(\d+)',str(r[ix['ao3']].value or ''))
    if so and i not in so: continue
    if str(r[ix['mostrar']].value or '').strip().lower() in ('não','nao') if 'mostrar' in ix else False: ignoradas.append((i,'mostrar = não')); continue
    outros=[x for x in grupos[slug(i)] if x is not r]
    if outros and re.search(r'[^a-z0-9-]',i): ignoradas.append((i,'linha antiga repetida (já existe a versão sem acento/maiúscula)')); continue
    if not m: continue
    if r[ix['leituras_ao3']].value not in (None,'') and ('capitulos' not in ix or r[ix['capitulos']].value not in (None,'')) and not todas and not so: continue
    if m[2] in por_obra: por_obra[m[2]].append(r); ignoradas.append((i,'mesma fic do AO3 que '+str(por_obra[m[2]][0][ix['id']].value)+' (lida uma vez só)')); continue
    por_obra[m[2]]=[r]; fila.append((r,i,(m[1],m[2])))
for i,mot in ignoradas: print('  – ignorada:',i,'→',mot)
print(f'{len(fila)} fic(s) para ler no AO3…\n'); n=0
if '--listar' in sys.argv:
    [print('  ·',i) for _,i,_ in fila]; sys.exit()
try:
    for k,(r,i,(tipo,wid)) in enumerate(fila,1):
        print(f'  [{k}/{len(fila)}] {i}…',end=' ',flush=True); v,cap=hits(wid,tipo)
        if v is None and cap is None: print('✗ não consegui ler')
        else:
            for rr in por_obra[wid]:
                if v is not None: rr[ix['leituras_ao3']].value=v
                if cap and 'capitulos' in ix:
                    atual=rr[ix['capitulos']].value
                    if not isinstance(atual,(int,float)) or cap>atual: rr[ix['capitulos']].value=cap
            n+=1; print(f'✓ {v if v is not None else "?"} leituras'+(f', {cap} capítulo(s) publicados' if cap else ''))
        if k%5==0: gravar()
        time.sleep(8)
except KeyboardInterrupt: print('\nInterrompido; a gravar o que já tenho…')
gravar(); print(f'\nPronto: {n} fic(s) atualizada(s).')
