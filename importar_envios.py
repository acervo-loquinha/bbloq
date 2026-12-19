"""Caixa de entrada: traz do Supabase as fics enviadas pelo formulário do site e, se aprovares, acrescenta-as ao catalogo.xlsx.

PRIMEIRA VEZ
  1. Cria o ficheiro  supabase.local.json  na pasta do projeto, com:
        {"url": "https://xxxx.supabase.co", "service_key": "eyJ..."}
     (Supabase > Project Settings > API > "service_role"). ATENÇÃO: esta chave é SECRETA, dá acesso total.
     Nunca a cole no index.html nem a envies para o GitHub (o LEIAME-CAIXA.md explica como o evitar).
  2. pip install openpyxl

USO (terminal do VS Code, na pasta do projeto, com o Excel FECHADO)
    python importar_envios.py            vai mostrando cada fic pendente: [a]provar  [r]ejeitar  [p]ular  [s]air
    python importar_envios.py --listar   só lista os pendentes, sem alterar nada

Ao aprovar: acrescenta a linha ao Fics do catalogo.xlsx (copia de segurança em catalogo.bak.xlsx), guarda a capa em
assets/<id>/capa.jpg (se a pessoa enviou) e marca o envio como "importado" no Supabase. Depois faz commit e push.
"""
import base64,json,os,re,shutil,sys,unicodedata,urllib.error,urllib.parse,urllib.request
from copy import copy
os.chdir(os.path.dirname(os.path.abspath(__file__)))
LISTAR='--listar' in sys.argv
def config():
    url=os.environ.get('SUPABASE_URL','');key=os.environ.get('SUPABASE_SERVICE_KEY','')
    if os.path.exists('supabase.local.json'):
        j=json.load(open('supabase.local.json',encoding='utf-8'));url=url or j.get('url','');key=key or j.get('service_key','')
    if not url or not key: sys.exit('Falta o supabase.local.json com "url" e "service_key" (ver o início deste ficheiro).')
    return url.rstrip('/'),key
URL,KEY=config()
def api(metodo,caminho,corpo=None):
    req=urllib.request.Request(URL+'/rest/v1/'+caminho,method=metodo,data=json.dumps(corpo).encode() if corpo is not None else None,
        headers=dict({'apikey':KEY,'Content-Type':'application/json','Prefer':'return=minimal'},**({'Authorization':'Bearer '+KEY} if KEY.startswith('eyJ') else {})))
    try:
        t=urllib.request.urlopen(req,timeout=40).read().decode('utf8')
        return json.loads(t) if t else None
    except urllib.error.HTTPError as e: sys.exit(f'Erro do Supabase ({e.code}): {e.read().decode("utf8","ignore")[:300]}')
    except Exception as e: sys.exit(f'Não consegui ligar ao Supabase: {e}')
def sem(s): return unicodedata.normalize('NFD',str(s or '')).encode('ascii','ignore').decode().lower()
def slug(s): return re.sub(r'[^a-z0-9]+','-',sem(s)).strip('-') or 'fic'
pend=api('GET','envios?estado=eq.pendente&order=criado.asc') or []
print(f'{len(pend)} fic(s) pendente(s) na caixa de entrada.\n')
if not pend: sys.exit(0)
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
wb=load_workbook('catalogo.xlsx');ws=wb['Fics'];H=[c.value for c in ws[1]];ix={k:i+1 for i,k in enumerate(H) if k}
ids={str(ws.cell(r,ix['id']).value).strip() for r in range(2,ws.max_row+1) if ws.cell(r,ix['id']).value}
links=set()
for r in range(2,ws.max_row+1):
    for k in ('site','wattpad','ao3'):
        v=ws.cell(r,ix[k]).value if k in ix else None
        m=re.search(r'(works|story)/(\d+)',str(v or '')) if k!='site' else None
        links.add((k,m[2] if m else str(v or '').strip().rstrip('/')))
def mostrar(e):
    print('─'*60);print(f"#{e['id']}  {e['criado'][:16].replace('T',' ')}   {e['titulo']}"+(f"  («{e['apelido']}»)" if e.get('apelido') else ''))
    print(f"  autora: {e['autora']}   casal: {e.get('ship') or '—'}   {e.get('classif') or '—'}   {e.get('status') or '—'}")
    print(f"  tags: {e.get('tags') or '—'}\n  sinopse: {(e['sinopse'] or '')[:300]}")
    for k in ('site','wattpad','ao3'):
        if e.get(k): print(f"  {k}: {e[k]}")
    print('  capa: '+('sim' if e.get('capa') else 'não'))
    for k in ('site','wattpad','ao3'):
        v=e.get(k) or '';m=re.search(r'(works|story)/(\d+)',v) if k!='site' else None
        if v and (k,m[2] if m else v.strip().rstrip('/')) in links: print(f'  ⚠ o link de {k} já existe no catálogo: pode ser repetida')
aprovadas=[]
for e in pend:
    mostrar(e)
    if LISTAR: continue
    while True:
        r=input('  [a]provar  [r]ejeitar  [p]ular  [s]air › ').strip().lower()[:1]
        if r in ('a','r','p','s'): break
    if r=='s': break
    if r=='p': continue
    if r=='r': api('PATCH',f"envios?id=eq.{e['id']}",{'estado':'rejeitado'});print('  rejeitada.');continue
    base=slug(e['titulo']);novo=base;n=2
    while novo in ids: novo=f'{base}-{n}';n+=1
    ids.add(novo);linha=ws.max_row+1
    for c in range(1,ws.max_column+1): ws.cell(linha,c)._style=copy(ws.cell(linha-1,c)._style)
    val={'mostrar':'sim','id':novo,'titulo':e['titulo'],'apelido':e.get('apelido'),'autora':e['autora'],'ship':e.get('ship'),'classif':e.get('classif'),'status':e.get('status'),
         'tropes':e.get('tags'),'sinopse':e['sinopse'],'site':e.get('site'),'wattpad':e.get('wattpad'),'ao3':e.get('ao3'),'revisar':'veio da caixa de entrada: conferir autora, casal e capa'}
    if 'ship' in ix and (e.get('ship') or '').lower().startswith('loquinha'): val['fandom']='Loquinha'
    for k,v in val.items():
        if k in ix and v: ws.cell(linha,ix[k]).value=v
    if e.get('capa'):
        try:
            os.makedirs(f'assets/{novo}',exist_ok=True);open(f'assets/{novo}/capa.jpg','wb').write(base64.b64decode(e['capa'].split(',',1)[1]))
        except Exception as x: print('  (não consegui guardar a capa:',x,')')
    aprovadas.append((e['id'],novo));print(f'  ✓ aprovada: id {novo}')
if aprovadas:
    shutil.copy('catalogo.xlsx','catalogo.bak.xlsx')
    try: wb.save('catalogo.xlsx')
    except PermissionError: sys.exit('\nFecha o catalogo.xlsx no Excel e corre outra vez: nada foi alterado e as fics continuam pendentes.')
    for eid,novo in aprovadas: api('PATCH',f'envios?id=eq.{eid}',{'estado':'importado','nota':f'importada como {novo}'})
    print(f'\n{len(aprovadas)} fic(s) acrescentada(s) ao catalogo.xlsx. Falta: python atualizar_assets.py (se enviaste ficheiros) e commit + push.')
