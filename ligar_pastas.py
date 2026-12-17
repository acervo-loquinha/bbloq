"""Liga as pastas de assets às linhas do catalogo.xlsx quando o nome da pasta NÃO bate com o id.

Casos que resolve (exemplos reais):
  - id com acento e pasta sem acento      (fic-do-divórcio  ↔  assets/fic-do-divorcio/)
  - id com uma letra diferente            (beijo-blues-poesia  ↔  assets/beijos-blues-poesia/)
  - pasta com outro nome mas o HTML tem o título da fic  (historia-nos-duas  ↔  assets/desmemoriduda/)

Uso (terminal do VS Code, na pasta do projeto, com o Excel FECHADO):
    pip install openpyxl beautifulsoup4 lxml      (só na primeira vez)
    python ligar_pastas.py              liga as pastas e depois corre o atualizar_assets.py
    python ligar_pastas.py --so-ligar   só liga as pastas, sem correr o atualizar_assets.py
    python ligar_pastas.py --ver        só mostra o que faria, sem alterar nada

Só mexe em linhas que ainda NÃO têm ficheiros e em pastas que NÃO têm linha. Quando liga, muda o id da linha
para o nome da pasta (que tem os ficheiros), corrige os caminhos dessa linha e apaga a pasta antiga se estiver vazia.
Faz cópia de segurança em catalogo.bak.xlsx. Pastas que não encontram linha são só listadas: acrescenta a linha no Excel.
"""
import difflib,os,re,shutil,subprocess,sys,unicodedata
try:
    from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
RAIZ=os.path.dirname(os.path.abspath(__file__)); os.chdir(RAIZ)
VER='--ver' in sys.argv; SO_LIGAR='--so-ligar' in sys.argv
def norm(s):
    s=unicodedata.normalize('NFD',str(s or '')).encode('ascii','ignore').decode().lower()
    return re.sub(r'[^a-z0-9]+','-',s).strip('-')
def tem_ficheiros(p):
    return os.path.isdir(p) and any(f for _,_,fs in os.walk(p) for f in fs if f!='.gitkeep')
def titulo_html(p):
    try: from bs4 import BeautifulSoup
    except ImportError: return ''
    for f in sorted(os.listdir(p)):
        if f.lower().endswith('.html'):
            s=BeautifulSoup(open(os.path.join(p,f),encoding='utf-8',errors='ignore').read(),'lxml')
            m=s.find('p',class_='message'); b=m.find('b') if m else None
            t=b.get_text(' ',strip=True) if b else (s.title.get_text(strip=True) if s.title else '')
            return t.rsplit(' - ',2)[0] if not b else t
    return ''
wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; H=[c.value for c in ws[1]]
ci={k:i for i,k in enumerate(H)}
linhas=[r for r in ws.iter_rows(min_row=2) if r[ci['id']].value]
ids={str(r[ci['id']].value).strip() for r in linhas}
pastas=sorted(d for d in os.listdir('assets') if os.path.isdir(os.path.join('assets',d)))
orfas=[d for d in pastas if d not in ids and tem_ficheiros(os.path.join('assets',d))]
cand=[r for r in linhas if not tem_ficheiros(os.path.join('assets',str(r[ci['id']].value).strip()))]
pares=[]
for d in orfas:
    t=norm(titulo_html(os.path.join('assets',d)))
    for r in cand:
        rid=str(r[ci['id']].value).strip()
        sid=difflib.SequenceMatcher(None,norm(rid),norm(d)).ratio()
        stt=1.0 if t and t==norm(r[ci['titulo']].value) else 0
        sc=max(sid,stt)
        if sc>=0.88: pares.append((sc,d,r))
pares.sort(key=lambda x:-x[0]); usadas=set(); feitos=0
for sc,d,r in pares:
    rid=str(r[ci['id']].value).strip()
    if d in usadas or rid in usadas: continue
    usadas.update([d,rid]); feitos+=1
    print(f'  ✓ {rid}  →  assets/{d}/   ({r[ci["titulo"]].value})')
    if VER: continue
    for c in r:
        if isinstance(c.value,str): c.value=c.value.replace(f'assets/{rid}/',f'assets/{d}/')
    r[ci['id']].value=d
    antiga=os.path.join('assets',rid)
    if os.path.isdir(antiga) and not tem_ficheiros(antiga): shutil.rmtree(antiga)
sobra=[d for d in orfas if d not in usadas]
for d in sobra: print(f'  ! assets/{d}/ tem ficheiros mas não encontrei a linha: acrescenta-a no Excel (id = {d})')
if not feitos and not sobra: print('  Tudo certo: nenhuma pasta fora do sítio.')
if VER: sys.exit(0)
if feitos:
    shutil.copy('catalogo.xlsx','catalogo.bak.xlsx'); wb.save('catalogo.xlsx')
if not SO_LIGAR and os.path.exists('atualizar_assets.py'):
    print('\nA correr atualizar_assets.py…'); subprocess.run([sys.executable,'atualizar_assets.py'])
