"""Preenche no catalogo.xlsx a data da última atualização de cada fic, lida no AO3 e no Wattpad.

Colunas (criadas se não existirem):  atualizado_ao3 · atualizado_wattpad · atualizado_em (a mais recente das duas; é a que o site usa
para o bloco "Atualizadas recentemente" e para a data em cada cartão). As datas ficam em texto AAAA-MM-DD.

Uso (terminal do VS Code, na pasta bbloq, com o Excel FECHADO):
    pip install beautifulsoup4 lxml openpyxl          (só na primeira vez)
    python atualizar_datas.py --offline         só lê os HTMLs do AO3 que estão em assets/<id>/ (sem internet; usa a data do export)
    python atualizar_datas.py                   vai ao AO3 e ao Wattpad: fics sem data ou ainda "Em andamento" (as concluídas quase não mudam)
    python atualizar_datas.py --todas           refaz todas
    python atualizar_datas.py --simular         mostra o que faria, sem gravar
    python atualizar_datas.py bones tss         só estes ids
Há uma pausa entre pedidos (AO3: 8 s, Wattpad: 3 s). Grava a cada 5 fics e ao carregar Ctrl+C. Cópia de segurança: catalogo.bak.xlsx.
"""
import glob,json,os,re,shutil,sys,time,urllib.error,urllib.request
try:
    from bs4 import BeautifulSoup
    from openpyxl import load_workbook
    from copy import copy
except ImportError: sys.exit('Faltam bibliotecas: corre  pip install beautifulsoup4 lxml openpyxl')
os.chdir(os.path.dirname(os.path.abspath(__file__)))
XL='catalogo.xlsx'; DATA=re.compile(r'(\d{4}-\d{2}-\d{2})')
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
            alvo=x.hyperlink.target if x.hyperlink and isinstance(x.hyperlink.target,str) else ''
            if alvo.strip().startswith(('http://','https://')) and not (isinstance(v,str) and v.strip().startswith(('http://','https://','assets/'))):
                x.value=v=alvo.strip()   # o valor da célula tem de ser o endereço (é o que o site lê), mesmo que o texto visível fosse "Abrir fic"
            if isinstance(v,str) and v.strip().startswith(('http://','https://','assets/')):
                if not reverter:
                    if cliques:
                        if not x.hyperlink or x.hyperlink.target!=v.strip(): x.hyperlink=v.strip()
                    else: x.hyperlink=None
                    x.font=Font(name=x.font.name,sz=x.font.sz,b=x.font.b,i=x.font.i,color='0563C1',underline='single')
                else: x.font=Font(name=x.font.name,sz=x.font.sz,b=x.font.b,i=x.font.i)
def validacoes(ws,h):
    """Refaz as listas suspensas (ship, fandom, classificação, status, mostrar, oneshot) com opções dentro da própria célula.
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
def data_html(texto):
    """data de atualização no HTML exportado do AO3: Updated > Completed > Published"""
    t=re.sub(r'\s+',' ',BeautifulSoup(texto,'lxml' if _lxml() else 'html.parser').get_text(' '))
    for rot in ('Updated','Completed','Published'):
        m=re.search(rot+r':\s*(\d{4}-\d{2}-\d{2})',t)
        if m: return m[1]
    return ''
def _lxml():
    try: import lxml; return True
    except ImportError: return False
def pedir(url,json_=False):
    for tentativa in (1,2):
        try:
            req=urllib.request.Request(url,headers={'User-Agent':'Mozilla/5.0 (uso pessoal; Biblioteca Loquinha)','Accept-Language':'pt-BR,en;q=0.8'})
            t=urllib.request.urlopen(req,timeout=40).read().decode('utf8','ignore'); return t
        except urllib.error.HTTPError as e:
            if e.code==429 and tentativa==1: espera=int(e.headers.get('Retry-After') or 60); print(f'    pediram para esperar {espera}s…'); time.sleep(espera); continue
            print(f'    erro HTTP {e.code}'); return None
        except Exception as e: print('    erro:',e); return None
def data_ao3(pagina):
    m=re.search(r'<dd class="status">\s*(\d{4}-\d{2}-\d{2})\s*</dd>',pagina) or re.search(r'<dd class="published">\s*(\d{4}-\d{2}-\d{2})\s*</dd>',pagina)
    return m[1] if m else ''
def data_wattpad(texto):
    for pad in (r'"lastPublishedPart"\s*:\s*\{[^{}]*?"createDate"\s*:\s*"(\d{4}-\d{2}-\d{2})',r'"modifyDate"\s*:\s*"(\d{4}-\d{2}-\d{2})',r'"createDate"\s*:\s*"(\d{4}-\d{2}-\d{2})'):
        m=re.search(pad,texto)
        if m: return m[1]
    return ''
def novo_col(ws,h,nome):
    if nome in h: return
    ws.cell(1,len(h)+1,nome); h.append(nome)
    a=ws.cell(1,1); c=ws.cell(1,len(h)); c.font=copy(a.font); c.fill=copy(a.fill); c.alignment=copy(a.alignment)
    ws.column_dimensions[c.column_letter].width=14
if __name__=='__main__':
    A=sys.argv[1:]; SIM='--simular' in A; TODAS='--todas' in A; OFF='--offline' in A; so=[a for a in A if not a.startswith('--')]
    if not SIM:
        try: shutil.copy(XL,'catalogo.bak.xlsx')
        except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
    wb=load_workbook(XL); ws=wb['Fics']; h=[c.value for c in ws[1]]
    for nome in ('atualizado_ao3','atualizado_wattpad','atualizado_em'): novo_col(ws,h,nome)
    ix={k:i for i,k in enumerate(h) if k}
    def gravar():
        if SIM: return
        for nome in ('atualizado_ao3','atualizado_wattpad','atualizado_em'):
            for r in range(2,ws.max_row+1): ws.cell(r,ix[nome]+1).number_format='@'
        validacoes(ws,h)
        try: wb.save(XL)
        except PermissionError: print('  (fecha o catalogo.xlsx no Excel para eu poder gravar)')
    def val(r,k): return str(r[ix[k]].value or '').strip()
    def fixar(r):
        ds=[d for d in (val(r,'atualizado_ao3'),val(r,'atualizado_wattpad')) if d]
        if ds and not SIM: r[ix['atualizado_em']].value=max(ds)
        return max(ds) if ds else ''
    n=0; fila=[]; sem=[]
    for r in ws.iter_rows(min_row=2):
        i=val(r,'id')
        if not i or (so and i not in so): continue
        precisa=TODAS or not val(r,'atualizado_em') or (val(r,'status').lower()!='concluída' and not OFF)
        if OFF:
            if val(r,'atualizado_em') and not TODAS: continue
            htmls=glob.glob(f'assets/{i}/*.html')
            if not htmls: sem.append(i); continue
            d=data_html(open(htmls[0],encoding='utf8',errors='ignore').read())
            if d:
                if not SIM: r[ix['atualizado_ao3']].value=d
                fixar(r) if not SIM else None; n+=1; print(f'  ✓ {i}: {d} (do HTML)')
            else: sem.append(i)
            continue
        if not precisa: continue
        ma=re.search(r'/(works|chapters)/(\d+)',val(r,'ao3')); mw=re.search(r'wattpad\.com/(?:story/)?(\d+)',val(r,'wattpad'))
        if ma or mw: fila.append((r,i,ma,mw))
        else: sem.append(i)
    cache={}
    try:
        for k,(r,i,ma,mw) in enumerate(fila,1):
            print(f'  [{k}/{len(fila)}] {i}…',end=' ',flush=True); feito=[]
            if ma:
                ch=('a',ma[2])
                if ch not in cache:
                    p=pedir(f'https://archiveofourown.org/{ma[1]}/{ma[2]}?view_adult=true'); cache[ch]=data_ao3(p) if p else ''; time.sleep(8)
                if cache[ch]:
                    feito.append('AO3 '+cache[ch]); (not SIM) and setattr(r[ix['atualizado_ao3']],'value',cache[ch])
            if mw:
                ch=('w',mw[1])
                if ch not in cache:
                    p=pedir(f'https://www.wattpad.com/api/v3/stories/{mw[1]}?fields=modifyDate,lastPublishedPart(createDate)')
                    d=data_wattpad(p) if p else ''
                    if not d:
                        p=pedir(f'https://www.wattpad.com/story/{mw[1]}'); d=data_wattpad(p) if p else ''
                    cache[ch]=d; time.sleep(3)
                if cache[ch]:
                    feito.append('Wattpad '+cache[ch]); (not SIM) and setattr(r[ix['atualizado_wattpad']],'value',cache[ch])
            fixar(r); n+=1 if feito else 0
            print('✓ '+', '.join(feito) if feito else '✗ não consegui ler')
            if k%5==0: gravar()
    except KeyboardInterrupt: print('\nInterrompido; a gravar o que já tenho…')
    for r in ws.iter_rows(min_row=2):
        if val(r,'id'): fixar(r)
    gravar()
    print(f'\nPronto: {n} fic(s) com data {"encontrada (simulação, nada gravado)" if SIM else "atualizada"}.')
    if sem: print(f'{len(sem)} fic(s) sem fonte (sem link do AO3/Wattpad ou sem HTML'+(' em assets/<id>/' if OFF else '')+'): '+', '.join(sem[:10])+(' …' if len(sem)>10 else ''))
