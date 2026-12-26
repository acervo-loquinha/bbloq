"""Preenche no catalogo.xlsx a sinopse (e, se quiseres, as tags) de cada fic a partir do resumo ("Summary") do AO3.

Uso (terminal do VS Code, na pasta bbloq, com o Excel FECHADO):
    pip install beautifulsoup4 lxml openpyxl          (só na primeira vez)
    python atualizar_sinopses.py                 só as fics com sinopse VAZIA, lendo o HTML do AO3 que está em assets/<id>/
    python atualizar_sinopses.py --ao3           também vai à página do AO3 para as fics que não têm HTML (precisa de internet; pausa entre pedidos)
    python atualizar_sinopses.py --tropes        também preenche a coluna tropes com as "Additional Tags" (só se estiver vazia)
    python atualizar_sinopses.py --forcar        volta a escrever mesmo onde já há texto (cuidado: substitui o que escreveste)
    python atualizar_sinopses.py --simular       mostra o que faria, sem gravar
    python atualizar_sinopses.py bones tss       só estes ids
Nunca apaga uma sinopse que já exista (a não ser com --forcar). Faz cópia de segurança em catalogo.bak.xlsx.
O site mostra só os primeiros 140 caracteres e o resto atrás de "Ver mais", por isso aqui guarda-se o resumo completo.
"""
import glob,os,re,shutil,sys,time,urllib.error,urllib.request
try:
    from bs4 import BeautifulSoup
    from openpyxl import load_workbook
except ImportError: sys.exit('Faltam bibliotecas: corre  pip install beautifulsoup4 lxml openpyxl')
try:
    import lxml; PARSER='lxml'
except ImportError: PARSER='html.parser'
os.chdir(os.path.dirname(os.path.abspath(__file__)))
XL='catalogo.xlsx'; LIM=1500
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
def limpar(q):
    ps=[p.get_text(' ',strip=True) for p in q.find_all('p')] or [q.get_text(' ',strip=True)]
    t=re.sub(r'\s+',' ',' '.join(x for x in ps if x)).strip()
    return (t[:LIM].rsplit(' ',1)[0]+'…') if len(t)>LIM else t
def ler(html):
    """devolve (sinopse, tags) de um HTML do AO3 (exportado ou página da fic)"""
    s=BeautifulSoup(html,PARSER); sin=''; tags=[]
    for p in s.find_all('p'):
        if p.get_text(strip=True)=='Summary':
            q=p.find_next_sibling()
            if q is not None and q.name=='blockquote': sin=limpar(q); break
    if not sin:
        q=s.select_one('div.summary blockquote, blockquote.summary')
        if q is not None: sin=limpar(q)
    for dt in s.select('dl.tags dt'):
        if dt.get_text(strip=True).rstrip(':')=='Additional Tags':
            dd=dt.find_next_sibling('dd'); tags=[a.get_text(strip=True) for a in dd.find_all('a')] if dd else []
    if not tags: tags=[a.get_text(strip=True) for a in s.select('dd.freeform.tags a.tag')]
    return sin,tags
def baixar(tipo,wid):
    url=f'https://archiveofourown.org/{tipo}/{wid}?view_adult=true'
    for tentativa in (1,2):
        try:
            req=urllib.request.Request(url,headers={'User-Agent':'Mozilla/5.0 (uso pessoal; Biblioteca Loquinha)','Accept-Language':'pt-BR,en;q=0.8'})
            return urllib.request.urlopen(req,timeout=40).read().decode('utf8','ignore')
        except urllib.error.HTTPError as e:
            if e.code==429 and tentativa==1: espera=int(e.headers.get('Retry-After') or 60); print(f'    AO3 pediu para esperar {espera}s…'); time.sleep(espera); continue
            print(f'    erro HTTP {e.code}'); return None
        except Exception as e: print('    erro:',e); return None
if __name__=='__main__':
    A=sys.argv[1:]; SIM='--simular' in A; FORCAR='--forcar' in A; REDE='--ao3' in A; TROPES='--tropes' in A; so=[a for a in A if not a.startswith('--')]
    if not SIM:
        try: shutil.copy(XL,'catalogo.bak.xlsx')
        except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
    wb=load_workbook(XL); ws=wb['Fics']; h=[c.value for c in ws[1]]
    for col in ('id','sinopse'):
        if col not in h: sys.exit(f'A folha Fics não tem a coluna "{col}".')
    ix={k:i for i,k in enumerate(h) if k}
    def gravar():
        if SIM: return
        validacoes(ws,h)
        try: wb.save(XL)
        except PermissionError: print('  (fecha o catalogo.xlsx no Excel para eu poder gravar)')
    n_sin=n_tr=0; sem_fonte=[]; fila_rede=[]
    for r in ws.iter_rows(min_row=2):
        i=str(r[ix['id']].value or '').strip()
        if not i or (so and i not in so): continue
        precisa_sin=FORCAR or not str(r[ix['sinopse']].value or '').strip()
        precisa_tr=TROPES and 'tropes' in ix and (FORCAR or not str(r[ix['tropes']].value or '').strip())
        if not (precisa_sin or precisa_tr): continue
        htmls=glob.glob(f'assets/{i}/*.html')
        if htmls:
            sin,tags=ler(open(htmls[0],encoding='utf8',errors='ignore').read())
            if precisa_sin and sin: print(f'  ✓ {i}: sinopse ({len(sin)} caracteres, do HTML)'); n_sin+=1; r[ix['sinopse']].value=sin if not SIM else r[ix['sinopse']].value
            if precisa_tr and tags: print(f'  ✓ {i}: {len(tags)} tags'); n_tr+=1; r[ix['tropes']].value=', '.join(tags) if not SIM else r[ix['tropes']].value
            if not ((precisa_sin and sin) or (precisa_tr and tags)): sem_fonte.append(i)
        else:
            m=re.search(r'/(works|chapters)/(\d+)',str(r[ix['ao3']].value or '')) if 'ao3' in ix else None
            if m and REDE: fila_rede.append((r,i,m[1],m[2],precisa_sin,precisa_tr))
            else: sem_fonte.append(i)
    por_obra={}
    try:
        for k,(r,i,tipo,wid,ps,pt) in enumerate(fila_rede,1):
            print(f'  [{k}/{len(fila_rede)}] {i}…',end=' ',flush=True)
            if wid not in por_obra:
                html=baixar(tipo,wid); por_obra[wid]=ler(html) if html else (None,None); time.sleep(8)
            sin,tags=por_obra[wid]
            if sin is None and tags is None: print('✗ não consegui ler'); continue
            feito=[]
            if ps and sin: feito.append('sinopse'); n_sin+=1; (not SIM) and setattr(r[ix['sinopse']],'value',sin)
            if pt and tags: feito.append(f'{len(tags)} tags'); n_tr+=1; (not SIM) and setattr(r[ix['tropes']],'value',', '.join(tags))
            print('✓ '+', '.join(feito) if feito else 'sem resumo na página')
            if k%5==0: gravar()
    except KeyboardInterrupt: print('\nInterrompido; a gravar o que já tenho…')
    gravar()
    print(f'\nPronto: {n_sin} sinopse(s) e {n_tr} conjunto(s) de tags {"encontrados (simulação, nada gravado)" if SIM else "preenchidos"}.')
    if sem_fonte: print(f'{len(sem_fonte)} fic(s) sem fonte para ler (sem HTML em assets/<id>/'+('' if REDE else ', e sem --ao3')+'): '+', '.join(sem_fonte[:12])+(' …' if len(sem_fonte)>12 else ''))
