"""Mantém o catalogo.xlsx e as pastas de assets em dia.

Uso (terminal do VS Code, na pasta do projeto):
    pip install openpyxl           (só na primeira vez)
    python atualizar_assets.py                  faz tudo abaixo
    python atualizar_assets.py --normalizar-ids também troca ids com acento/maiúscula/espaço (ex.: "sob-proteção" → "sob-protecao"),
                                                renomeando a pasta e os caminhos no Excel
    python atualizar_assets.py --forcar         volta a preencher capa/pdf/epub/html mesmo que já tenham um caminho
    python atualizar_assets.py --limpar         move para assets/_arquivo_antigo as pastas que já não têm linha no Excel
                                                (por exemplo, as pastas antigas com acento depois de normalizar os ids). Não apaga nada.

O que faz, para cada linha da folha Fics:
  - cria assets/<id>/ com as pastas capa/, pdf/, capitulos/ e epub/ que ainda não existem
  - cor: se estiver vazia, atribui uma cor da paleta (bandeira lésbica + neon), sem repetir a da linha anterior
  - links (site, wattpad, ao3, perfil_autora): tira espaços, acrescenta https://, remove rastreadores (utm_, wp_…) e ?view_adult
  - capa: procura qualquer imagem (jpg, png, webp, svg, gif, avif…) em assets/<id>/capa/, ou capa.* / uma única imagem solta
  - pdf, epub, arquivo_html: preenche a coluna se o ficheiro existir (pdf/<id>.pdf, epub/<id>.epub, *.html)
  - capas de capítulo: renomeia capitulos/1.jpg, Cap1.png… para cap01.jpg, cap02.png…
  - avisa: linhas sem título (o site não as mostra), ids estranhos, pastas sem linha no Excel, fics sem capa
Só preenche células vazias ou com caminho que já não existe. Nunca apaga o que escreveste.
Faz uma cópia de segurança em catalogo.bak.xlsx. Fecha o Excel antes de correr.
"""
import glob,os,re,shutil,sys,unicodedata
from urllib.parse import urlsplit,urlunsplit,parse_qsl,urlencode
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
RAIZ=os.path.dirname(os.path.abspath(__file__)); os.chdir(RAIZ)
IMG=('.jpg','.jpeg','.jfif','.png','.webp','.svg','.gif','.avif','.bmp')
PALETA=['#d52d00','#ef7627','#d162a4','#b55690','#a30262','#7c4dff','#2f8fd0','#00a6b8','#e0457b','#5b3fd0']
XL='catalogo.xlsx'; FORCAR='--forcar' in sys.argv; NORM='--normalizar-ids' in sys.argv; LIMPAR='--limpar' in sys.argv
try: shutil.copy(XL,'catalogo.bak.xlsx')
except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
wb=load_workbook(XL); ws=wb['Fics']; h=[c.value for c in ws[1]]
for novo in ('epub','oneshot','leituras_ao3'):
    if novo not in h: ws.cell(1,len(h)+1,novo); h.append(novo)
ix={k:i for i,k in enumerate(h)}
rows=[r for r in ws.iter_rows(min_row=2) if r[ix['id']].value]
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
mudou=[];avisos=[]
ext=lambda f:os.path.splitext(f)[1].lower()
p=lambda *a:'/'.join(a)
def slug(t): t=unicodedata.normalize('NFKD',str(t)).encode('ascii','ignore').decode().lower(); return re.sub(r'-+','-',re.sub(r'[^a-z0-9]+','-',t)).strip('-')
def limpar(u):
    u=str(u or '').strip()
    if not u or u.startswith('assets/'): return u
    if not re.match(r'^https?://',u,re.I) and re.match(r'^[\w.-]+\.[a-z]{2,}(/|$)',u,re.I): u='https://'+u
    if not u.lower().startswith('http'): return u
    s=urlsplit(u)
    if 'wattpad.com' in s.netloc: q=''
    else: q=urlencode([(k,v) for k,v in parse_qsl(s.query) if not (k.startswith('utm_') or k.startswith('wp_') or k in ('view_adult','fbclid','si'))])
    return urlunsplit((s.scheme,s.netloc,s.path,q,s.fragment))
def preencher(r,col,valor,i):
    c=r[ix[col]]; atual=str(c.value or '').strip()
    if atual!=valor and (not atual or not os.path.exists(atual) or FORCAR): c.value=valor; mudou.append(f'{i}: {col} → {valor}')
# ids
ids=[str(r[ix['id']].value).strip() for r in rows]
for r in rows:
    i=str(r[ix['id']].value).strip()
    if re.search(r'[^a-z0-9-]',i):
        if NORM:
            novo=slug(i); k=2; base=novo
            while novo in ids and novo!=i: novo=f'{base}-{k}'; k+=1
            if os.path.isdir(p('assets',i)) and not os.path.exists(p('assets',novo)): os.rename(p('assets',i),p('assets',novo))
            for c in r:
                if isinstance(c.value,str) and f'assets/{i}/' in c.value: c.value=c.value.replace(f'assets/{i}/',f'assets/{novo}/')
            r[ix['id']].value=novo; ids[ids.index(i)]=novo; mudou.append(f'id "{i}" → "{novo}"')
        else: avisos.append(f'id "{i}" tem acento/maiúscula/espaço (funciona, mas é mais seguro sem; corre com --normalizar-ids)')
cor_i=0; ant=''
for r in rows:
    i=str(r[ix['id']].value).strip(); d=p('assets',i)
    if not str(r[ix['titulo']].value or '').strip(): avisos.append(f'{i}: sem título; o site não mostra esta fic até preencheres a coluna titulo')
    # links
    for col in ('site','wattpad','ao3','perfil_autora'):
        c=r[ix[col]]; novo=limpar(c.value)
        if c.value is not None and novo!=str(c.value): c.value=novo; mudou.append(f'{i}: link {col} limpo')
    # cor
    if not str(r[ix['cor']].value or '').strip():
        while PALETA[cor_i%len(PALETA)]==ant: cor_i+=1
        ant=PALETA[cor_i%len(PALETA)]; r[ix['cor']].value=ant; cor_i+=1; mudou.append(f'{i}: cor → {ant}')
    else: ant=str(r[ix['cor']].value)
    # pastas
    for s in ('capa','pdf','capitulos','epub'): os.makedirs(p(d,s),exist_ok=True)
    # capa
    caps=sorted(f for f in glob.glob(p(d,'capa','*')) if ext(f) in IMG)
    if len(caps)>1:
        pref=[f for f in caps if os.path.splitext(os.path.basename(f))[0].lower() in ('capa','cover','principal')]
        if not pref: avisos.append(f'{i}: {len(caps)} imagens em capa/; usei {os.path.basename(caps[0])} (deixa só uma, ou chama-lhe capa.jpg)')
        caps=pref or caps
    if not caps: caps=[f for f in glob.glob(p(d,'capa.*')) if ext(f) in IMG]
    if not caps:
        soltas=[f for f in glob.glob(p(d,'*')) if ext(f) in IMG]
        if len(soltas)==1: novo=p(d,'capa'+ext(soltas[0])); os.rename(soltas[0],novo); caps=[novo]; mudou.append(f'{i}: imagem renomeada para {os.path.basename(novo)}')
        elif len(soltas)>1: avisos.append(f'{i}: várias imagens soltas; põe a da capa na pasta capa/')
    if caps: preencher(r,'capa',caps[0].replace('\\','/'),i)
    elif not (r[ix['capa']].value and os.path.exists(str(r[ix['capa']].value))): avisos.append(f'{i}: ainda sem capa (põe a imagem na pasta assets/{i}/capa/)')
    # pdf / epub / html
    pdfs=glob.glob(p(d,'pdf','*.pdf')); alvo=p(d,'pdf',i+'.pdf')
    if os.path.exists(alvo): preencher(r,'pdf',alvo,i)
    elif len(pdfs)==1: preencher(r,'pdf',pdfs[0].replace('\\','/'),i)
    elif len(pdfs)>1: avisos.append(f'{i}: vários PDFs em pdf/; deixa só um ou chama-lhe {i}.pdf')
    ep=glob.glob(p(d,'epub','*.epub')); alvo=p(d,'epub',i+'.epub')
    if os.path.exists(alvo): preencher(r,'epub',alvo,i)
    elif len(ep)==1: preencher(r,'epub',ep[0].replace('\\','/'),i)
    hs=glob.glob(p(d,'*.html'))
    if hs: preencher(r,'arquivo_html',hs[0].replace('\\','/'),i)
    if len(hs)>1: avisos.append(f'{i}: mais de um .html na pasta; usei {os.path.basename(hs[0])}')
    # capas de capítulos
    for f in glob.glob(p(d,'capitulos','*')):
        b=os.path.basename(f); e=ext(f); m=re.search(r'(\d+)',b)
        if e not in IMG or not m: continue
        novo=p(d,'capitulos',f'cap{int(m.group(1)):02d}{e}')
        if f!=novo and not os.path.exists(novo): os.rename(f,novo); mudou.append(f'{i}: {b} → {os.path.basename(novo)}')
for d in sorted(os.listdir('assets')):
    if not os.path.isdir(p('assets',d)) or d in ids or d.startswith('_'): continue
    if LIMPAR:
        os.makedirs(p('assets','_arquivo_antigo'),exist_ok=True); dest=p('assets','_arquivo_antigo',d); k=2
        while os.path.exists(dest): dest=p('assets','_arquivo_antigo',f'{d}-{k}'); k+=1
        shutil.move(p('assets',d),dest); mudou.append(f'pasta assets/{d} (sem linha no Excel) movida para {dest}')
    else: avisos.append(f'pasta assets/{d} não tem linha no Excel (confere o id; para arrumar corre com --limpar)')
validacoes(ws,h)
try: wb.save(XL)
except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
print(f'\n{len(mudou)} alterações:'); [print('  +',m) for m in mudou]
print(f'\n{len(avisos)} avisos:'); [print('  !',a) for a in avisos]
print('\nPronto. Se o Live Server estiver aberto, recarrega com Ctrl+F5.')
