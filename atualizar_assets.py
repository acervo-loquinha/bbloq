"""Liga os ficheiros de assets/<id>/ ao catalogo.xlsx.

Uso (no terminal do VS Code, na pasta do projeto):
    pip install openpyxl        (só na primeira vez)
    python atualizar_assets.py

O que faz, para cada pasta assets/<id>/ (o <id> tem de existir na coluna id):
  - capa:   procura qualquer imagem (jpg, png, webp, svg, gif, avif, bmp…) na pasta assets/<id>/capa/,
            ou um ficheiro capa.* / uma única imagem solta em assets/<id>/, e preenche a coluna `capa`
  - pdf:    se houver pdf/<id>.pdf (ou um único PDF na pasta pdf/), preenche a coluna `pdf`
  - html:   se houver um .html na pasta, preenche a coluna `arquivo_html`
  - capas dos capítulos: renomeia capitulos/1.jpg, Cap1.png… para cap01.jpg, cap02.png…
  - cria as pastas pdf/ e capitulos/ que faltarem e avisa o que está fora do sítio
Só preenche células vazias ou com caminho que já não existe. Nunca apaga o que escreveste.
Faz uma cópia de segurança em catalogo.bak.xlsx. Fecha o Excel antes de correr.
"""
import os,re,shutil,sys,glob
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
RAIZ=os.path.dirname(os.path.abspath(__file__)); os.chdir(RAIZ)
IMG=('.jpg','.jpeg','.jfif','.png','.webp','.svg','.gif','.avif','.bmp')
XL='catalogo.xlsx'
try: shutil.copy(XL,'catalogo.bak.xlsx')
except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
wb=load_workbook(XL); ws=wb['Fics']; h=[c.value for c in ws[1]]; ix={k:i for i,k in enumerate(h)}
linhas={str(r[ix['id']].value).strip():r for r in ws.iter_rows(min_row=2) if r[ix['id']].value}
mudou=[];avisos=[]
def ext(f): return os.path.splitext(f)[1].lower()
def p(*a): return '/'.join(a)
def preencher(r,col,valor,i):
    c=r[ix[col]]; atual=str(c.value or '').strip()
    if atual!=valor and (not atual or not os.path.exists(atual) or '--forcar' in sys.argv):
        c.value=valor; mudou.append(f'{i}: {col} → {valor}')
for i,r in linhas.items():
    d=p('assets',i)
    for s in ('pdf','capitulos'): os.makedirs(p(d,s),exist_ok=True)
    # capa: pasta assets/<id>/capa/ (qualquer imagem), ficheiro capa.* ou uma única imagem solta
    caps=sorted(f for f in glob.glob(p(d,'capa','*')) if ext(f) in IMG)
    if len(caps)>1:
        pref=[f for f in caps if os.path.splitext(os.path.basename(f))[0].lower() in ('capa','cover','principal')]
        if not pref: avisos.append(f'{i}: {len(caps)} imagens em capa/; usei {os.path.basename(caps[0])} (deixa só uma, ou chama-lhe capa.jpg)')
        caps=pref or caps
    if not caps: caps=[f for f in glob.glob(p(d,'capa.*')) if ext(f) in IMG]
    if not caps:
        soltas=[f for f in glob.glob(p(d,'*')) if ext(f) in IMG]
        if len(soltas)==1:
            novo=p(d,'capa'+ext(soltas[0])); os.rename(soltas[0],novo); caps=[novo]; mudou.append(f'{i}: imagem renomeada para {os.path.basename(novo)}')
        elif len(soltas)>1: avisos.append(f'{i}: várias imagens soltas; põe a da capa na pasta capa/')
    if caps: preencher(r,'capa',caps[0].replace('\\','/'),i)
    # pdf
    pdfs=glob.glob(p(d,'pdf','*.pdf'))
    alvo=p(d,'pdf',i+'.pdf')
    if os.path.exists(alvo): preencher(r,'pdf',alvo,i)
    elif len(pdfs)==1: preencher(r,'pdf',pdfs[0].replace('\\','/'),i)
    elif len(pdfs)>1: avisos.append(f'{i}: vários PDFs em pdf/; deixa só um ou chama-lhe {i}.pdf')
    # html
    hs=glob.glob(p(d,'*.html'))
    if hs: preencher(r,'arquivo_html',hs[0].replace('\\','/'),i)
    if len(hs)>1: avisos.append(f'{i}: mais de um .html na pasta; usei {os.path.basename(hs[0])}')
    # capas de capítulos → cap01.jpg
    for f in glob.glob(p(d,'capitulos','*')):
        b=os.path.basename(f); e=ext(f); m=re.search(r'(\d+)',b)
        if e not in IMG or not m: continue
        novo=p(d,'capitulos',f'cap{int(m.group(1)):02d}{e}')
        if f!=novo and not os.path.exists(novo): os.rename(f,novo); mudou.append(f'{i}: {b} → {os.path.basename(novo)}')
    if not r[ix['capa']].value or not os.path.exists(str(r[ix['capa']].value)) :
        if not caps: avisos.append(f'{i}: ainda sem capa (põe a imagem na pasta assets/{i}/capa/)')
for d in sorted(os.listdir('assets')):
    if os.path.isdir(p('assets',d)) and d not in linhas: avisos.append(f'pasta assets/{d} não tem linha no Excel (confere o id)')
wb.save(XL)
print(f'\n{len(mudou)} alterações:'); [print('  +',m) for m in mudou]
print(f'\n{len(avisos)} avisos:'); [print('  !',a) for a in avisos]
print('\nPronto. Se o Live Server estiver aberto, recarrega com Ctrl+F5.')
