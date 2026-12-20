"""Gera os PDFs a partir dos HTMLs do AO3 que estão em assets/<id>/.

Uso (terminal do VS Code, na pasta do projeto):
    python gerar_pdfs.py            gera só os PDFs que faltam ou que estão desatualizados
                                    (HTML mais recente que o PDF)
    python gerar_pdfs.py --todas    refaz todos
                                    (também refaz sozinho o PDF de uma fic cuja capa foi acrescentada ou trocada)
    python gerar_pdfs.py bones      só a(s) fic(s) indicada(s) pelo id

Se a fic tem capa (coluna `capa` do catalogo.xlsx ou assets/<id>/capa/), ela entra como primeira página do PDF, em formato VERTICAL (1200x1920; precisa do pillow).
Precisa do Google Chrome ou Edge instalado. No fim mostra o resumo e atualiza a coluna `pdf`
do catalogo.xlsx (se o openpyxl estiver instalado; fecha o Excel antes).
"""
import base64,glob,hashlib,os,pathlib,re,shutil,subprocess,sys,time

MIME_CAPA={'jpg':'image/jpeg','jpeg':'image/jpeg','png':'image/png','gif':'image/gif','webp':'image/webp'}
def achar_capa(i,c=''):
    """Caminho da capa da fic: a da coluna `capa` do catálogo (se for um ficheiro local) ou a que está em assets/<id>/capa/ ou assets/<id>/capa.*"""
    c=str(c or '').strip()
    cands=[c] if c and not c.startswith(('http://','https://','data:')) else []
    cands+=sorted(glob.glob(f'assets/{i}/capa/*'))+sorted(glob.glob(f'assets/{i}/capa.*'))
    for f in cands:
        if os.path.isfile(f) and os.path.splitext(f)[1].lower().strip('.') in MIME_CAPA: return f
VERT=(1200,1920)   # capa VERTICAL (proporção 1:1,6, a recomendada para Kindle) usada no EPUB e no PDF. No site a capa continua horizontal.
def _tem_pil():
    try: import PIL; return True
    except ImportError: return False
AVISO_VERT={}
def capa_vertical(f):
    """JPEG vertical da capa para EPUB/PDF (nada da imagem é cortado), ou None se não der (e então AVISO_VERT[f] diz porquê).
    Capa já vertical (proporção até 3:4): só é redimensionada, sem corte e sem faixas. Capa horizontal ou quadrada: aparece inteira,
    centrada num quadro 1200x1920 (1:1,6, o formato do Kindle), sobre um fundo desfocado da própria imagem.
    Usa o original de capas_originais/ (guardado pelo padronizar_capas.py), se existir, porque a versão do site já foi cortada na horizontal."""
    AVISO_VERT.pop(f,None); ext=os.path.splitext(f)[1].lower().strip('.')
    if ext not in ('jpg','jpeg','png','webp','gif'): AVISO_VERT[f]='formato sem versão vertical (.%s): usei a capa como está'%ext; return None
    try: from PIL import Image,ImageFilter,ImageEnhance,ImageOps; import io
    except ImportError: AVISO_VERT[f]='pillow não instalado (pip install pillow): usei a capa como está, horizontal'; return None
    try:
        o=os.path.join('capas_originais',f); tem=os.path.exists(o)
        im=ImageOps.exif_transpose(Image.open(o if tem else f)).convert('RGB'); W,H=VERT
        if not tem and im.size==(900,600): AVISO_VERT[f]='só existe a versão do site (900x600, já cortada): ponha o original em capas_originais/ para a capa vertical sair inteira'
        if im.width/im.height<=0.75:                        # já vertical: cabe inteira, sem corte e sem faixas
            k=min(W/im.width,H/im.height); out=im.resize((round(im.width*k),round(im.height*k)),Image.LANCZOS)
        else:                                                # horizontal/quadrada: inteira sobre fundo desfocado
            out=ImageEnhance.Brightness(ImageOps.fit(im,(W,H),Image.LANCZOS).filter(ImageFilter.GaussianBlur(40))).enhance(0.55)
            h=round(im.height*W/im.width); out.paste(im.resize((W,h),Image.LANCZOS),(0,(H-h)//2))
        b=io.BytesIO(); out.save(b,'JPEG',quality=90,optimize=True); return b.getvalue()
    except Exception as e: AVISO_VERT[f]='não consegui montar a capa vertical (%s): usei a capa como está'%str(e)[:60]; return None
def assinatura_capa(f):
    """Identifica o conteúdo da capa (não a data do ficheiro, que muda de computador para computador)."""
    return hashlib.sha1(open(f,'rb').read()+b'|vertical-1200x1920-v2'+(b'|pil' if _tem_pil() else b'')).hexdigest()[:16] if f else 'nenhuma'
def ler_assinatura(p): return open(p,encoding='utf-8').read().strip() if os.path.exists(p) else 'nenhuma'
def html_com_capa(f,capa,tmp):
    """Cópia do HTML com a capa numa primeira página (a capa fica dentro do próprio PDF)."""
    h=open(f,encoding='utf8',errors='ignore').read()
    v=capa_vertical(capa)
    b64=base64.b64encode(v if v else open(capa,'rb').read()).decode(); mime='image/jpeg' if v else MIME_CAPA[os.path.splitext(capa)[1].lower().strip('.')]
    bloco='<div style="page-break-after:always;break-after:page;text-align:center;margin:0;padding:0"><img alt="Capa" src="data:%s;base64,%s" style="max-width:100%%;max-height:92vh;object-fit:contain"></div>'%(mime,b64)
    m=re.search(r'<body[^>]*>',h,re.I)
    open(tmp,'w',encoding='utf8').write(h[:m.end()]+bloco+h[m.end():] if m else bloco+h)
RAIZ=os.path.dirname(os.path.abspath(__file__)); os.chdir(RAIZ)
cands=[os.environ.get('CHROME')]+[shutil.which(x) for x in ('chrome','google-chrome','chromium','msedge')]+[
 r'C:\Program Files\Google\Chrome\Application\chrome.exe',r'C:\Program Files (x86)\Google\Chrome\Application\chrome.exe',
 r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',r'C:\Program Files\Microsoft\Edge\Application\msedge.exe',
 '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome']
chrome=next((c for c in cands if c and os.path.exists(c)),None)
if not chrome: sys.exit('Não encontrei o Chrome/Edge. Abre o HTML no navegador e usa Ctrl+P > Salvar como PDF.')
todas='--todas' in sys.argv; so=[a for a in sys.argv[1:] if not a.startswith('--')]
novos=[];iguais=[];falhas=[];semcapa={};avisos_vert={}
if not _tem_pil(): print('⚠ pillow não está instalado: as capas vão sair como estão no site (horizontais). Corre: pip install pillow\n')
htmls=[f for f in sorted(glob.glob('assets/*/*.html')) if not os.path.basename(f).startswith('_pdf_') and (not so or os.path.basename(os.path.dirname(f)) in so)]
capa_cat={}
try:
    from openpyxl import load_workbook
    _ws=load_workbook('catalogo.xlsx')['Fics']; _h=[c.value for c in _ws[1]]
    ids_cat={str(r[_h.index('id')]).strip() for r in _ws.iter_rows(min_row=2,values_only=True) if r[_h.index('id')]}
    if 'capa' in _h: capa_cat={str(r[_h.index('id')]).strip():r[_h.index('capa')] for r in _ws.iter_rows(min_row=2,values_only=True) if r[_h.index('id')]}
    ign=sorted({os.path.basename(os.path.dirname(f)) for f in htmls if os.path.basename(os.path.dirname(f)) not in ids_cat and not os.path.basename(os.path.dirname(f)).startswith('_')})
    htmls=[f for f in htmls if os.path.basename(os.path.dirname(f)) in ids_cat]
    if ign: print('Pastas ignoradas (não têm linha no catalogo.xlsx):',', '.join(ign),'\n  → para arrumar: python atualizar_assets.py --limpar\n')
except Exception: pass
if not htmls: sys.exit('Não encontrei nenhum HTML em assets/<id>/.')
print(f'A verificar {len(htmls)} fic(s)…\n')
for f in htmls:
    d=os.path.dirname(f); i=os.path.basename(d); out=f'{d}/pdf/{i}.pdf'
    capa=achar_capa(i,capa_cat.get(i)); sig=assinatura_capa(capa); sigf=f'{d}/pdf/.capa'
    if not capa:
        c=str(capa_cat.get(i) or '').strip()
        semcapa[i]=f"o caminho '{c}' da coluna capa não existe" if c and not c.startswith(('http://','https://','data:')) else f'nenhuma capa encontrada (coluna capa do catálogo ou pasta assets/{i}/capa/)'
    if os.path.exists(out) and not todas and os.path.getmtime(out)>=os.path.getmtime(f) and ler_assinatura(sigf)==sig:
        iguais.append(i); print(f'  = {i}: já tem PDF atualizado (ignorado){"" if capa else " — SEM CAPA"}'); continue
    os.makedirs(f'{d}/pdf',exist_ok=True); antes=os.path.getmtime(out) if os.path.exists(out) else 0
    print(f'  … {i}: a gerar o PDF{" com capa" if capa else ""} (pode demorar)',flush=True)
    alvo=f; tmp=f'{d}/_pdf_capa.html'
    if capa: html_com_capa(f,capa,tmp); alvo=tmp
    try: subprocess.run([chrome,'--headless','--disable-gpu','--no-pdf-header-footer','--virtual-time-budget=20000',f'--print-to-pdf={os.path.abspath(out)}',pathlib.Path(os.path.abspath(alvo)).as_uri()],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL,timeout=600)
    except subprocess.TimeoutExpired: pass
    finally:
        if os.path.exists(tmp): os.remove(tmp)
    if os.path.exists(out) and os.path.getmtime(out)>antes and os.path.getsize(out)>1000:
        open(sigf,'w',encoding='utf-8').write(sig)
        if capa and AVISO_VERT.get(capa): print(f'     ⚠ {AVISO_VERT[capa]}'); avisos_vert[i]=AVISO_VERT[capa]
        novos.append(i); print(f'  ✓ {i}: PDF gerado ({os.path.getsize(out)//1024} KB{", com capa" if capa else ", SEM CAPA"}) → {out}')
    else: falhas.append(i); print(f'  ✗ {i}: não consegui gerar o PDF')
print(f'\nResumo: {len(novos)} gerado(s), {len(iguais)} já atualizado(s), {len(falhas)} com erro.')
if avisos_vert:
    print(f'\nCapas que não ficaram bem na versão vertical ({len(avisos_vert)}):')
    for i,m in avisos_vert.items(): print(f'  - {i}: {m}')
if semcapa:
    print(f'\nSem capa no PDF ({len(semcapa)}):')
    for i,m in semcapa.items(): print(f'  - {i}: {m}')
if falhas: print('Falharam:',', '.join(falhas),'(tenta abrir o HTML no Chrome e usar Ctrl+P)')
try:
    from openpyxl import load_workbook
    wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; h=[c.value for c in ws[1]]; ix={k:n for n,k in enumerate(h)}; n=0
    for r in ws.iter_rows(min_row=2):
        i=r[ix['id']].value
        if i and os.path.exists(f'assets/{i}/pdf/{i}.pdf') and r[ix['pdf']].value!=f'assets/{i}/pdf/{i}.pdf': r[ix['pdf']].value=f'assets/{i}/pdf/{i}.pdf'; n+=1
    if n: wb.save('catalogo.xlsx')
    print(f'Coluna pdf do Excel: {n} linha(s) atualizada(s).')
except ImportError: print('(openpyxl não instalado: confere a coluna pdf à mão, ou corre atualizar_assets.py)')
except PermissionError: print('(fecha o catalogo.xlsx no Excel e corre atualizar_assets.py para ligar os PDFs)')
