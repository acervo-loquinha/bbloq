"""Transforma o HTML (export do AO3) de cada fic num EPUB para baixar.

Uso (terminal do VS Code, na pasta do projeto):
    pip install beautifulsoup4 lxml openpyxl      (só na primeira vez)
    python gerar_epubs.py              gera os EPUBs que faltam ou estão desatualizados
    python gerar_epubs.py --todas      refaz todos
                                       (também refaz sozinho o EPUB de uma fic cuja capa foi acrescentada ou trocada)
    A capa do EPUB é VERTICAL (1200x1920, boa para Kindle), feita a partir da capa da fic; precisa do pillow.
    python gerar_epubs.py bones        só a(s) fic(s) indicada(s) pelo id

Cria assets/<id>/epub/<id>.epub e preenche no catalogo.xlsx as colunas `epub`, `oneshot` e `capitulos`
(capitulos = quantos capítulos o HTML tem até agora; o site mostra esse número no cartão de cada fic)
(oneshot = sim quando a fic tem 1 capítulo; só preenche se estiver vazio). Fecha o Excel antes.
Imagens que estão em links externos não entram no EPUB (só as que estão dentro do HTML).
"""
import datetime,glob,hashlib,html as H,os,re,sys,uuid,zipfile,base64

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
try: from bs4 import BeautifulSoup
except ImportError: sys.exit('Falta o BeautifulSoup: corre  pip install beautifulsoup4 lxml openpyxl')
try:
    import lxml; PARSER='lxml'
except ImportError: PARSER='html.parser'
RAIZ=os.path.dirname(os.path.abspath(__file__)); os.chdir(RAIZ)
def validacoes(ws,h):
    """Refaz as listas suspensas (ship, fandom, classificação, status, mostrar, oneshot) com opções dentro da própria célula,
    que funcionam no Excel, Google Sheets e LibreOffice. Podes escrever outro valor se quiseres (a lista é só sugestão)."""
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.utils import get_column_letter as L
    ws.data_validations.dataValidation=[]
    listas={'mostrar':'sim,não','ship':'Loquinha (Lorena e Juquinha),Medveguillen,Juminha (Juma e Juquinha),Florina (Flora e Celina),Outro','fandom':'Loquinha,Medveguillen,Pantanal,Vermelho Sangue,Outro',
            'classif':'Livre,+16,+18,Gatilho emocional','status':'Concluída,Em andamento','oneshot':'sim,não'}
    for nome,ops in listas.items():
        if nome in h:
            dv=DataValidation(type='list',formula1='"'+ops+'"',allow_blank=True,showErrorMessage=False); ws.add_data_validation(dv); c=L(h.index(nome)+1); dv.add(f'{c}2:{c}1000')
CSS='''body{font-family:Georgia,serif;line-height:1.55;margin:0 4%}h1{font-size:1.4em;margin:1.2em 0 .8em}h2{font-size:1.15em}
p{margin:0 0 .9em;text-align:justify}img{max-width:100%;height:auto}.nota{background:#fff1a6;color:#3a1a2e;border:1px solid #c9a800;border-radius:4px;padding:.6em .9em;margin:1em 0;font-size:.92em}
.nota b{display:block;font:bold .7em sans-serif;letter-spacing:.08em;text-transform:uppercase;margin-bottom:.4em}.nota p{text-align:left}.info p{text-align:left}.capa{text-align:center}'''
ctrl=re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')
esc=lambda x:H.escape(x or '',quote=True)
def pagina(titulo,corpo): return ctrl.sub('','<?xml version="1.0" encoding="utf-8"?>\n<!DOCTYPE html>\n<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" lang="pt-BR" xml:lang="pt-BR"><head><meta charset="utf-8"/><title>%s</title><link rel="stylesheet" type="text/css" href="style.css"/></head><body>%s</body></html>'%(esc(titulo),corpo))
MIME={'jpg':'image/jpeg','jpeg':'image/jpeg','png':'image/png','gif':'image/gif','svg':'image/svg+xml'}
def meta_html(s):
    m={}; t=s.find('h1'); m['titulo']=t.get_text(strip=True) if t else ''
    a=s.select_one('.byline a[rel=author]'); m['autor']=a.get_text(strip=True) if a else ''
    return m
def bq(root,lab):
    for p in root.find_all('p'):
        if p.get_text(' ',strip=True)==lab:
            q=p.find_next_sibling()
            if q is not None and q.name=='blockquote' and q.get_text(strip=True): return q
def fora(s,ch,lab):
    for p in s.find_all('p'):
        if p.get_text(' ',strip=True)==lab and not any(x is ch for x in p.parents):
            q=p.find_next_sibling()
            if q is not None and q.name=='blockquote' and q.get_text(strip=True): return q
def nota(tit,q,c=''): return '<div class="nota %s"><b>%s</b>%s</div>'%(c,esc(tit),q.decode_contents()) if q is not None else ''
def contar_caps(f):
    """Quantos capítulos o HTML (export do AO3) tem até agora; 1 se não houver divisão em capítulos."""
    s=BeautifulSoup(open(f,encoding='utf8',errors='ignore').read(),PARSER); ch=s.select_one('#chapters')
    return (len(ch.select('h2.heading')) if ch else 0) or 1
def capitulos(s):
    ch=s.select_one('#chapters'); hs=ch.select('h2.heading') if ch else []
    if not hs: return [('Texto',ch.decode_contents() if ch else '')]
    ini=fora(s,ch,'Notes'); fim=fora(s,ch,'End Notes'); out=[]
    for i,h in enumerate(hs):
        meta=h.find_parent(class_='meta'); corpo=''; ff=''
        for e in meta.find_next_siblings():
            cl=e.get('class') or []
            if 'meta' in cl and 'group' in cl: break
            if e.name=='div' and 'userstuff' in cl and not corpo: corpo=e.decode_contents()
            elif 'meta' in cl and (e.get('id') or '').startswith('endnotes'): ff+=nota('Nota final de quem escreve',bq(e,'Chapter End Notes'),'fim')
        a=(nota('Nota de quem escreve (sobre a fic)',ini) if i==0 else '')+nota('Resumo do capítulo',bq(meta,'Chapter Summary'))+nota('Nota de quem escreve',bq(meta,'Chapter Notes'))
        if i==len(hs)-1: ff+=nota('Nota final de quem escreve (sobre a fic)',fim,'fim')
        t=re.sub(r'^Chapter\s*(\d+)\s*:?\s*',lambda m:'Capítulo %s%s'%(m[1],': ' if ':' in m[0] else ''),re.sub(r'\s+',' ',h.get_text()).strip())
        out.append((t,a+corpo+ff))
    return out
def imagens(corpo,livro):
    s=BeautifulSoup('<div>'+corpo+'</div>',PARSER)
    for im in s.find_all('img'):
        src=im.get('src') or ''; m=re.match(r'data:image/(\w+)(?:\+xml)?;base64,(.*)',src,re.S)
        if m and m[1].lower() in MIME:
            n='img%d.%s'%(len(livro['imgs'])+1,m[1].lower().replace('jpeg','jpg')); 
            try: livro['imgs'].append((n,base64.b64decode(m[2]))); im['src']='images/'+n; [im.attrs.pop(k,None) for k in ('srcset','width','height')]
            except Exception: im.decompose()
        else: im.decompose()
    for t in s.find_all(['script','style','iframe']): t.decompose()
    return s.div.decode_contents()
def ler_capa_epub(f):
    """(nome, bytes, mime) da capa, ou None. O EPUB aceita jpg, png, gif e svg; capas em webp são convertidas para jpg (precisa do pillow)."""
    if not f: return None
    v=capa_vertical(f)
    if v: return ('cover.jpg',v,'image/jpeg')
    e=os.path.splitext(f)[1].lower().strip('.')
    if e in MIME: return ('cover.'+e.replace('jpeg','jpg'),open(f,'rb').read(),MIME[e])
    if e=='webp':
        try:
            from PIL import Image; import io
            b=io.BytesIO(); Image.open(f).convert('RGB').save(b,'JPEG',quality=90); return ('cover.jpg',b.getvalue(),'image/jpeg')
        except Exception: return None
def construir(html_path,saida,info):
    s=BeautifulSoup(open(html_path,encoding='utf8',errors='ignore').read(),PARSER); mh=meta_html(s)
    titulo=info.get('titulo') or mh['titulo'] or 'Fic'; autor=info.get('autora') or mh['autor'] or 'Autoria não informada'
    caps=capitulos(s); livro={'imgs':[]}; arqs=[]; 
    sinopse=''; p=[x for x in s.find_all('p') if x.get_text(strip=True)=='Summary']
    if p and p[0].find_next_sibling() is not None and p[0].find_next_sibling().name=='blockquote': sinopse=p[0].find_next_sibling().decode_contents()
    inf='<h1>%s</h1><div class="info"><p><b>Escrito por:</b> %s</p>%s%s</div>'%(esc(titulo),esc(autor),('<p><b>Casal:</b> %s</p>'%esc(info['ship'])) if info.get('ship') else '',('<h2>Resumo</h2>'+sinopse) if sinopse else '')
    arqs.append(('info.xhtml','Informações',inf))
    for n,(t,c) in enumerate(caps,1): arqs.append((f'cap{n:03d}.xhtml',t,'<h1>%s</h1>%s'%(esc(t),imagens(c,livro))))
    capa=ler_capa_epub(achar_capa(info['id'],info.get('capa')))
    uid=uuid.uuid5(uuid.NAMESPACE_URL,'biblioteca-loquinha/'+info['id'])
    man=['<item id="css" href="style.css" media-type="text/css"/>','<item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>']
    spine=[]
    if capa: man.append('<item id="cover-img" href="images/%s" media-type="%s" properties="cover-image"/>'%(capa[0],capa[2])); man.append('<item id="cover" href="cover.xhtml" media-type="application/xhtml+xml"/>'); spine.append('<itemref idref="cover"/>')
    for k,(f,t,_) in enumerate(arqs): man.append('<item id="p%d" href="%s" media-type="application/xhtml+xml"/>'%(k,f)); spine.append('<itemref idref="p%d"/>'%k)
    for n,_ in livro['imgs']: man.append('<item id="i-%s" href="images/%s" media-type="%s"/>'%(n.replace('.','-'),n,MIME[n.rsplit('.',1)[1]]))
    now=datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
    opf='<?xml version="1.0" encoding="utf-8"?>\n<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="uid" xml:lang="pt-BR"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:identifier id="uid">urn:uuid:%s</dc:identifier><dc:title>%s</dc:title><dc:creator>%s</dc:creator><dc:language>pt-BR</dc:language>%s<meta property="dcterms:modified">%s</meta></metadata><manifest>%s</manifest><spine>%s</spine></package>'%(uid,esc(titulo),esc(autor),(('<dc:description>%s</dc:description>'%esc(re.sub(r'<[^>]+>','',sinopse).strip())) if sinopse else '')+('<meta name="cover" content="cover-img"/>' if capa else ''),now,''.join(man),''.join(spine))
    nav=pagina(titulo,'<nav epub:type="toc" id="toc"><h1>Índice</h1><ol>%s</ol></nav>'%''.join('<li><a href="%s">%s</a></li>'%(f,esc(t)) for f,t,_ in arqs))
    os.makedirs(os.path.dirname(saida),exist_ok=True)
    with zipfile.ZipFile(saida,'w') as z:
        z.writestr(zipfile.ZipInfo('mimetype'),'application/epub+zip',compress_type=zipfile.ZIP_STORED)
        D=zipfile.ZIP_DEFLATED
        z.writestr('META-INF/container.xml','<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>',D)
        z.writestr('OEBPS/content.opf',opf,D); z.writestr('OEBPS/nav.xhtml',nav,D); z.writestr('OEBPS/style.css',CSS,D)
        if capa: z.writestr('OEBPS/images/'+capa[0],capa[1],D); z.writestr('OEBPS/cover.xhtml',pagina(titulo,'<div class="capa"><img src="images/%s" alt="Capa"/></div>'%capa[0]),D)
        for f,t,c in arqs: z.writestr('OEBPS/'+f,pagina(t,c),D)
        for n,b in livro['imgs']: z.writestr('OEBPS/images/'+n,b,D)
    return len(caps)
if __name__=='__main__':
    todas='--todas' in sys.argv; so=[a for a in sys.argv[1:] if not a.startswith('--')]
    cat={}; wb=ws=ix=None
    try:
        from openpyxl import load_workbook
        wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; h=[c.value for c in ws[1]]
        for nome in ('epub','oneshot','capitulos'):
            if nome not in h: ws.cell(1,len(h)+1,nome); h.append(nome)
        ix={k:n for n,k in enumerate(h)}
        for r in ws.iter_rows(min_row=2):
            if r[ix['id']].value: cat[str(r[ix['id']].value).strip()]=(r,{k:r[n].value for k,n in ix.items() if n<len(r)})
    except ImportError: print('(openpyxl não instalado: o EPUB sai sem título/autora do Excel e sem atualizar o catálogo)')
    except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
    novos=[];iguais=[];falhas=[];semcapa={};avisos_vert={}
    if not _tem_pil(): print('⚠ pillow não está instalado: as capas vão sair como estão no site (horizontais). Corre: pip install pillow\n')
    htmls=[f for f in sorted(glob.glob('assets/*/*.html')) if not so or os.path.basename(os.path.dirname(f)) in so]
    if cat:
        ign=sorted({os.path.basename(os.path.dirname(f)) for f in htmls if os.path.basename(os.path.dirname(f)) not in cat and not os.path.basename(os.path.dirname(f)).startswith('_')})
        htmls=[f for f in htmls if os.path.basename(os.path.dirname(f)) in cat]
        if ign: print('Pastas ignoradas (não têm linha no catalogo.xlsx):',', '.join(ign),'\n  → para arrumar: python atualizar_assets.py --limpar\n')
    print(f'A verificar {len(htmls)} fic(s)…\n')
    for f in htmls:
        i=os.path.basename(os.path.dirname(f)); out=f'assets/{i}/epub/{i}.epub'
        info=dict(cat[i][1]) if i in cat else {}; info['id']=i
        cp0=achar_capa(i,info.get('capa')); cp=cp0 if cp0 and (not cp0.lower().endswith('.webp') or _tem_pil()) else None
        if i not in semcapa and not cp: semcapa[i]='a capa '+os.path.basename(cp0)+' não pôde ser lida (para webp: pip install pillow)' if cp0 else 'nenhuma capa encontrada (coluna capa do catálogo ou pasta assets/%s/capa/)'%i
        sig=assinatura_capa(cp); sigf=f'assets/{i}/epub/.capa'
        if os.path.exists(out) and not todas and os.path.getmtime(out)>=os.path.getmtime(f) and ler_assinatura(sigf)==sig:
            iguais.append(i); print(f'  = {i}: EPUB já atualizado (ignorado)')
            if i in cat and not cat[i][0][ix['capitulos']].value:   # catálogo ainda sem o número de capítulos: conta no HTML
                try: cat[i][0][ix['capitulos']].value=contar_caps(f)
                except Exception: pass
            continue
        try:
            n=construir(f,out,info); novos.append(i); print(f'  ✓ {i}: EPUB gerado ({n} capítulo(s), {os.path.getsize(out)//1024} KB{", com capa" if cp else ", SEM CAPA"})')
            open(sigf,'w',encoding='utf-8').write(sig)
            if cp and AVISO_VERT.get(cp): print(f'     ⚠ {AVISO_VERT[cp]}'); avisos_vert[i]=AVISO_VERT[cp]
            if i in cat:
                r=cat[i][0]; r[ix['epub']].value=out; r[ix['capitulos']].value=n
                if not r[ix['oneshot']].value: r[ix['oneshot']].value='sim' if n==1 else 'não'
        except Exception as e: falhas.append(i); print(f'  ✗ {i}: erro ({e})')
    if wb:
        for i,(r,_) in cat.items():
            if i not in [os.path.basename(os.path.dirname(f)) for f in htmls] and os.path.exists(f'assets/{i}/epub/{i}.epub'): r[ix['epub']].value=f'assets/{i}/epub/{i}.epub'
        validacoes(ws,[c.value for c in ws[1]]); wb.save('catalogo.xlsx')
    print(f'\nResumo: {len(novos)} gerado(s), {len(iguais)} já atualizado(s), {len(falhas)} com erro.')
    if avisos_vert:
        print(f'\nCapas que não ficaram bem na versão vertical ({len(avisos_vert)}):')
        for i,m in avisos_vert.items(): print(f'  - {i}: {m}')
    if semcapa:
        print(f'\nSem capa no EPUB ({len(semcapa)}):')
        for i,m in semcapa.items(): print(f'  - {i}: {m}')
