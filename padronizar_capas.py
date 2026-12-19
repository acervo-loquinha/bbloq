"""Deixa todas as capas com o mesmo formato horizontal (3:2) e um tamanho leve: 900 x 600 px.

Uso (terminal do VS Code, na pasta do projeto):
    pip install pillow openpyxl                 (so na primeira vez)
    python padronizar_capas.py                  corta no centro e redimensiona todas as capas
    python padronizar_capas.py --listar         so mostra o que faria, sem alterar nada
    python padronizar_capas.py --foco topo      corta mantendo o TOPO da imagem (bom se o titulo esta em cima)
    python padronizar_capas.py --foco base      corta mantendo a BASE
    python padronizar_capas.py brat bones       so as fics indicadas pelo id

De onde le as capas: da coluna "capa" do catalogo.xlsx (caminhos locais, ex.: assets/brat/capa/capa.jpg).
O ficheiro mantem o mesmo nome e o mesmo formato (jpg/png/webp), por isso o catalogo nao precisa mudar.
Copia de seguranca: o original de cada capa vai para a pasta capas_originais/ (que fica fora do GitHub).
Capas que ja estao em 900 x 600 sao ignoradas. Capas menores que isso nao sao ampliadas (ficam borradas): so sao cortadas em 3:2. As com menos de 600 px de largura aparecem nos avisos.
"""
import os, sys, shutil

try:
    from PIL import Image, ImageOps
    from openpyxl import load_workbook
except ImportError:
    sys.exit('Falta uma biblioteca: corre  pip install pillow openpyxl')

os.chdir(os.path.dirname(os.path.abspath(__file__)))
LARG, ALT = 900, 600            # 3:2 (se mudares, muda tambem --capa-ratio no index.html)
MIN_BOA = 600                   # abaixo desta largura a capa fica pouco nitida no cartao (aviso)
EXT = ('.jpg', '.jpeg', '.png', '.webp')
args = sys.argv[1:]
LISTAR = '--listar' in args
foco = 'centro'
if '--foco' in args:
    i = args.index('--foco')
    foco = args[i + 1] if i + 1 < len(args) else 'centro'
    if foco not in ('centro', 'topo', 'base'):
        sys.exit('--foco aceita: centro, topo ou base')
    args = args[:i] + args[i + 2:]
ids = [a for a in args if not a.startswith('--')]


def caminhos():
    """(id, caminho) das capas locais do catalogo."""
    ws = load_workbook('catalogo.xlsx', read_only=True)['Fics']
    linhas = ws.iter_rows(values_only=True)
    cab = [str(c).strip() if c else '' for c in next(linhas)]
    if 'capa' not in cab or 'id' not in cab:
        sys.exit('Nao encontrei as colunas "id" e "capa" na folha Fics.')
    ic, ii = cab.index('capa'), cab.index('id')
    out, vistos = [], set()
    for r in linhas:
        fid, capa = r[ii], r[ic]
        if not fid or not capa:
            continue
        capa = str(capa).strip()
        if capa.startswith(('http://', 'https://', 'data:')):
            continue
        capa = capa.replace('/', os.sep)
        if ids and str(fid) not in ids:
            continue
        if capa not in vistos:
            vistos.add(capa)
            out.append((str(fid), capa))
    return out


def cortar(im):
    """Recorte 3:2 do maior tamanho possivel, ancorado em foco."""
    w, h = im.size
    alvo = LARG / ALT
    if w / h > alvo:                      # mais larga que 3:2: corta dos lados
        nw = round(h * alvo); x = (w - nw) // 2
        return im.crop((x, 0, x + nw, h))
    nh = round(w / alvo)                  # mais alta que 3:2: corta em cima/baixo
    y = {'centro': (h - nh) // 2, 'topo': 0, 'base': h - nh}[foco]
    return im.crop((0, y, w, y + nh))


def gravar(im, caminho):
    ext = os.path.splitext(caminho)[1].lower()
    if ext in ('.jpg', '.jpeg'):
        im.convert('RGB').save(caminho, 'JPEG', quality=85, optimize=True, progressive=True)
    elif ext == '.png':
        im.save(caminho, 'PNG', optimize=True)
    else:
        im.save(caminho, 'WEBP', quality=85)


feitas = ignoradas = 0
avisos, faltam = [], []
for fid, caminho in caminhos():
    if not os.path.isfile(caminho):
        faltam.append((fid, caminho)); continue
    if os.path.splitext(caminho)[1].lower() not in EXT:
        avisos.append((fid, 'formato nao suportado (' + os.path.splitext(caminho)[1] + ')')); continue
    try:
        with Image.open(caminho) as src:
            im = ImageOps.exif_transpose(src); im.load()
    except Exception as e:
        avisos.append((fid, 'nao consegui abrir: ' + str(e)[:60])); continue
    rec = cortar(im)
    if rec.width < MIN_BOA:
        avisos.append((fid, f'capa pequena ({rec.width}px de largura): procura uma imagem maior para ficar nitida'))
    if im.size == (LARG, ALT) or (im.size == rec.size and im.width <= LARG):   # ja esta em 3:2 e nao e maior que o alvo
        ignoradas += 1; continue
    pequena = rec.width < LARG
    novo = rec if pequena else rec.resize((LARG, ALT), Image.LANCZOS)
    print(f'{"[simulacao] " if LISTAR else "✓ "}{fid}: {im.width}x{im.height} → {novo.width}x{novo.height}' + ('  (menor que o alvo: nao ampliei)' if pequena else ''))
    if not LISTAR:
        destino = os.path.join('capas_originais', caminho)
        os.makedirs(os.path.dirname(destino), exist_ok=True)
        if not os.path.exists(destino):
            shutil.copy2(caminho, destino)
        gravar(novo, caminho)
    feitas += 1

if not LISTAR and feitas:   # garante que os originais nao vao para o GitHub
    gi = open('.gitignore', encoding='utf-8').read() if os.path.exists('.gitignore') else ''
    if 'capas_originais' not in gi:
        with open('.gitignore', 'a', encoding='utf-8') as f:
            f.write(('' if gi.endswith('\n') or not gi else '\n') + 'capas_originais/\n')
        print('(acrescentei capas_originais/ ao .gitignore)')

print(f'\nResumo: {feitas} {"a processar" if LISTAR else "padronizada(s)"}, {ignoradas} ja no tamanho certo, {len(faltam)} ficheiro(s) em falta, {len(avisos)} aviso(s).')
for fid, c in faltam:
    print('  ! sem ficheiro:', fid, '-', c)
for fid, m in avisos:
    print('  ! ', fid, '-', m)
