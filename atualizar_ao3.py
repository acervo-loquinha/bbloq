"""Puxa do AO3 os HITS (leituras) e as Additional Tags (tropes) de cada fic do catalogo.xlsx.

Uso (terminal do VS Code, na pasta do projeto):
    pip install requests beautifulsoup4 openpyxl      (so na primeira vez)
    python atualizar_ao3.py                 preenche leituras_ao3 (sempre) e tropes (so onde estiver vazio)
    python atualizar_ao3.py --tropes-todas  tambem substitui tropes ja preenchidos
    python atualizar_ao3.py brat bones      so as fics indicadas pelo id

Le o link da coluna "ao3", abre a pagina da obra, e grava:
  - leituras_ao3 = Hits
  - tropes       = Additional Tags (separadas por virgula)
Fecha o Excel antes de correr. Faz copia de seguranca em catalogo.bak.xlsx.
Obras restritas (so para quem tem login) e links sem /works/ sao ignorados e listados no fim.
"""
import re, sys, time, shutil, os
try:
    import requests
    from bs4 import BeautifulSoup
    import openpyxl
except ImportError:
    sys.exit('Falta uma biblioteca: corre  pip install requests beautifulsoup4 openpyxl')

RAIZ = os.path.dirname(os.path.abspath(__file__)); os.chdir(RAIZ)
ARQ = 'catalogo.xlsx'
PAUSA = 6  # segundos entre pedidos: o AO3 limita pedidos rapidos
UA = {'User-Agent': 'Mozilla/5.0 (acervo-loquinha; uso pessoal) atualizar_ao3.py'}


def id_obra(url):
    m = re.search(r'archiveofourown\.org/works/(\d+)', str(url or ''))
    return m.group(1) if m else None


def ler_pagina(html):
    """Devolve (hits, tags) de uma pagina de obra do AO3, ou None se nao for uma obra acessivel."""
    d = BeautifulSoup(html, 'html.parser')
    h = d.select_one('dl.work.meta.group dd.stats dl.stats dd.hits') or d.select_one('dd.hits')
    if not h:
        return None
    hits = int(re.sub(r'\D', '', h.get_text()) or 0)
    tags = [a.get_text(strip=True) for a in d.select('dd.freeform.tags a.tag')]
    return hits, tags


def buscar(sessao, wid):
    url = f'https://archiveofourown.org/works/{wid}?view_adult=true&view_full_work=false'
    for tentativa in range(4):
        r = sessao.get(url, headers=UA, timeout=30)
        if r.status_code == 429:  # pediu para esperar
            espera = int(r.headers.get('Retry-After', 60)); print(f'   AO3 pediu pausa de {espera}s...'); time.sleep(espera); continue
        if r.status_code == 200:
            return ler_pagina(r.text)
        return None
    return None


def main():
    args = sys.argv[1:]
    todas = '--tropes-todas' in args
    ids = [a for a in args if not a.startswith('--')]
    wb = openpyxl.load_workbook(ARQ)
    ws = wb['Fics']
    cab = {str(c.value).strip(): c.column for c in ws[1] if c.value}
    for k in ('id', 'ao3', 'tropes', 'leituras_ao3'):
        if k not in cab:
            sys.exit(f'Nao encontrei a coluna "{k}" na folha Fics.')
    shutil.copy(ARQ, 'catalogo.bak.xlsx')
    ses = requests.Session()
    ok = pulados = 0; falhas = []
    for r in range(2, ws.max_row + 1):
        fid = ws.cell(r, cab['id']).value
        if not fid or (ids and fid not in ids):
            continue
        wid = id_obra(ws.cell(r, cab['ao3']).value)
        if not wid:
            if ws.cell(r, cab['ao3']).value: falhas.append((fid, 'link do ao3 sem /works/<numero>'))
            pulados += 1; continue
        try:
            res = buscar(ses, wid)
        except requests.RequestException as e:
            falhas.append((fid, 'erro de rede: ' + str(e)[:60])); time.sleep(PAUSA); continue
        if not res:
            falhas.append((fid, 'obra restrita ou pagina nao abriu')); time.sleep(PAUSA); continue
        hits, tags = res
        ws.cell(r, cab['leituras_ao3']).value = hits
        tc = ws.cell(r, cab['tropes'])
        escreveu = ''
        if tags and (todas or not str(tc.value or '').strip()):
            tc.value = ', '.join(tags); escreveu = f', {len(tags)} tags'
        print(f'✓ {fid}: {hits} hits{escreveu}')
        ok += 1
        try: wb.save(ARQ)  # grava aos poucos: se o Excel estiver aberto, avisa logo
        except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e corre de novo.')
        time.sleep(PAUSA)
    wb.save(ARQ)
    print(f'\nResumo: {ok} atualizada(s), {pulados} sem link do AO3, {len(falhas)} com problema.')
    for f, m in falhas: print('  ! ', f, '-', m)


if __name__ == '__main__':
    main()
