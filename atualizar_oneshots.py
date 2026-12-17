"""Marca oneshot = sim/não no catalogo.xlsx conforme os capítulos no AO3 e Wattpad.
Instalar (uma vez): python -m pip install openpyxl
Rodar na pasta do catálogo, com o Excel fechado: python atualizar_oneshots.py
"""
import json, re, shutil, time, urllib.request
import openpyxl

ARQUIVO = "catalogo.xlsx"

def baixar(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read().decode("utf-8", "replace")

def caps_ao3(link):
    obra = re.search(r"/works/(\d+)", link).group(1)
    html = baixar(f"https://archiveofourown.org/works/{obra}?view_adult=true")
    return int(re.search(r'<dd class="chapters">\s*(\d+)', html).group(1))

def caps_wattpad(link):
    historia = re.search(r"/story/(\d+)", link).group(1)
    dados = baixar(f"https://www.wattpad.com/api/v3/stories/{historia}?fields=numParts")
    return int(json.loads(dados)["numParts"])

shutil.copy(ARQUIVO, "catalogo_backup.xlsx")
wb = openpyxl.load_workbook(ARQUIVO)
ws = wb["Fics"]
col = {c.value: c.column for c in ws[1]}
falhas = []

for linha in range(2, ws.max_row + 1):
    valor = lambda nome: str(ws.cell(linha, col[nome]).value or "").strip()
    titulo = valor("titulo")
    links = [(f, valor(n)) for n, f in (("ao3", caps_ao3), ("wattpad", caps_wattpad)) if valor(n)]
    if not titulo or not links:
        continue
    contagens, erro = [], False
    for funcao, link in links:
        try:
            contagens.append(funcao(link))
        except Exception as e:
            erro = True
            falhas.append(f"{titulo}: {link} ({e})")
        time.sleep(6)  # pausa para o AO3 não bloquear
    if contagens and max(contagens) > 1:
        novo = "não"
    elif contagens and not erro:
        novo = "sim"
    else:
        continue  # sem certeza: não mexe
    ws.cell(linha, col["oneshot"]).value = novo
    print(f"{titulo}: {max(contagens)} cap. -> oneshot = {novo}")

wb.save(ARQUIVO)
print("\nNão consegui verificar (conferir à mão):", *falhas, sep="\n")
