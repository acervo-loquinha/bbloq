"""Mostra os links do catalogo.xlsx com um nome curto, em vez do endereço comprido:
    coluna wattpad → "Link Wattpad"     coluna ao3 → "Link AO3"     coluna site → "Site próprio"
O endereço continua guardado na célula (é o que o site lê e se vê na barra de fórmulas); só a aparência muda,
e o clique na célula abre o link.

Uso (terminal do VS Code, na pasta do projeto, com o Excel FECHADO):
    pip install openpyxl          (só na primeira vez)
    python formatar_links.py              aplica os nomes e as hiperligações
    python formatar_links.py --reverter   volta a mostrar os endereços completos
    python formatar_links.py --sem-cliques  mostra os nomes mas sem hiperligação (o nome aparece em qualquer programa; no Excel
                                          as células com hiperligação mostram o nome, no LibreOffice mostram o endereço)
Os outros scripts (atualizar_assets.py, gerar_epubs.py, atualizar_leituras.py, gerar_ids.py) já mantêm este formato ao gravar.
"""
import os,shutil,sys
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
os.chdir(os.path.dirname(os.path.abspath(__file__)))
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
if __name__=='__main__':
    rev='--reverter' in sys.argv
    try: shutil.copy('catalogo.xlsx','catalogo.bak.xlsx')
    except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
    wb=load_workbook('catalogo.xlsx'); ws=wb['Fics']; h=[c.value for c in ws[1]]
    formatar_links(ws,h,rev,'--sem-cliques' not in sys.argv)
    for nome in ('site','wattpad','ao3'):
        if nome not in h: continue
        for r in range(2,ws.max_row+1):
            v=ws.cell(r,h.index(nome)+1).value
            if isinstance(v,str) and v.strip() and not v.strip().startswith(('http://','https://','assets/')): print(f'  ! linha {r}, coluna {nome}: não parece um link → {v[:70]}')
    try: wb.save('catalogo.xlsx')
    except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
    print('Feito: os links aparecem agora como "Link Wattpad", "Link AO3" e "Site próprio".' if not rev else 'Feito: os links voltam a mostrar o endereço completo.')
