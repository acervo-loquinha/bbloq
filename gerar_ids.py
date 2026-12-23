"""Gera o id das fics que ainda não têm id no catalogo.xlsx e cria as pastas de assets de cada uma.

Uso (terminal do VS Code, na pasta do projeto, com o Excel FECHADO):
    pip install openpyxl            (só na primeira vez)
    python gerar_ids.py             gera os ids que faltam e cria as pastas
    python gerar_ids.py --simular   só mostra o que faria, sem gravar nada

Regras:
  - o id vem do título: sem acentos, minúsculas, palavras ligadas por "-" (ex.: "A maçã não cai longe" → a-maca-nao-cai-longe)
  - ids muito longos são cortados numa palavra inteira (máx. 50 caracteres)
  - se o id já existir, junta o nome da autora (a-aposta-lovhangovr) e, se ainda repetir, um número (-2, -3…)
  - só mexe em linhas que têm título e não têm id; nunca altera ids que já existem
  - cria assets/<id>/ com as pastas capa/, pdf/, capitulos/ e epub/ (também para os ids que já existiam e ainda não têm pasta)
Faz uma cópia de segurança em catalogo.bak.xlsx. Depois, para ligar capas, PDFs, EPUBs e HTMLs: python atualizar_assets.py
"""
import os,re,shutil,sys,unicodedata
try: from openpyxl import load_workbook
except ImportError: sys.exit('Falta o openpyxl: corre  pip install openpyxl')
os.chdir(os.path.dirname(os.path.abspath(__file__)))
SIMULAR='--simular' in sys.argv; XL='catalogo.xlsx'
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
def slug(t,maxlen=50):
    t=unicodedata.normalize('NFKD',str(t or '')).encode('ascii','ignore').decode().lower().replace("'",'')
    t=re.sub(r'-+','-',re.sub(r'[^a-z0-9]+','-',t)).strip('-')
    if len(t)>maxlen: t=t[:maxlen].rsplit('-',1)[0] if '-' in t[:maxlen] else t[:maxlen]
    return t
if not SIMULAR:
    try: shutil.copy(XL,'catalogo.bak.xlsx')
    except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
wb=load_workbook(XL); ws=wb['Fics']; h=[c.value for c in ws[1]]
for col in ('id','titulo'):
    if col not in h: sys.exit(f'A folha Fics não tem a coluna "{col}".')
ix={k:i for i,k in enumerate(h) if k}
linhas=[r for r in ws.iter_rows(min_row=2)]
usados={str(r[ix['id']].value).strip().lower() for r in linhas if r[ix['id']].value}
novos=[]
for r in linhas:
    titulo=str(r[ix['titulo']].value or '').strip()
    if r[ix['id']].value or not titulo: continue
    base=slug(titulo) or f'fic-{r[0].row}'; novo=base
    if novo in usados:
        aut=slug(r[ix['autora']].value if 'autora' in ix else '',20)
        novo=f'{base}-{aut}' if aut else base
    k=2; b2=novo
    while novo in usados: novo=f'{b2}-{k}'; k+=1
    usados.add(novo); novos.append((r[0].row,titulo,novo))
    if not SIMULAR: r[ix['id']].value=novo
    if 'mostrar' in ix and not SIMULAR and not r[ix['mostrar']].value: r[ix['mostrar']].value='sim'
print(f'{len(novos)} id(s) novo(s):\n')
for lin,t,i in novos: print(f'  linha {lin:>4}: {t[:55]:<55} → {i}')
ids=[str(r[ix['id']].value).strip() for r in linhas if r[ix['id']].value]
if not SIMULAR: ids=[str(r[ix['id']].value).strip() for r in ws.iter_rows(min_row=2) if r[ix['id']].value]
criadas=0
for i in ids:
    for s in ('capa','pdf','capitulos','epub'):
        d=f'assets/{i}/{s}'
        if not os.path.isdir(d):
            if not SIMULAR: os.makedirs(d)
            criadas+=1
estranhos=[i for i in ids if re.search(r'[^a-z0-9-]',i)]
print(f'\n{criadas} pasta(s) {"a criar" if SIMULAR else "criada(s)"} em assets/.')
if estranhos: print('Atenção: ids com acento/maiúscula/espaço (funcionam, mas é mais seguro sem):',', '.join(estranhos),'\n  → python atualizar_assets.py --normalizar-ids')
if SIMULAR: sys.exit('\n(simulação: nada foi gravado)')
validacoes(ws,h)
try: wb.save(XL)
except PermissionError: sys.exit('Fecha o catalogo.xlsx no Excel e tenta outra vez.')
print('\nPronto. Próximo passo: python atualizar_assets.py (liga capas, PDFs, EPUBs e HTMLs que já estejam nas pastas).')
