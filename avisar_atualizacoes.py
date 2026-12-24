"""Envia por e-mail (Gmail) os avisos de capítulo novo e os pedidos de confirmação.

Uso (terminal do VS Code, na pasta do projeto, com o Excel fechado):
    python avisar_atualizacoes.py --simular     mostra o que seria enviado, sem enviar nada
    python avisar_atualizacoes.py               envia as confirmações pendentes e os avisos de capítulo novo
    python avisar_atualizacoes.py --confirmar   envia só as confirmações (bom para correr com frequência)
    python avisar_atualizacoes.py --max 100     envia no máximo 100 e-mails nesta corrida (padrão: 400)

Como funciona
  - Lê do catalogo.xlsx o nº de capítulos de cada fic (coluna "capitulos", preenchida pelo gerar_epubs.py).
  - Lê do Supabase quem acompanha cada fic (tabelas assinantes/assinaturas, ver supabase-avisos.sql).
  - Se a fic tem mais capítulos do que o último aviso enviado a essa pessoa, manda um e-mail e guarda o novo número.
  - Quem se cadastrou agora (sem número guardado) fica "em dia" sem receber e-mail: só avisa dos capítulos seguintes.
  - Cada pessoa só recebe depois de confirmar o e-mail (link no e-mail de confirmação).

Configuração: no ficheiro supabase.local.json (que NÃO vai para o GitHub), além de "url" e "service_key":
    "gmail_user": "teuemail@gmail.com",
    "gmail_app_password": "xxxx xxxx xxxx xxxx",      (senha de app do Google, não a senha normal; ver LEIAME-AVISOS.md)
    "site_url": "https://acervo-loquinha.github.io/",   (endereço do site, onde os links dos e-mails abrem)
    "remetente_nome": "Biblioteca Loquinha"             (opcional)
"""
import json, os, smtplib, ssl, sys, time, urllib.error, urllib.parse, urllib.request
from datetime import datetime, timezone
from email.message import EmailMessage
from email.utils import formataddr
from html import escape

PAUSA = 1.2      # segundos entre e-mails (o Gmail limita envios muito rápidos)
MAX_PADRAO = 400  # o Gmail comum aceita cerca de 500 e-mails por dia


def achar_config():
    """Procura o supabase.local.json: primeiro FORA da pasta do projeto (mais seguro, o GitDoc não alcança), depois dentro dela."""
    aqui=os.getcwd(); acima=os.path.dirname(aqui)
    for c in (os.path.join(acima,'supabase.local.json'),os.path.join(aqui,'supabase.local.json'),
              os.path.join(aqui,'supabase.local','supabase.local.json'),os.path.join(acima,'supabase.local','supabase.local.json')):
        if os.path.isfile(c): return c


def carregar_config():
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    f = achar_config()
    if not f:
        sys.exit('Não achei o supabase.local.json (procurei na pasta acima do projeto e na pasta do projeto). Ver LEIAME-AVISOS.md.')
    c = json.load(open(f, encoding='utf-8'))
    for k in ('url', 'service_key', 'gmail_user', 'gmail_app_password', 'site_url'):
        if not str(c.get(k, '')).strip():
            sys.exit(f'Falta "{k}" no supabase.local.json (ver LEIAME-AVISOS.md).')
    c['url'] = c['url'].rstrip('/'); c['site_url'] = c['site_url'].rstrip('/')
    c['gmail_app_password'] = c['gmail_app_password'].replace(' ', '')
    c.setdefault('remetente_nome', 'Biblioteca Loquinha')
    return c


CFG = None


def api(metodo, caminho, corpo=None):
    h = {'apikey': CFG['service_key'], 'Content-Type': 'application/json', 'Prefer': 'return=minimal'}
    if CFG['service_key'].startswith('eyJ'):
        h['Authorization'] = 'Bearer ' + CFG['service_key']
    req = urllib.request.Request(CFG['url'] + '/rest/v1/' + caminho, method=metodo, headers=h,
                                 data=json.dumps(corpo).encode() if corpo is not None else None)
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            t = r.read().decode()
            return json.loads(t) if t else None
    except urllib.error.HTTPError as e:
        sys.exit(f'Erro do Supabase ({e.code}): {e.read().decode()[:300]}')
    except urllib.error.URLError as e:
        sys.exit(f'Não consegui falar com o Supabase: {e.reason}')


def catalogo():
    """{id: (titulo, capitulos)} do catalogo.xlsx."""
    try:
        from openpyxl import load_workbook
    except ImportError:
        sys.exit('Falta o openpyxl: corre  pip install openpyxl')
    ws = load_workbook('catalogo.xlsx', read_only=True, data_only=True)['Fics']
    linhas = ws.iter_rows(values_only=True)
    cab = [str(c).strip() if c else '' for c in next(linhas)]
    for k in ('id', 'titulo', 'capitulos'):
        if k not in cab:
            sys.exit(f'Não encontrei a coluna "{k}" na folha Fics (corre antes o gerar_epubs.py).')
    ii, it, ic = cab.index('id'), cab.index('titulo'), cab.index('capitulos')
    out = {}
    for r in linhas:
        if r[ii]:
            try: n = int(r[ic])
            except (TypeError, ValueError): n = 0
            out[str(r[ii]).strip()] = (str(r[it] or r[ii]).strip(), n)
    return out


class Correio:
    """Liga ao Gmail só quando há algo para enviar."""
    def __init__(self): self.smtp = None; self.enviados = 0
    def _abrir(self):
        try:
            self.smtp = smtplib.SMTP_SSL('smtp.gmail.com', 465, context=ssl.create_default_context(), timeout=30)
            self.smtp.login(CFG['gmail_user'], CFG['gmail_app_password'])
        except smtplib.SMTPAuthenticationError:
            sys.exit('O Gmail recusou o login. Confira "gmail_user" e use uma SENHA DE APP (não a senha normal): ver LEIAME-AVISOS.md.')
        except Exception as e:
            sys.exit(f'Não consegui ligar ao Gmail: {e}')
    def enviar(self, para, assunto, texto, html, cancelar_url):
        if self.smtp is None: self._abrir()
        m = EmailMessage()
        m['From'] = formataddr((CFG['remetente_nome'], CFG['gmail_user'])); m['To'] = para; m['Subject'] = assunto
        m['List-Unsubscribe'] = f'<{cancelar_url}>'
        m.set_content(texto); m.add_alternative(html, subtype='html')
        self.smtp.send_message(m); self.enviados += 1; time.sleep(PAUSA)
    def fechar(self):
        if self.smtp:
            try: self.smtp.quit()
            except Exception: pass


def moldura(titulo, corpo_html, botao_url, botao_txt, rodape_html):
    return f'''<div style="font-family:Arial,Helvetica,sans-serif;max-width:520px;margin:auto;padding:20px;color:#2a0f24">
<h2 style="margin:0 0 12px;font-size:20px">{escape(titulo)}</h2>{corpo_html}
<p style="margin:22px 0"><a href="{escape(botao_url)}" style="background:#d52d00;color:#fff;text-decoration:none;padding:11px 18px;border-radius:10px;font-weight:bold;display:inline-block">{escape(botao_txt)}</a></p>
<hr style="border:0;border-top:1px solid #e5d3dc;margin:24px 0 12px"><p style="font-size:12px;color:#6b5560;line-height:1.5">{rodape_html}</p></div>'''


def email_confirmacao(token):
    link = f"{CFG['site_url']}/#confirmar-{token}"; cancelar = f"{CFG['site_url']}/#cancelar-{token}"
    texto = ('Você pediu para receber avisos de capítulo novo na Biblioteca Loquinha.\n\n'
             f'Para confirmar o seu e-mail, abra este link:\n{link}\n\n'
             f'Não foi você? É só ignorar este e-mail, ou cancelar aqui:\n{cancelar}\n')
    html = moldura('Confirme o seu e-mail', '<p>Você pediu para receber avisos de capítulo novo na Biblioteca Loquinha. Toque no botão para confirmar:</p>',
                   link, 'Confirmar e-mail',
                   f'Não foi você? Ignore este e-mail ou <a href="{escape(cancelar)}">cancele aqui</a>. Sem a confirmação, nenhum aviso é enviado.')
    return 'Confirme o seu e-mail — Biblioteca Loquinha', texto, html, cancelar


def email_capitulo(fid, titulo, antes, agora, token):
    n = agora - antes
    ler = f"{CFG['site_url']}/#ler-{urllib.parse.quote(fid, safe='')}"
    so_esta = f"{CFG['site_url']}/#cancelar-{token}~{urllib.parse.quote(fid, safe='')}"; todos = f"{CFG['site_url']}/#cancelar-{token}"
    frase = f'agora tem {agora} capítulos' + (' (1 novo)' if n == 1 else f' ({n} novos)')
    assunto = f'🔔 {titulo}: ' + ('capítulo novo' if n == 1 else f'{n} capítulos novos')
    texto = (f'"{titulo}" {frase}.\n\nLer: {ler}\n\n'
             f'Parar de receber avisos desta fic: {so_esta}\nCancelar todos os avisos: {todos}\n')
    html = moldura(titulo, f'<p>Saiu capítulo novo! Esta fic {escape(frase)}.</p>', ler, 'Ler agora',
                   f'Você recebe este e-mail porque pediu para acompanhar esta fic na Biblioteca Loquinha.<br>'
                   f'<a href="{escape(so_esta)}">Parar de receber avisos desta fic</a> · <a href="{escape(todos)}">Cancelar todos os avisos</a>')
    return assunto, texto, html, so_esta


def agora_iso(): return datetime.now(timezone.utc).isoformat()


def main():
    global CFG
    args = sys.argv[1:]
    simular = '--simular' in args; so_confirmar = '--confirmar' in args
    limite = MAX_PADRAO
    if '--max' in args:
        try: limite = int(args[args.index('--max') + 1])
        except (IndexError, ValueError): sys.exit('--max precisa de um número, por exemplo --max 100')
    CFG = carregar_config(); correio = Correio(); falhas = []

    # 1) confirmações pendentes
    pend = api('GET', 'assinantes?confirmado=eq.false&confirmacao_enviada=is.null&select=id,email,token') or []
    print(f'Confirmações pendentes: {len(pend)}')
    for p in pend:
        if correio.enviados >= limite: print('  (limite de envios atingido)'); break
        if simular: print(f'  [simulação] confirmação → {p["email"]}'); continue
        try:
            correio.enviar(p['email'], *email_confirmacao(p['token']))
            api('PATCH', f'assinantes?id=eq.{p["id"]}', {'confirmacao_enviada': agora_iso()})
            print(f'  ✓ confirmação → {p["email"]}')
        except Exception as e:
            falhas.append((p['email'], str(e)[:80])); print(f'  ✗ {p["email"]}: {str(e)[:80]}')

    # 2) capítulos novos
    ate = 0
    if not so_confirmar:
        cat = catalogo()
        rows = api('GET', 'assinaturas?select=assinante_id,fic_id,ultimo_cap,assinantes!inner(email,token,confirmado)&assinantes.confirmado=eq.true') or []
        fila = []
        for r in rows:
            f = cat.get(r['fic_id'])
            if not f or f[1] <= 0: continue
            titulo, caps = f; prev = r['ultimo_cap']; ass = r['assinantes']
            marca = f'assinaturas?assinante_id=eq.{r["assinante_id"]}&fic_id=eq.{urllib.parse.quote(r["fic_id"], safe="")}'
            if prev is None or caps < prev:      # primeira vez (ou capítulos removidos): fica em dia, sem e-mail
                if not simular: api('PATCH', marca, {'ultimo_cap': caps})
                continue
            if caps > prev: fila.append((r['fic_id'], titulo, prev, caps, ass['email'], ass['token'], marca))
        print(f'Avisos de capítulo novo a enviar: {len(fila)}')
        for fid, titulo, prev, caps, email, token, marca in fila:
            if correio.enviados >= limite: print('  (limite de envios atingido: o resto sai na próxima corrida)'); break
            if simular: print(f'  [simulação] {titulo}: {prev} → {caps} capítulos → {email}'); continue
            try:
                correio.enviar(email, *email_capitulo(fid, titulo, prev, caps, token))
                api('PATCH', marca, {'ultimo_cap': caps}); ate += 1
                print(f'  ✓ {titulo} ({prev} → {caps}) → {email}')
            except Exception as e:
                falhas.append((email, str(e)[:80])); print(f'  ✗ {email}: {str(e)[:80]}')
    correio.fechar()
    print(f'\nResumo: {correio.enviados} e-mail(s) enviado(s), {len(falhas)} falha(s).' + (' (simulação: nada foi enviado)' if simular else ''))
    for e, m in falhas: print('  ! ', e, '-', m)


if __name__ == '__main__':
    main()
