# Caixa de entrada de novas fics (Supabase)

Quando alguém clica em **+ Enviar fic**, a fic vai para uma tabela do teu Supabase, como **pendente**. Nada entra no site até tu aprovares.

## Ligar (uma vez)
1. **SQL:** Supabase > **SQL Editor > New query**, cola o `supabase-envios.sql` e clica em **Run** (deve aparecer "Success").
   Se já tinhas corrido o `supabase-votos.sql`, não há problema: são tabelas diferentes.
2. **Site:** Supabase > **Project Settings > API**: copia o **Project URL** e a chave **anon public**.
   No `index.html`, no início do script, preenche `const SUPABASE={url:"https://xxxx.supabase.co",key:"eyJ..."};`. Faz commit e push.
   (A chave anon é pública por desenho: com ela só se consegue chamar `enviar_fic`; a tabela está fechada.)
3. **Tua chave secreta:** na mesma página, copia a chave **service_role** e cria na pasta do projeto o ficheiro `supabase.local.json`:
   ```json
   {"url": "https://xxxx.supabase.co", "service_key": "eyJ..."}
   ```
   **Esta chave dá acesso total ao teu banco. Nunca a cole no `index.html` nem a envies para o GitHub.**
   Para o Git ignorar o ficheiro, corre uma vez no terminal: `echo supabase.local.json >> .gitignore`
4. `pip install openpyxl`

## Ver o que chegou
- **No Supabase:** **Table Editor > `caixa_de_entrada`** (pendentes primeiro) ou a tabela `envios` (tem também a capa e o espaço `nota`).
- **No terminal do VS Code:**
  ```
  python importar_envios.py --listar     só mostra os pendentes
  python importar_envios.py              mostra um a um: [a]provar  [r]ejeitar  [p]ular  [s]air
  ```
  Ao **aprovar**, o script acrescenta a linha ao `catalogo.xlsx` (com cópia em `catalogo.bak.xlsx`), guarda a capa em `assets/<id>/capa.jpg` se a pessoa enviou uma, e marca o envio como "importado". Avisa se o link já existe no catálogo.
  Fecha o Excel antes. Depois: `python atualizar_assets.py` (se for o caso), commit e push.
- O Supabase **não te avisa por e-mail** quando chega uma fic: vê a caixa de vez em quando.

## Regras e limites
- O servidor valida tudo (campos, links https, Wattpad/AO3 só desses sites) e limita a **5 envios por hora e 20 por dia por ligação (IP)**. O IP só é guardado misturado (md5).
- A linha aprovada fica com a coluna `revisar` a pedir conferência (autora, casal, capa).
- Sem o `url`/`key` preenchidos no site, o formulário continua a funcionar como antes: gera a linha para colares no Excel.
