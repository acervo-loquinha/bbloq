# Votos "Mais queridinhas" (Supabase, sem login)

## Ligar (10 minutos, uma vez)
1. No Supabase, abre o teu projeto (ou cria um novo, plano gratuito).
2. **SQL Editor → New query**: cola o conteúdo de `supabase-votos.sql` e clica em **Run**. Deve aparecer "Success".
3. **Project Settings → API**: copia o **Project URL** e a chave **anon public**.
4. No `index.html`, no início do `<script>`, preenche:
   ```js
   const SUPABASE={url:"https://xxxxxxxx.supabase.co",key:"eyJhbGciOi..."};
   ```
   (a chave `anon` é pública por desenho: só consegue chamar as 3 funções do SQL, a tabela está fechada)
5. Faz commit e push. O site passa a mostrar o ♡ nos cartões e no leitor, e o bloco **♥ Mais queridinhas** no topo.

Enquanto `url` e `key` estiverem vazios, o site funciona normalmente, sem corações.

## Como funciona
- Sem login: cada visitante recebe um código aleatório guardado no navegador (`localStorage`). Clicar no ♡ vota; clicar outra vez tira o voto.
- `TOP_QUERIDINHAS` (no início do script) define quantas fics aparecem no bloco do topo. Só entram fics com pelo menos 1 voto.
- Os votos usam o `id` da fic no catálogo. Se mudares um id, os votos dessa fic ficam com o id antigo.

## Limites (honestos)
- Sem login, não dá para impedir por completo votos a mais: quem limpar os dados do navegador ou usar outro aparelho consegue votar de novo. Há um limite de 60 votos novos por hora por ligação (IP), e o IP guardado é só uma sequência misturada (md5), não o número real.
- Para ver ou apagar votos: Supabase → Table Editor → `votos`.
