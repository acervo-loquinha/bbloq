# Votos nas fics ("Mais queridinhas")

## 1. Criar a tabela no Supabase
1. Abre o teu projeto no Supabase e vai a **SQL Editor → New query**.
2. Cola o conteúdo do ficheiro `votos-supabase.sql` e clica em **Run**. Deve aparecer "Success".

## 2. Copiar os dados do projeto
Em **Project Settings → API** (ou no botão **Connect**) copia:
- **Project URL** (algo como `https://abcdxyz.supabase.co`)
- a chave **anon** ou **publishable** (é pública, pode ficar no site). **Nunca** uses a chave `service_role` / `secret`.

## 3. Colar no site
No `index.html`, procura (Ctrl+F) `const SUPABASE=` e preenche:
```js
const SUPABASE={url:"https://abcdxyz.supabase.co",key:"a-tua-chave-publica"};
```
Grava, faz commit e sync, e abre o site com Ctrl+F5. Cada fic passa a ter um botão ♡ com o número de votos, também no leitor.

## Como funciona
- Cada pessoa vota uma vez por fic, e pode tirar o voto. O navegador guarda um código aleatório; não há login.
- O bloco **♥ Mais queridinhas** aparece no topo, com as fics mais votadas (`TOP_QUERIDINHAS`, no `index.html`, define quantas).
- Ninguém lê nem altera a tabela diretamente: só as 4 funções do `votos-supabase.sql`.
- Proteções: no máximo 300 votos por navegador e 60 votos novos por IP em 24 horas. Quem limpar o navegador consegue votar de novo (sem login não dá para evitar isso por completo).

## Manutenção (SQL Editor)
- Apagar todos os votos: `delete from public.votos;`
- Apagar os votos de uma fic: `delete from public.votos where fic_id = 'bones';`
- Ver o ranking: `select fic_id, count(*) from public.votos group by 1 order by 2 desc;`
- Para desligar os votos no site, deixa `url` e `key` vazios.
- Projetos gratuitos do Supabase podem ficar **pausados** depois de um tempo sem uso; quando isso acontece os corações deixam de carregar até clicares em **Restore** no painel do Supabase.
