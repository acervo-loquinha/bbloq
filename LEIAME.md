# Biblioteca Loquinha

- `index.html`: o site. Lê o `catalogo.xlsx` ao abrir (usa o Live Server no VS Code ou o GitHub Pages).
- `catalogo.xlsx`: folha **Fics** (uma linha por fic), **Listas**, **Links por associar**, **Como usar**.
- `assets/<id>/`: ficheiros de cada fic. O nome da pasta é igual ao `id` do Excel.
  - `capa.jpg` (ou .png/.webp): a capa é detetada sozinha, sem preencher a coluna `capa`.
  - o HTML exportado do AO3 (texto para "Ler aqui"); o caminho vai na coluna `arquivo_html`.
  - `pdf/` (PDF, caminho na coluna `pdf`) e `capitulos/` (cap01.jpg, cap02.jpg…).
- Notas da autora (início e fim de cada capítulo) aparecem como post-it no leitor, lidas do próprio HTML do AO3.
- Fic nova: linha nova no Excel + pasta `assets/<id>/` com o HTML. Depois commit e push no GitHub.
- Fic nova: linha nova no Excel + pasta `assets/<id>/` com o HTML. Depois commit e push no GitHub.

## EPUB, leituras e blocos
- `python gerar_epubs.py`: gera `assets/<id>/epub/<id>.epub` a partir do HTML e preenche as colunas `epub` e `oneshot`.
- `python atualizar_leituras.py`: lê as leituras do AO3 e preenche `leituras_ao3` (usado no bloco "Mais lidas no AO3").
- Blocos no site: Oneshots, Concluídas, Mais lidas no AO3, Outras histórias (ordem em `ORDEM`, no início do script do `index.html`).
- Tropes ocultos: mude `MOSTRAR_TROPES` para `true` no `index.html` para voltar a mostrá-los.
