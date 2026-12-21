# Relatório Gerencial Belcred

Página web que gera a planilha `META_GERENTES_X_BELCRED` a partir das duas bases brutas do dia:

1. `propostas_geral_….xlsx` (base de propostas)
2. `Mapeamento vendedores.xlsx` (CNPJ → Vendedor, Gerente, Atendente)

Tudo é processado no navegador; nenhuma base é enviada para servidor algum.

## Como usar
Abra a página (GitHub Pages), arraste as duas bases, confira o resumo e clique em **Baixar planilha**.
As metas do mês ficam em "Metas do mês" e são guardadas no navegador.

## Estrutura
- `index.html`: página pronta (gerada por `build.sh`)
- `src/core.js`: regras do relatório e escrita do Excel (ExcelJS)
- `src/page_app.js`, `src/page_head.html`: interface
- `build.sh`: monta o `index.html` (`sh build.sh cdn`)
