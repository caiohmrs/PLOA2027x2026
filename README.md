# PLOA 2027 x 2026 — ações por função (DF)

Painel Streamlit que compara a **proposta orçamentária de 2027 (PLOA)** com **2026**, por
**função** e **ação**, mostrando a **diferença em R$ e em %**.

## Regra de valor

- Métrica: `Valor SUM` (o campo comparável entre os anos).
- **Botão na barra lateral — "Completar 2026 com a Dotação Autorizada"** (ligado por padrão):
  - **Ligado:** onde o valor de 2026 está vazio ou zero, entra a `Dotação Autorizada SUM`.
  - **Desligado:** apenas o `Valor SUM`, sem complemento (linhas de 2026 sem valor ficam em zero).
- 2027 não tem dotação autorizada, empenhado nem liquidado (é proposta) — essas colunas são ignoradas.

## Origem do dado de 2027 — base v2

O detalhe de **2027 vem do Anexo V oficial em PDF** (`ploa27of.pdf`), extraído por coordenada de célula:

| | valor |
|---|---|
| Soma dos 544 programas (PDF) | R$ 48.020.974.726,00 |
| Soma dos programas na base | R$ 48.020.974.726,00 |
| Valores impressos × valores lidos | 6.178 × 6.178 (R$ 0,00 de diferença) |

- **11 UOs** em que o PDF imprime o total do programa mas não o detalhe — 17101, 22101, 44202, 10101,
  09105, 09112, 09113, 09118, 09123, 09137, 09139 — continuam com a base anterior, única fonte para elas.
- `PLOA2027_Base_Dados_v2.csv` é a base usada pelo painel (2026 intacto + 2027 oficial).

## O que o painel mostra

- **Filtros (barra lateral):** função (seleção múltipla), busca no texto da ação, ordenação da tabela
  e quantidade de ações no gráfico.
- **Cartões:** total 2026, total 2027, diferença (R$ e %) e nº de ações no recorte.
- **Tabela:** Ação · 2026 · 2027 · Diferença R$ · Dif. % · Situação (`novo` quando 2026 = 0 e 2027 > 0).
- **Gráfico:** as N maiores diferenças (em módulo), verde para alta e vermelho para queda.
- **Exportar relatório (na barra lateral):** sai com os filtros aplicados, em três formatos
  - **Excel (.xlsx):** aba `Resumo` (filtros, totais e variação), aba `Ações` (tabela completa, valores numéricos
    com autofiltro), aba `Por função` (agregação + gráfico de barras);
  - **PDF:** cabeçalho, filtros aplicados, cartões de total, as 25 maiores diferenças e a página por função;
  - **CSV:** o recorte da tabela (`;`, decimal com vírgula, UTF-8 com BOM).

## Rodar localmente

```bash
pip install -r requirements.txt
streamlit run painel_ploa.py
```

Abre em `http://localhost:8501`.

## Arquivos

| arquivo | o que é |
|---|---|
| `painel_ploa.py` | o painel Streamlit (lê a base v2) |
| `relatorio.py` | gera os relatórios de exportação (Excel com 3 abas + gráfico, e PDF) |
| `PLOA2027_Base_Dados_v2.csv` | base de 2027 do PDF + 2026 — usada pelo painel |
| `PLOA2027_Base_Dados.csv` | base original da planilha (referência/comparação) |
| `extrair_base_dados.py` | gera o CSV original a partir de `PLOA.2027x2026.xlsx`, sem transformação |
| `extrair_pdf_csv.py` | converte o PDF em CSV linha a linha (`PLOA2027_PDF_linhas.csv`, com NAT e fonte) |
| `verificar_parse.py` | reconcilia valor por valor, página por página (prova de que nada se perde) |
| `comparar_pdf.py` | compara PDF × CSV e gera `PLOA2027_comparacao_PDF.xlsx` |
| `relatorio_diferencas.py` | lista todas as diferenças por categoria → `PLOA2027_diferencas.xlsx` |
| `gerar_base_v2.py` | monta `PLOA2027_Base_Dados_v2.csv` e `PLOA2027_mudancas.xlsx` |
| `PLOA2027_mudancas.xlsx` | programa · ação · valor antigo · valor novo · diferença · status |
| `ploa27of.pdf` | Anexo V oficial (fonte de 2027) |
| `PLOA.2027x2026.xlsx` | planilha de origem (aba `Base Dados`) |
| `loa27.ipynb` | notebook de análise (mesma regra de valor, célula a célula) |
| `.streamlit/config.toml` | tema (laranja `#ff6a00` sobre cinza-escuro `#1f2937`, identidade do painel PDAF) |

## Conferência com o Anexo V — resumo

| item | quantidade | valor |
|---|---|---|
| Programas com total idêntico | 536 de 544 | — |
| Programas com verba em código diferente | 4 pares | R$ 4.526.453 (soma zero) |
| Ações que só existem no PDF | 39 | R$ 235.814.336 |
| Ações que só existem no CSV | 0 | — |
| Ações com valor diferente | 30 | — |
| Programas em que o PDF não detalha o total | 11 | R$ 480.104.898 |

Quase toda a divergência está nos programas **82xx (gestão e manutenção)**: o CSV original consolidou
ações de gestão em menos linhas, redistribuindo o valor dentro do mesmo programa.

## Fonte dos dados

`PLOA.2027x2026.xlsx` → aba `Base Dados` (2026) e `ploa27of.pdf` → Anexo V (2027). O CSV da planilha é
gerado sem nenhuma normalização; toda a limpeza acontece no `painel_ploa.py`, de forma visível.
