# PLOA 2027 x 2026 — ações por função (DF)

Painel Streamlit que compara a **proposta orçamentária de 2027 (PLOA)** com **2026**, por
**função** e **ação**, mostrando a **diferença em R$ e em %**.

## Regra de valor

- Métrica: `Valor SUM` (o campo comparável entre os anos).
- **Botão na barra lateral — "Completar 2026 com a Dotação Autorizada"** (ligado por padrão):
  - **Ligado:** onde o valor de 2026 está vazio ou zero, entra a `Dotação Autorizada SUM`.
  - **Desligado:** apenas o `Valor SUM`, sem complemento (linhas de 2026 sem valor ficam em zero).
- 2027 não tem dotação autorizada, empenhado nem liquidado (é proposta) — essas colunas são ignoradas.
- 14 linhas de 2027 estão sem descrição de ação (R$ 132,1 mi) e aparecem como `(sem descrição)`.

## O que o painel mostra

- **Filtros (barra lateral):** função (seleção múltipla), busca no texto da ação, ordenação da tabela
  e quantidade de ações no gráfico.
- **Cartões:** total 2026, total 2027, diferença (R$ e %) e nº de ações no recorte.
- **Tabela:** Ação · 2026 · 2027 · Diferença R$ · Dif. % · Situação (`novo` quando 2026 = 0 e 2027 > 0).
- **Gráfico:** as N maiores diferenças (em módulo), verde para alta e vermelho para queda.
- **Download** do recorte filtrado em CSV (`;`, decimal com vírgula, UTF-8 com BOM).

## Rodar localmente

```bash
pip install -r requirements.txt
streamlit run painel_ploa.py
```

Abre em `http://localhost:8501`.

## Arquivos

| arquivo | o que é |
|---|---|
| `painel_ploa.py` | o painel Streamlit |
| `PLOA2027_Base_Dados.csv` | aba `Base Dados` da planilha, exportada sem transformação (12.222 linhas, 20 colunas, `;`, UTF-8 com BOM) |
| `extrair_base_dados.py` | gera o CSV a partir de `PLOA.2027x2026.xlsx` (valores célula a célula, sem limpeza) |
| `PLOA.2027x2026.xlsx` | planilha de origem |
| `loa27.ipynb` | notebook de análise (mesma regra de valor, célula a célula) |
| `.streamlit/config.toml` | tema (laranja `#ff6a00` sobre cinza-escuro `#1f2937`, mesma identidade do painel PDAF) |

## Fonte dos dados

`PLOA.2027x2026.xlsx` → aba `Base Dados`. O CSV é gerado sem nenhuma normalização (texto idêntico à
planilha, inclusive os espaços de preenchimento); toda a limpeza acontece no `painel_ploa.py`, de forma
visível.
