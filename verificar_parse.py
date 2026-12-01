"""Verificacao independente do parser: reconcilia, pagina por pagina, os valores brutos
da coluna de valor (x >= 512) com o que o parser registrou naquela pagina.

Se o parser perder uma linha, sobra valor bruto sem registro (ou registro sem valor).
"""
import re
from collections import defaultdict

import pymupdf

from comparar_pdf import PDF, RE_VALOR, agrupa_linhas, ler_pdf, num

linhas, hier, trace = ler_pdf(com_trace=True)
por_pagina = {t["pagina"]: t for t in trace}

doc = pymupdf.open(PDF)
tot_bruto = tot_parseado = 0.0
tok_bruto = tok_parseado = 0
ok, ruins = 0, []

for page in doc:
    p = page.number + 1
    if p not in por_pagina:
        continue
    bruto, tokens = 0.0, 0
    for ws in agrupa_linhas(page):
        # linhas de rodape/legenda ("TOTAL - GERAL", "(*) Prioridade LDO"...) nao sao dado
        esquerda = [t for x, t in ws if x < 140]
        if esquerda and not all(t.isdigit() for t in esquerda):
            continue
        if any(t == "R$" for _x, t in ws):
            continue                      # rotulo "R$ 1,00" do cabecalho (unidade), nao e dado
        for x, t in ws:
            if x >= 512 and RE_VALOR.match(t):
                bruto += num(t)
                tokens += 1

    tr = por_pagina[p]
    parseado = sum(tr["vals"])          # ja inclui os valores das linhas de hierarquia
    n_parseado = len(tr["vals"])

    tot_bruto += bruto
    tot_parseado += parseado
    tok_bruto += tokens
    tok_parseado += n_parseado

    if abs(bruto - parseado) > 0.5:
        ruins.append((abs(bruto - parseado), p, tr["UO"], bruto, parseado, tokens, n_parseado))
    else:
        ok += 1

print(f"paginas de detalhe: {ok + len(ruins)} | batem: {ok} | divergem: {len(ruins)}")
print(f"valor bruto na coluna : R$ {tot_bruto:,.2f}  ({tok_bruto} valores impressos)")
print(f"valor registrado      : R$ {tot_parseado:,.2f}  ({tok_parseado} valores lidos)")
print(f"diferenca             : R$ {tot_bruto - tot_parseado:,.2f}  "
      f"({tok_bruto - tok_parseado} valores)")
if ruins:
    ruins.sort(reverse=True)
    print("\npaginas com residuo (dif | pag | UO | bruto | lido | tokens bruto/lido):")
    for d, p, uo, b, pa, tb, tl in ruins[:15]:
        print(f"  {d:>15,.2f} | {p:>3} | {uo} | {b:>16,.2f} | {pa:>16,.2f} | {tb}/{tl}")
