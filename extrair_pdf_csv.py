"""Transforma o Anexo V (PLOA 2027) em CSV no nivel de linha impressa.

Uma linha do PDF = uma linha do CSV:
  uo;fun;subf;prog;acao;subt;nat;fte;valor;tipo

tipo:
  acao        = linha de total da acao (4 codigos, sem subtitulo)
  detalhe     = linha de subtitulo/natureza (5 codigos)
  continuacao = pagina em que o PDF imprime so o codigo da acao (sem FUN/SUBF/SUBT)

O NAT vem dos digitos antes da coluna de fonte (x < 480) e a FTE do par "NNNN - NNNN" (x 480..512).
Valida: soma dos detalhes de cada acao x total impresso da acao.
"""
import re
from collections import defaultdict
from pathlib import Path

import pandas as pd
import pymupdf

AQUI = Path(__file__).parent
PDF = AQUI / "ploa27of.pdf"
OUT = AQUI / "PLOA2027_PDF_linhas.csv"

RE_VALOR = re.compile(r"^-?\d{1,3}(\.\d{3})*(,\d+)?$")
RE_INT = re.compile(r"^\d+$")
RE_UO = re.compile(r"UNIDADE:\s*(\d{5})")


def num(s):
    return float(s.replace(".", "").replace(",", "."))


def agrupa(page):
    g = defaultdict(list)
    for x0, y0, x1, y1, t, *_ in page.get_text("words"):
        g[round(y0 / 2.0)].append((x0, t))
    return [sorted(v) for _k, v in sorted(g.items())]


def main():
    doc = pymupdf.open(PDF)
    rows = []
    ctx = {"fun": None, "subf": None, "prog": None, "acao": None, "subt": None}
    uo = None

    for page in doc:
        txt = page.get_text()
        if "PROGRAMÁTICA" not in txt:
            continue
        m = RE_UO.search(txt.replace("\n", " "))
        uo = m.group(1) if m else uo

        for ws in agrupa(page):
            esquerda = [t for x, t in ws if x < 140]
            if esquerda and not all(RE_INT.match(t) for t in esquerda):
                continue                                  # cabecalho / rodape / legenda
            if any(t == "R$" for _x, t in ws):
                continue                                  # rotulo "R$ 1,00"

            codigos = [(x, t) for x, t in ws if x < 140 and RE_INT.match(t)]
            # coluna da direita: [letra] NAT(4 digitos) [FONTE NNNN - NNNN]
            direita = [t for x, t in ws if 390 <= x < 512]
            nat, fte = "", ""
            if "-" in direita:
                i = direita.index("-")
                if 0 < i < len(direita) - 1:
                    fte = f"{direita[i - 1]} - {direita[i + 1]}"
                nat = "".join(t for t in direita[:i - 1] if RE_INT.match(t))[:4]
            else:
                nat = "".join(t for t in direita if RE_INT.match(t))[:4]
            valor = None
            for x, t in ws:
                if x >= 512 and RE_VALOR.match(t):
                    valor = t

            if codigos and codigos[0][0] < 42:             # funcao / subfuncao / programa
                if len(codigos[0][1]) == 4:
                    ctx["prog"] = codigos[0][1]
                continue

            if len(codigos) >= 4 and len(codigos[0][1]) <= 2:
                c = [t for _x, t in codigos]
                ctx.update(fun=c[0], subf=c[1], prog=c[2], acao=c[3],
                           subt=c[4] if len(c) >= 5 else None)
                if valor:
                    rows.append({"uo": uo, **ctx, "nat": nat, "fte": fte, "valor": num(valor),
                                 "tipo": "acao" if ctx["subt"] is None else "detalhe"})
                continue

            if 1 <= len(codigos) <= 2 and all(90 <= x <= 130 for x, _t in codigos):
                c = [t for _x, t in codigos]
                ctx.update(fun=None, subf=None, acao=c[0], subt=c[1] if len(c) == 2 else None)
                if valor:
                    rows.append({"uo": uo, **ctx, "nat": nat, "fte": fte, "valor": num(valor),
                                 "tipo": "continuacao"})
                continue

            if valor:                                      # linha so de valor (detalhe)
                rows.append({"uo": uo, **ctx, "nat": nat, "fte": fte, "valor": num(valor),
                             "tipo": "acao" if ctx["subt"] is None else "detalhe"})

    df = pd.DataFrame(rows)
    df.to_csv(OUT, sep=";", index=False, decimal=",", encoding="utf-8-sig")

    acoes = df[df["tipo"] == "acao"]
    detalhe = df[df["tipo"].isin(["detalhe", "continuacao"])]
    print("linhas no CSV:", len(df))
    print("  total de acao :", len(acoes), f"| R$ {acoes['valor'].sum():,.2f}")
    print("  detalhe       :", len(detalhe), f"| R$ {detalhe['valor'].sum():,.2f}")
    print("  continuacao   :", (df["tipo"] == "continuacao").sum())

    # invariante: detalhe de cada acao == total impresso da acao
    chave = ["uo", "fun", "subf", "prog", "acao"]
    tot = acoes.groupby(["uo", "prog", "acao"], dropna=False)["valor"].sum()
    det = detalhe.assign(
        fun=detalhe["fun"], subf=detalhe["subf"]
    ).groupby(["uo", "prog", "acao"], dropna=False)["valor"].sum()
    j = pd.concat([tot.rename("acao"), det.rename("detalhe")], axis=1).fillna(0.0)
    j["dif"] = j["detalhe"] - j["acao"]
    ruins = j[j["dif"].abs() >= 0.5]
    print(f"\nacoes: {len(j)} | com detalhe == total: {len(j) - len(ruins)} | divergentes: {len(ruins)}")
    print(f"soma das divergencias: R$ {ruins['dif'].sum():,.2f}")
    if len(ruins):
        print(ruins.sort_values("dif", key=abs, ascending=False).head(12).to_string())
    print(f"\narquivo: {OUT.name}")


if __name__ == "__main__":
    main()
