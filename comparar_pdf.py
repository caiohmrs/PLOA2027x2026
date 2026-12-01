"""Compara o Anexo V oficial do PLOA 2027 (PDF) com a base exportada (CSV) e gera o relatorio.

Uso:  python comparar_pdf.py [ploa27of.pdf] [PLOA2027_Base_Dados.csv]

Como o PDF e lido:
  - paginas de detalhe tem a coluna da esquerda (x~34) com UM codigo: funcao (2), subfuncao (3)
    ou programa (4) + o total daquele nivel -> linhas de hierarquia;
  - as linhas de dado comecam em x~46 com FUNC(2) SUBF(3) PROG(4) ACAO(4) [SUBT(4)];
    o valor fica na coluna da direita (x>=512) e pode cair na linha seguinte;
  - algumas paginas imprimem o programa e depois so o codigo da acao (x~98): a acao herda o PROG;
  - "TOTAL - GERAL" e notas de rodape fecham o registro e sao ignoradas.

Saida: relatorio .xlsx com resumo, divergencias por programa, programas sem detalhe no PDF,
acoes divergentes e a comparacao completa.
"""
import re
import sys
from collections import defaultdict
from pathlib import Path

import pandas as pd
import pymupdf

AQUI = Path(__file__).parent
PDF = Path(sys.argv[1]) if len(sys.argv) > 1 else AQUI / "ploa27of.pdf"
CSV = Path(sys.argv[2]) if len(sys.argv) > 2 else AQUI / "PLOA2027_Base_Dados.csv"
XLSX = AQUI / "PLOA2027_comparacao_PDF.xlsx"

RE_VALOR = re.compile(r"^-?\d{1,3}(\.\d{3})*(,\d+)?$")
RE_UO = re.compile(r"UNIDADE:\s*(\d{5})")
RE_INT = re.compile(r"^\d+$")


def num(s):
    return float(s.replace(".", "").replace(",", "."))


def agrupa_linhas(page):
    grupos = defaultdict(list)
    for x0, y0, x1, y1, txt, *_ in page.get_text("words"):
        grupos[round(y0 / 2.0)].append((x0, txt))
    return [sorted(ws) for _k, ws in sorted(grupos.items())]


def parse_pagina(page, uo, estado):
    """Processa uma pagina mantendo o estado entre paginas (registro que atravessa a quebra).

    Devolve (registros fechados nesta pagina, linhas de hierarquia, valores consumidos nesta pagina).
    """
    regs, hier, consumidos = [], [], []
    prog = estado.get("prog")

    def fecha():
        atual = estado.get("atual")
        if atual:
            regs.append(atual)
            estado["atual"] = None

    def usa(valor):
        if valor:
            consumidos.append(num(valor))
            return True
        return False

    for ws in agrupa_linhas(page):
        codigos, texto, valor = [], [], None
        for x, t in ws:
            if x < 140 and RE_INT.match(t):
                codigos.append((x, t))
            elif 200 <= x < 392:
                texto.append(t)
            elif x >= 512 and RE_VALOR.match(t):
                valor = t

        esquerda = [t for x, t in ws if x < 140]
        if esquerda and not all(RE_INT.match(t) for t in esquerda):
            continue          # cabecalho de pagina / rodape / legenda: ignora (nao fecha o registro)
        if any(t == "R$" for _x, t in ws):
            continue          # rotulo "R$ 1,00" do cabecalho (unidade monetaria), nao e dado

        if codigos and codigos[0][0] < 42:            # funcao / subfuncao / programa
            fecha()
            cod = codigos[0][1]
            if len(cod) == 4:
                prog = cod
            if usa(valor):
                hier.append({"UO": uo, "COD": cod, "NIVEL": len(cod),
                             "NOME": " ".join(texto).strip(), "VALOR": num(valor)})
            continue

        if len(codigos) >= 4 and len(codigos[0][1]) <= 2:   # linha completa
            fecha()
            c = [t for _x, t in codigos]
            estado["atual"] = {"UO": uo, "FUN": c[0], "SUBF": c[1], "PROG": c[2], "ACAO": c[3],
                               "SUBT": c[4] if len(c) >= 5 else None,
                               "TEXTO": " ".join(texto).strip(), "vals": []}
            prog = c[2]
            if usa(valor):
                estado["atual"]["vals"].append(valor)
            continue

        if 1 <= len(codigos) <= 2 and all(90 <= x <= 130 for x, _t in codigos) and prog:
            fecha()                                    # continuacao: so o codigo da acao
            c = [t for _x, t in codigos]
            estado["atual"] = {"UO": uo, "FUN": None, "SUBF": None, "PROG": prog, "ACAO": c[0],
                               "SUBT": c[1] if len(c) == 2 else None,
                               "TEXTO": " ".join(texto).strip(), "vals": []}
            if usa(valor):
                estado["atual"]["vals"].append(valor)
            continue

        atual = estado.get("atual")
        if atual:
            if texto:
                atual["TEXTO"] = (atual["TEXTO"] + " " + " ".join(texto)).strip()
            if usa(valor):
                atual["vals"].append(valor)

    return regs, hier, consumidos


def ler_pdf(com_trace=False):
    doc = pymupdf.open(PDF)
    linhas, hier, trace = [], [], []
    estado = {"atual": None, "prog": None}
    for page in doc:
        txt = page.get_text()
        if "PROGRAMÁTICA" not in txt:
            continue
        m = RE_UO.search(txt.replace("\n", " "))
        uo = m.group(1) if m else None
        # o registro aberto na pagina anterior continua com a UO nova? nao: fecha se mudou de UO
        atual = estado.get("atual")
        if atual and uo and atual.get("UO") and atual["UO"] != uo:
            linhas.append(atual)
            estado["atual"] = None
        regs, h, consumidos = parse_pagina(page, uo, estado)
        linhas += regs
        hier += h
        if com_trace:
            trace.append({"pagina": page.number + 1, "UO": uo, "vals": consumidos,
                          "hier": len(h), "hier_vals": [x["VALOR"] for x in h]})
    if estado.get("atual"):
        linhas.append(estado["atual"])
    for r in linhas:
        r["VALOR"] = round(sum(num(v) for v in r.pop("vals")), 2)
    if com_trace:
        return pd.DataFrame(linhas), pd.DataFrame(hier), trace
    return pd.DataFrame(linhas), pd.DataFrame(hier)


def ler_csv():
    d = pd.read_csv(CSV, sep=";", encoding="utf-8-sig")
    d = d[d["Exercício"] == 2027].copy()
    for c, w in [("UO", 5), ("FUN", 2), ("SUBF", 3), ("PROG", 4), ("ACAO", 4), ("SUBT", 4)]:
        d[c] = d[c].astype(int).astype(str).str.zfill(w)
    d["VALOR"] = pd.to_numeric(d["Valor SUM"])
    return d


def main():
    linhas, hier = ler_pdf()
    csv = ler_csv()
    uo_nome = csv.groupby("UO")["UO.DESC"].first().str.strip().to_dict()
    prog_nome = (hier[hier["NIVEL"] == 4].drop_duplicates(["UO", "COD"])
                 .set_index(["UO", "COD"])["NOME"].str.strip().to_dict())

    total_pdf_linhas = linhas.loc[linhas["SUBT"].isna(), "VALOR"].sum()

    prog_pdf = (hier[hier["NIVEL"] == 4].groupby(["UO", "COD"])["VALOR"].sum()
                .rename("TOTAL_PDF").reset_index().rename(columns={"COD": "PROG"}))
    det_pdf = (linhas[linhas["SUBT"].isna()].groupby(["UO", "PROG"])["VALOR"].sum()
               .rename("DETALHE_PDF").reset_index())
    csv_prog = csv.groupby(["UO", "PROG"])["VALOR"].sum().rename("CSV").reset_index()

    m = prog_pdf.merge(det_pdf, on=["UO", "PROG"], how="outer") \
                .merge(csv_prog, on=["UO", "PROG"], how="outer").fillna(0.0)
    m["DIF_CSV_PDF"] = m["CSV"] - m["TOTAL_PDF"]
    m["FALTA_NO_DETALHE_PDF"] = m["TOTAL_PDF"] - m["DETALHE_PDF"]
    m["UO_NOME"] = m["UO"].map(uo_nome)
    m["PROGRAMA"] = [prog_nome.get((u, p), "") for u, p in zip(m["UO"], m["PROG"])]

    # acoes na mesma chave
    dpdf = (linhas[linhas["SUBT"].isna()].groupby(["UO", "PROG", "ACAO"])["VALOR"].sum()
            .rename("PDF").reset_index())
    dcsv = csv.groupby(["UO", "PROG", "ACAO"])["VALOR"].sum().rename("CSV").reset_index()
    ac = dpdf.merge(dcsv, on=["UO", "PROG", "ACAO"], how="inner")
    ac["DIF"] = ac["CSV"] - ac["PDF"]
    ac = ac[ac["DIF"].abs() >= 1].sort_values("DIF", key=abs, ascending=False)
    nomes_acao = (csv.groupby(["UO", "PROG", "ACAO"])["ACAO.DESC"].first().str.strip().to_dict())
    ac["ACAO_NOME"] = [nomes_acao.get(t, "") for t in zip(ac["UO"], ac["PROG"], ac["ACAO"])]
    ac["UO_NOME"] = ac["UO"].map(uo_nome)

    remanejo = m[m["DIF_CSV_PDF"].abs() >= 1].sort_values(["UO", "PROG"])
    sem_detalhe = m[m["FALTA_NO_DETALHE_PDF"] >= 1].sort_values("FALTA_NO_DETALHE_PDF", ascending=False)
    completo = m.sort_values("TOTAL_PDF", ascending=False)

    # acoes que existem em uma fonte e nao na outra
    fora = dpdf.merge(dcsv, on=["UO", "PROG", "ACAO"], how="outer", indicator=True)
    fora["UO_NOME"] = fora["UO"].map(uo_nome)
    fora["ACAO_NOME"] = [nomes_acao.get(t, "") for t in zip(fora["UO"], fora["PROG"], fora["ACAO"])]
    so_pdf = fora[fora["_merge"] == "left_only"].drop(columns="_merge").sort_values("PDF", ascending=False)
    so_csv = fora[fora["_merge"] == "right_only"].drop(columns="_merge").sort_values("CSV", ascending=False)
    # nome da acao nas linhas que so existem no PDF vem do proprio PDF
    texto_pdf = (linhas[linhas["SUBT"].isna()]
                 .assign(TAM=lambda d: d["TEXTO"].str.len())
                 .sort_values("TAM", ascending=False)
                 .drop_duplicates(["UO", "PROG", "ACAO"])
                 .set_index(["UO", "PROG", "ACAO"])["TEXTO"].to_dict())
    so_pdf["ACAO_NOME"] = [
        texto_pdf.get(t) or n or ""
        for t, n in zip(zip(so_pdf["UO"], so_pdf["PROG"], so_pdf["ACAO"]), so_pdf["ACAO_NOME"])
    ]

    # subfuncao (mostra o quanto o detalhe do CSV se afasta do oficial abaixo do programa)
    sub_pdf = (linhas[linhas["SUBT"].isna()].groupby(["UO", "PROG", "SUBF"])["VALOR"].sum()
               .rename("PDF").reset_index())
    sub_csv = csv.groupby(["UO", "PROG", "SUBF"])["VALOR"].sum().rename("CSV").reset_index()
    sub = sub_pdf.merge(sub_csv, on=["UO", "PROG", "SUBF"], how="outer").fillna(0.0)
    sub["DIF"] = sub["CSV"] - sub["PDF"]
    sub = sub[sub["DIF"].abs() >= 1].sort_values("DIF", key=abs, ascending=False)
    sub["UO_NOME"] = sub["UO"].map(uo_nome)

    def moeda(v):
        return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    resumo = pd.DataFrame({
        "item": ["Total do PDF (soma dos programas)", "Total do CSV (2027)",
                 "Diferença", "Programas (UO+PROG)", "Programas com total idêntico",
                 "Programas com verba em código diferente", "Programas em que o PDF não detalha o total",
                 "Valor não detalhado no PDF", "Ações com valor diferente na mesma chave",
                 "Ações que só existem no PDF", "Valor dessas ações",
                 "Ações que só existem no CSV", "Valor dessas ações",
                 "Subfunções divergentes", "Soma do detalhe (linhas de ação no PDF)"],
        "valor": [
            moeda(m["TOTAL_PDF"].sum()), moeda(m["CSV"].sum()),
            moeda(m["CSV"].sum() - m["TOTAL_PDF"].sum()),
            str(len(m)), str(int((m["DIF_CSV_PDF"].abs() < 1).sum())),
            str(len(remanejo)), str(len(sem_detalhe)),
            moeda(sem_detalhe["FALTA_NO_DETALHE_PDF"].sum()), str(len(ac)),
            str(len(so_pdf)), moeda(so_pdf["PDF"].sum()),
            str(len(so_csv)), moeda(so_csv["CSV"].sum()),
            str(len(sub)), moeda(total_pdf_linhas),
        ],
    })

    with pd.ExcelWriter(XLSX, engine="openpyxl") as xl:
        resumo.to_excel(xl, sheet_name="Resumo", index=False)
        remanejo.to_excel(xl, sheet_name="1_codigo_diferente", index=False)
        sem_detalhe.to_excel(xl, sheet_name="2_PDF_sem_detalhe", index=False)
        ac.to_excel(xl, sheet_name="3_acoes_divergentes", index=False)
        so_pdf.to_excel(xl, sheet_name="4_so_no_PDF", index=False)
        so_csv.to_excel(xl, sheet_name="5_so_no_CSV", index=False)
        sub.to_excel(xl, sheet_name="6_subfuncoes", index=False)
        completo.to_excel(xl, sheet_name="7_comparacao_completa", index=False)

    print(resumo.to_string(index=False))
    print()
    print("1) mesma verba em programa diferente:")
    print(remanejo[["UO", "PROG", "PROGRAMA", "TOTAL_PDF", "CSV", "DIF_CSV_PDF"]].to_string(index=False))
    print()
    print("2) programas em que o PDF não detalha o próprio total:")
    print(sem_detalhe[["UO", "UO_NOME", "PROG", "PROGRAMA", "TOTAL_PDF", "DETALHE_PDF",
                       "CSV", "FALTA_NO_DETALHE_PDF"]].to_string(index=False))
    print()
    print(f"relatorio: {XLSX.name}")


if __name__ == "__main__":
    main()
