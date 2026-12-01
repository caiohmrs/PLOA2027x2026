"""Monta a base de 2027 a partir do PDF oficial e gera a planilha de mudancas.

Regra:
  - onde o PDF detalha (536 dos 544 programas), o detalhe do PDF substitui o do CSV;
  - nos 11 programas em que o PDF nao detalha o proprio total, fica o CSV (unica fonte);
  - 2026 nao muda.

Saidas:
  PLOA2027_Base_Dados_v2.csv  (mesmo esquema do CSV antigo: 2026 + 2027 novos)
  PLOA2027_mudancas.xlsx      (programa - acao - valor antigo - valor novo + status)
"""
from pathlib import Path

import pandas as pd

AQUI = Path(__file__).parent
BASE = AQUI / "PLOA2027_Base_Dados.csv"
PDFCSV = AQUI / "PLOA2027_PDF_linhas.csv"
SAIDA = AQUI / "PLOA2027_Base_Dados_v2.csv"
MUD = AQUI / "PLOA2027_mudancas.xlsx"

COLS = ["Exercício", "ESF", "UO", "UO.DESC", "FUN", "FUN.DESC", "SUBF", "SUBF.DESC",
        "PROG", "PROG.DESC", "ACAO", "ACAO.DESC", "SUBT", "SUBT.DESC", "NAT", "FTE",
        "Valor SUM", "Dotação Autorizada SUM", "Empenhado SUM", "Liquidado SUM"]


def z(serie, w):
    return serie.astype(int).astype(str).str.zfill(w)


def _grava(destino, resumo, m, cols):
    with pd.ExcelWriter(destino, engine="openpyxl") as xl:
        resumo.to_excel(xl, sheet_name="Resumo", index=False)
        m[m["status"] != "igual"][cols].to_excel(xl, sheet_name="Mudanças", index=False)
        m[cols].to_excel(xl, sheet_name="Tudo", index=False)


def main():
    # ---------------- base antiga
    velho = pd.read_csv(BASE, sep=";", encoding="utf-8-sig")
    for c, w in [("UO", 5), ("FUN", 2), ("SUBF", 3), ("PROG", 4), ("ACAO", 4), ("SUBT", 4)]:
        velho[c] = z(velho[c], w)
    velho["Valor SUM"] = pd.to_numeric(velho["Valor SUM"])
    v27 = velho[velho["Exercício"] == 2027].copy()
    v26 = velho[velho["Exercício"] == 2026].copy()

    # ---------------- detalhe do PDF
    pdf = pd.read_csv(PDFCSV, sep=";", decimal=",",
                      dtype={"uo": str, "prog": str, "acao": str, "subt": str,
                             "fun": str, "subf": str})
    for c in ("uo", "prog", "acao", "subt", "fun", "subf"):
        pdf[c] = pdf[c].fillna("")
    pdf["valor"] = pd.to_numeric(pdf["valor"])
    pdf = pdf.rename(columns={"uo": "UO", "prog": "PROG", "acao": "ACAO", "subt": "SUBT",
                              "fun": "FUN", "subf": "SUBF", "nat": "NAT", "fte": "FTE",
                              "valor": "Valor SUM"})
    pdf["FUN"] = pdf["FUN"].where(pdf["FUN"] != "", None)
    pdf["SUBF"] = pdf["SUBF"].where(pdf["SUBF"] != "", None)
    det = pdf[pdf["tipo"].isin(["detalhe", "continuacao"])].copy()

    # nomes e codigos que faltam na linha de continuacao vem da base antiga
    chave = ["UO", "PROG", "ACAO"]
    mapa = (v27.groupby(chave)
            .agg(FUN=("FUN", "first"), SUBF=("SUBF", "first"),
                 FUN_DESC=("FUN.DESC", "first"), SUBF_DESC=("SUBF.DESC", "first"))
            .reset_index())
    det = det.rename(columns={"uo": "UO", "prog": "PROG", "acao": "ACAO", "subt": "SUBT",
                              "fun": "FUN", "subf": "SUBF", "nat": "NAT", "fte": "FTE",
                              "valor": "Valor SUM"})
    det["FUN"] = det["FUN"].where(det["FUN"] != "", None)
    det["SUBF"] = det["SUBF"].where(det["SUBF"] != "", None)
    det = det.merge(mapa, on=chave, how="left", suffixes=("", "_velho"))
    det["FUN"] = det["FUN"].fillna(det["FUN_velho"])
    det["SUBF"] = det["SUBF"].fillna(det["SUBF_velho"])
    det["SUBT"] = det["SUBT"].fillna("")

    # ---------------- programas em que o PDF nao detalha
    prog_pdf = det.groupby(["UO", "PROG"], as_index=False)["Valor SUM"].sum()
    prog_tot = (pdf[pdf["tipo"] == "acao"].groupby(["UO", "PROG"], as_index=False)["Valor SUM"].sum()
                .rename(columns={"Valor SUM": "total_pdf"}))
    chk = prog_tot.merge(prog_pdf, on=["UO", "PROG"], how="outer").fillna(0)
    quebrados = chk[(chk["total_pdf"] - chk["Valor SUM"]).abs() >= 1][["UO", "PROG"]].copy()
    # programa que existe na base antiga e nao aparece no detalhe do PDF tambem e "sem detalhe"
    faltando = set(zip(v27["UO"], v27["PROG"])) - set(zip(chk["UO"], chk["PROG"]))
    if faltando:
        quebrados = pd.concat([quebrados, pd.DataFrame(list(faltando), columns=["UO", "PROG"])])
    quebrados = quebrados.drop_duplicates()
    # o defeito contamina a UO inteira (remanejamento entre programas vizinhos): manter a UO antiga
    uos_quebradas = set(quebrados["UO"].unique())
    quebrados = pd.DataFrame({"UO": sorted(uos_quebradas)})
    det["quebrado"] = det["UO"].isin(uos_quebradas)

    # ---------------- monta 2027 novo
    novo_pdf = det[~det["quebrado"]].copy()
    novo_velho = v27[v27["UO"].isin(uos_quebradas)].copy()
    novo_velho["quebrado"] = True

    # descricoes: nome da acao pela base antiga (inclusive de outro ano, pelo codigo da acao)
    desc_acao = (v27.groupby(["UO", "PROG", "ACAO"])["ACAO.DESC"].first().to_dict())
    _nomes = velho.dropna(subset=["ACAO.DESC"]).assign(N=lambda d: d["ACAO.DESC"].str.strip())
    _nomes = _nomes[_nomes["N"] != ""]
    mapa_nome = _nomes.groupby("ACAO")["N"].agg(lambda s: s.value_counts().index[0]).to_dict()

    def nome_de(row):
        return (desc_acao.get((row["UO"], row["PROG"], row["ACAO"]), "")
                or mapa_nome.get(row["ACAO"], ""))

    novo_pdf["ACAO.DESC"] = [nome_de(r) for _, r in novo_pdf.iterrows()]
    vazio = novo_pdf["ACAO.DESC"].fillna("").eq("")
    if vazio.any():
        nomes = (pdf.groupby(["UO", "PROG", "ACAO"])["ACAO_NOME"].first().to_dict()
                 if "ACAO_NOME" in pdf.columns else {})
        novo_pdf.loc[vazio, "ACAO.DESC"] = [
            nomes.get((u, p, a), a)
            for u, p, a in zip(novo_pdf.loc[vazio, "UO"], novo_pdf.loc[vazio, "PROG"],
                               novo_pdf.loc[vazio, "ACAO"])
        ]

    # completar colunas de descricao/ESF que o detalhe do PDF nao traz
    novo_pdf["ESF"] = novo_pdf["UO"].map(v27.groupby("UO")["ESF"].first()).fillna(1).astype(int).astype(str)
    novo_pdf["UO.DESC"] = novo_pdf["UO"].map(v27.groupby("UO")["UO.DESC"].first()).fillna("")
    novo_pdf["FUN.DESC"] = novo_pdf["FUN"].map(v27.groupby("FUN")["FUN.DESC"].first()).fillna("")
    novo_pdf["SUBF.DESC"] = novo_pdf["SUBF"].map(v27.groupby("SUBF")["SUBF.DESC"].first()).fillna("")
    novo_pdf["PROG.DESC"] = novo_pdf["PROG"].map(v27.groupby("PROG")["PROG.DESC"].first()).fillna("")

    # descricao do subtitulo: precisa casar UO+ACAO+SUBT (o mesmo SUBT muda de texto por acao)
    mapa_sub3 = (v27.groupby(["UO", "ACAO", "SUBT"])["SUBT.DESC"].first().to_dict())
    mapa_sub_acao = (v27.groupby(["ACAO", "SUBT"])["SUBT.DESC"].first().to_dict())
    novo_pdf["SUBT.DESC"] = [
        mapa_sub3.get((u, a, s)) or mapa_sub_acao.get((a, s)) or d
        for u, s, a, d in zip(novo_pdf["UO"], novo_pdf["SUBT"], novo_pdf["ACAO"], novo_pdf["ACAO.DESC"])
    ]
    novo_pdf["NAT"] = novo_pdf["NAT"].fillna("").astype(str).str.replace(r"\.0$", "", regex=True)
    novo_pdf["FTE"] = novo_pdf["FTE"].fillna("").astype(str)
    novo_pdf["SUBT"] = novo_pdf["SUBT"].fillna("").astype(str)

    # colunas auxiliares
    for df in (novo_pdf, novo_velho):
        df.drop(columns=[c for c in ("quebrado", "FUN_velho", "SUBF_velho") if c in df.columns],
                inplace=True, errors="ignore")

    novo_pdf["Exercício"] = 2027
    novo_pdf["Dotação Autorizada SUM"] = 0
    novo_pdf["Empenhado SUM"] = 0
    novo_pdf["Liquidado SUM"] = 0

    base27 = pd.concat([novo_velho[COLS], novo_pdf[COLS]], ignore_index=True)
    base27["Exercício"] = 2027
    for c in ("Dotação Autorizada SUM", "Empenhado SUM", "Liquidado SUM"):
        base27[c] = 0

    final = pd.concat([v26[COLS], base27[COLS]], ignore_index=True)
    # numeros inteiros sem ".0" (como no CSV original)
    v = final["Valor SUM"].astype(float)
    final["Valor SUM"] = [
        int(x) if float(x) % 1 == 0 else float(x) for x in v
    ]
    final.to_csv(SAIDA, sep=";", index=False, encoding="utf-8-sig")

    # ---------------- planilha de mudancas (nivel acao)
    ch = ["UO", "PROG", "ACAO"]
    a = v27.groupby(ch, as_index=False)["Valor SUM"].sum().rename(columns={"Valor SUM": "valor_antigo"})
    b = base27.groupby(ch, as_index=False)["Valor SUM"].sum().rename(columns={"Valor SUM": "valor_novo"})
    m = a.merge(b, on=ch, how="outer", indicator=True).fillna(0.0)
    m["diferenca"] = m["valor_novo"] - m["valor_antigo"]

    def status(r):
        if r["_merge"] == "left_only":
            return "saiu (estava no CSV, nao esta no PDF)"
        if r["_merge"] == "right_only":
            return "novo (so no PDF)"
        if abs(r["diferenca"]) < 0.5:
            return "igual"
        return "alterado"

    m["status"] = [status(r) for _, r in m.iterrows()]
    mapa_prog = (v27.groupby(["UO", "PROG"])["PROG.DESC"].first().to_dict())
    m["UO_NOME"] = m["UO"].map(velho.groupby("UO")["UO.DESC"].first().str.strip())
    m["ACAO_NOME"] = [
        mapa_nome.get(a, "") or desc_acao.get((u, p, a), "")
        for u, p, a in zip(m["UO"], m["PROG"], m["ACAO"])
    ]
    m["PROG_NOME"] = [mapa_prog.get((u, p), "") for u, p in zip(m["UO"], m["PROG"])]
    m["diferenca_%"] = [
        (d / ant * 100) if ant else float("nan")
        for d, ant in zip(m["diferenca"], m["valor_antigo"])
    ]

    # colunas legiveis: codigo - nome
    m["UO"] = m["UO"] + " - " + m["UO_NOME"].fillna("").str.strip()
    m["PROGRAMA"] = m["PROG"] + " - " + m["PROG_NOME"].str.strip()
    m["AÇÃO"] = m["ACAO"] + " - " + m["ACAO_NOME"].str.strip()

    ordem = {"novo (so no PDF)": 0, "alterado": 1, "saiu (estava no CSV, nao esta no PDF)": 2, "igual": 3}
    m["ordem"] = m["status"].map(ordem)
    m = m.sort_values(["ordem", "diferenca"], key=lambda s: s if s.name != "diferenca" else s.abs(),
                      ascending=[True, False])

    resumo = pd.DataFrame([
        ("Base antiga (2027)", f"R$ {v27['Valor SUM'].sum():,.2f}", f"{len(v27)} linhas"),
        ("Base nova (2027, PDF + fallback)", f"R$ {base27['Valor SUM'].sum():,.2f}", f"{len(base27)} linhas"),
        ("Diferenca de total", f"R$ {base27['Valor SUM'].sum() - v27['Valor SUM'].sum():,.2f}", ""),
        ("Programas sem detalhe no PDF (mantidos do CSV)", f"{len(quebrados)}", ""),
        ("Acoes novas (so no PDF)", f"{(m['status'] == 'novo (so no PDF)').sum()}", ""),
        ("Acoes alteradas", f"{(m['status'] == 'alterado').sum()}", ""),
        ("Acoes que sairam", f"{(m['status'] == 'saiu (estava no CSV, nao esta no PDF)').sum()}", ""),
        ("Acoes iguais", f"{(m['status'] == 'igual').sum()}", ""),
    ], columns=["item", "valor", "detalhe"])

    cols_mud = ["UO", "PROGRAMA", "AÇÃO", "valor_antigo", "valor_novo", "diferenca", "diferenca_%", "status"]
    destino = MUD
    try:
        _grava(MUD, resumo, m, cols_mud)
    except PermissionError:
        destino = MUD.with_name(MUD.stem + "_2" + MUD.suffix)
        _grava(destino, resumo, m, cols_mud)
        print(f"(o {MUD.name} estava aberto no Excel — gravei como {destino.name})")

    print(resumo.to_string(index=False))
    print()
    print("arquivos:", SAIDA.name, "|", destino.name)


if __name__ == "__main__":
    main()
