"""Lista TODAS as diferencas entre o PDF oficial (Anexo V) e a base do CSV, por categoria."""
from pathlib import Path

import pandas as pd

from comparar_pdf import ler_pdf, ler_csv

AQUI = Path(__file__).parent
XLSX = AQUI / "PLOA2027_diferencas.xlsx"

linhas, hier = ler_pdf()
csv = ler_csv()
uo_nome = csv.groupby("UO")["UO.DESC"].first().str.strip().to_dict()
prog_nome = (hier[hier["NIVEL"] == 4].drop_duplicates(["UO", "COD"])
             .set_index(["UO", "COD"])["NOME"].str.strip().to_dict())
acao_nome_csv = (csv.groupby(["UO", "PROG", "ACAO"])["ACAO.DESC"].first().str.strip().to_dict())

# ---------------- niveis de comparacao
prog_pdf = (hier[hier["NIVEL"] == 4].groupby(["UO", "COD"])["VALOR"].sum()
            .rename("TOTAL_PDF").reset_index().rename(columns={"COD": "PROG"}))
det_pdf = (linhas[linhas["SUBT"].isna()].groupby(["UO", "PROG"])["VALOR"].sum()
           .rename("DETALHE_PDF").reset_index())
csv_prog = csv.groupby(["UO", "PROG"])["VALOR"].sum().rename("CSV").reset_index()
prog = prog_pdf.merge(det_pdf, on=["UO", "PROG"], how="outer") \
               .merge(csv_prog, on=["UO", "PROG"], how="outer").fillna(0.0)
prog["DIF"] = prog["CSV"] - prog["TOTAL_PDF"]
prog["FALTA_NO_DETALHE_PDF"] = prog["TOTAL_PDF"] - prog["DETALHE_PDF"]
prog["UO_NOME"] = prog["UO"].map(uo_nome)
prog["PROGRAMA"] = [prog_nome.get((u, p), "") for u, p in zip(prog["UO"], prog["PROG"])]

acoes_pdf = (linhas[linhas["SUBT"].isna()].groupby(["UO", "PROG", "ACAO"])["VALOR"].sum()
             .rename("PDF").reset_index())
acoes_csv = csv.groupby(["UO", "PROG", "ACAO"])["VALOR"].sum().rename("CSV").reset_index()
todas = acoes_pdf.merge(acoes_csv, on=["UO", "PROG", "ACAO"], how="outer", indicator=True)
todas["PDF"] = todas["PDF"].fillna(0.0)
todas["CSV"] = todas["CSV"].fillna(0.0)
todas["DIF"] = todas["CSV"] - todas["PDF"]
todas["UO_NOME"] = todas["UO"].map(uo_nome)
todas["ACAO_NOME"] = [acao_nome_csv.get(t, "") for t in zip(todas["UO"], todas["PROG"], todas["ACAO"])]
texto_pdf = (linhas[linhas["SUBT"].isna()].assign(T=lambda d: d["TEXTO"].str.len())
             .sort_values("T", ascending=False).drop_duplicates(["UO", "PROG", "ACAO"])
             .set_index(["UO", "PROG", "ACAO"])["TEXTO"].to_dict())
todas["ACAO_NOME_PDF"] = [texto_pdf.get(t, "") for t in zip(todas["UO"], todas["PROG"], todas["ACAO"])]
todas["ACAO_NOME"] = todas["ACAO_NOME"].where(todas["ACAO_NOME"].str.len() > 0, todas["ACAO_NOME_PDF"])

# programas em que o proprio PDF nao detalha o total / UOs com linha de continuacao
sem_detalhe = {(str(u), str(p)) for u, p in
               prog.loc[prog["FALTA_NO_DETALHE_PDF"] >= 1, ["UO", "PROG"]].itertuples(index=False)}
continuacao = set(linhas.loc[linhas["FUN"].isna() & linhas["SUBT"].isna(), "UO"].astype(str).unique())


def marca(df):
    return [((str(u), str(p)) in sem_detalhe, str(u) in continuacao)
            for u, p in zip(df["UO"], df["PROG"])]

# ---------------- categorias
cat1 = prog[prog["DIF"].abs() >= 1].sort_values(["UO", "PROG"]).copy()
cat1["CATEGORIA"] = "1. mesma verba em codigo de programa diferente"

so_pdf = todas[todas["_merge"] == "left_only"].copy()
so_csv = todas[todas["_merge"] == "right_only"].copy()
div = todas[(todas["_merge"] == "both") & (todas["DIF"].abs() >= 1)].copy()

for df in (so_pdf, so_csv, div):
    m = marca(df)
    df["PROGRAMA_SEM_DETALHE"] = [a for a, _b in m]
    df["UO_CONTINUACAO"] = [b for _a, b in m]

cat2 = so_pdf[~so_pdf["PROGRAMA_SEM_DETALHE"] & ~so_pdf["UO_CONTINUACAO"]].sort_values("PDF", ascending=False)
cat3 = so_csv[~so_csv["PROGRAMA_SEM_DETALHE"] & ~so_csv["UO_CONTINUACAO"]].sort_values("CSV", ascending=False)
cat4 = div[~div["PROGRAMA_SEM_DETALHE"] & ~div["UO_CONTINUACAO"]].sort_values("DIF", key=abs, ascending=False)
ruido = pd.concat([
    so_pdf[so_pdf["PROGRAMA_SEM_DETALHE"] | so_pdf["UO_CONTINUACAO"]],
    so_csv[so_csv["PROGRAMA_SEM_DETALHE"] | so_csv["UO_CONTINUACAO"]],
    div[div["PROGRAMA_SEM_DETALHE"] | div["UO_CONTINUACAO"]],
]).drop_duplicates(["UO", "PROG", "ACAO"]).sort_values(["UO", "PROG", "ACAO"])

# ---------------- resumo
def moeda(v):
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

resumo = pd.DataFrame([
    ("Total dos programas no PDF", moeda(prog["TOTAL_PDF"].sum()), ""),
    ("Total no CSV (2027)", moeda(prog["CSV"].sum()), ""),
    ("Diferenca", moeda(prog["CSV"].sum() - prog["TOTAL_PDF"].sum()), "identico"),
    ("Programas (UO+PROG)", str(len(prog)), ""),
    ("Programas com total identico", str(int((prog["DIF"].abs() < 1).sum())), ""),
    ("1. Programa com verba em codigo diferente", str(len(cat1) // 2) + " pares", moeda(cat1["DIF"].abs().sum() / 2)),
    ("2. Acoes que so existem no PDF", str(len(cat2)), moeda(cat2["PDF"].sum())),
    ("3. Acoes que so existem no CSV", str(len(cat3)), moeda(cat3["CSV"].sum())),
    ("4. Acoes com valor diferente", str(len(cat4)), moeda(cat4["DIF"].sum())),
    ("Ruidо: programas em que o PDF nao detalha o total", str(len(sem_detalhe)), moeda(prog["FALTA_NO_DETALHE_PDF"].sum())),
    ("Ruidо: UOs com linha de continuacao (sem SUBT)", str(len(continuacao)), sorted(continuacao)),
    ("Linhas de comparacao afetadas por esse ruido", str(len(ruido)), ""),
], columns=["item", "quantidade / valor", "observacao"])

with pd.ExcelWriter(XLSX, engine="openpyxl") as xl:
    resumo.to_excel(xl, sheet_name="Resumo", index=False)
    cat1.to_excel(xl, sheet_name="1_codigo_programa", index=False)
    cat2.to_excel(xl, sheet_name="2_so_no_PDF", index=False)
    cat3.to_excel(xl, sheet_name="3_so_no_CSV", index=False)
    cat4.to_excel(xl, sheet_name="4_valor_diferente", index=False)
    prog[prog["FALTA_NO_DETALHE_PDF"] >= 1].to_excel(xl, sheet_name="5_PDF_sem_detalhe", index=False)
    ruido.to_excel(xl, sheet_name="6_ruido_do_PDF", index=False)
    todas.to_excel(xl, sheet_name="7_todas_as_acoes", index=False)

print(resumo.to_string(index=False))
print()
print("=== 1) codigo de programa diferente ===")
print(cat1[["UO", "PROG", "PROGRAMA", "TOTAL_PDF", "CSV", "DIF"]].to_string(index=False))
print()
print("=== 2) acoes so no PDF ===")
print(cat2[["UO", "PROG", "ACAO", "PDF", "ACAO_NOME"]].to_string(index=False, max_colwidth=48))
print()
print("=== 3) acoes so no CSV ===")
print(cat3[["UO", "PROG", "ACAO", "CSV", "ACAO_NOME"]].to_string(index=False, max_colwidth=48))
print()
print("=== 4) acoes com valor diferente ===")
print(cat4[["UO", "PROG", "ACAO", "PDF", "CSV", "DIF", "ACAO_NOME"]].to_string(index=False, max_colwidth=40))
print()
print("arquivo:", XLSX.name)
