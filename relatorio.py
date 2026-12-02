"""Geradores de relatorio (Excel e PDF) a partir dos filtros aplicados no painel.

Uso pela interface:  st.download_button(..., data=gera_excel(tabela, por_funcao, meta))
Teste avulso:        python relatorio.py
"""
from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer,
                                Table, TableStyle)

LARANJA = "FF6A00"
ESCURO = "1F2937"


def _brl(v, casas=2):
    if v is None or pd.isna(v):
        return ""
    s = f"{abs(float(v)):,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"-R$ {s}" if v < 0 else f"R$ {s}"


def _pct(v):
    if v is None or pd.isna(v):
        return "—"
    return f"{v:+.1f}%".replace(".", ",")


def _texto_filtros(meta):
    funcoes = meta.get("funcoes") or []
    linhas = [
        ("Funções", ", ".join(funcoes) if funcoes else "todas as 25 funções"),
        ("Busca na ação", meta.get("termo") or "—"),
        ("Ordenação", meta.get("ordem") or "—"),
        ("2026", "Valor SUM + Dotação Autorizada onde faltava"
                 if meta.get("complemento", True) else "apenas Valor SUM (sem complemento)"),
        ("Gerado em", meta.get("gerado") or datetime.now().strftime("%d/%m/%Y %H:%M")),
    ]
    return linhas


# ------------------------------------------------------------------ EXCEL
def gera_excel(tabela: pd.DataFrame, por_funcao: pd.DataFrame, meta: dict) -> bytes:
    """tabela: acao, v2026, v2027, dif, dif_pct, situacao | por_funcao: funcao, v2026, v2027, dif."""
    wb = Workbook()
    fino = Side(style="thin", color="D0D5DD")
    borda = Border(left=fino, right=fino, top=fino, bottom=fino)

    # ---------------- Resumo
    ws = wb.active
    ws.title = "Resumo"
    ws["A1"] = "PLOA 2027 x 2026 — relatório de ações por função"
    ws["A1"].font = Font(size=15, bold=True, color=ESCURO)
    ws["A2"] = "Anexo V (PDF oficial) para 2027 · recibos de 2026 pela base da planilha"
    ws["A2"].font = Font(size=9, italic=True, color="666666")

    linha = 4
    for rotulo, valor in _texto_filtros(meta):
        ws.cell(row=linha, column=1, value=rotulo).font = Font(bold=True)
        ws.cell(row=linha, column=2, value=valor)
        linha += 1

    linha += 1
    totais = [
        ("2026 (valor/dotação)", float(tabela["v2026"].sum())),
        ("2027 (proposta)", float(tabela["v2027"].sum())),
        ("Diferença", float(tabela["dif"].sum())),
    ]
    base = totais[0][1]
    ws.cell(row=linha, column=1, value="Totais do recorte").font = Font(bold=True, size=12)
    linha += 1
    cab = ["item", "valor", "variação %"]
    for c, titulo in enumerate(cab, start=1):
        cel = ws.cell(row=linha, column=c, value=titulo)
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor=ESCURO)
    linha += 1
    for rotulo, v in totais:
        ws.cell(row=linha, column=1, value=rotulo)
        cel = ws.cell(row=linha, column=2, value=v)
        cel.number_format = 'R$ #,##0.00'
        if rotulo == "Diferença":
            ws.cell(row=linha, column=3, value=(v / base) if base else None).number_format = "0.0%"
        linha += 1
    ws.cell(row=linha + 1, column=1, value="Ações no recorte").font = Font(bold=True)
    ws.cell(row=linha + 1, column=2, value=int(len(tabela)))
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 42

    # ---------------- Ações (numerico, para manipular)
    wa = wb.create_sheet("Ações")
    cols = ["Ação", "2026", "2027", "Diferença R$", "Dif. %", "Situação"]
    wa.append(cols)
    for c in range(1, len(cols) + 1):
        cel = wa.cell(row=1, column=c)
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor=ESCURO)
        cel.alignment = Alignment(horizontal="center")
    for r in tabela.itertuples(index=False):
        wa.append([r.acao, float(r.v2026), float(r.v2027), float(r.dif),
                   (None if pd.isna(r.dif_pct) else float(r.dif_pct) / 100), r.situacao])
    for row in wa.iter_rows(min_row=2, max_row=wa.max_row, min_col=2, max_col=4):
        for cel in row:
            cel.number_format = 'R$ #,##0.00'
    for row in wa.iter_rows(min_row=2, max_row=wa.max_row, min_col=5, max_col=5):
        for cel in row:
            cel.number_format = "0.0%"
    for i, largura in enumerate([64, 18, 18, 18, 10, 22], start=1):
        wa.column_dimensions[get_column_letter(i)].width = largura
    wa.freeze_panes = "A2"
    wa.auto_filter.ref = f"A1:F{wa.max_row}"

    # ---------------- Por função + grafico
    wf = wb.create_sheet("Por função")
    wf.append(["Função", "2026", "2027", "Diferença R$", "variação %"])
    for c in range(1, 6):
        cel = wf.cell(row=1, column=c)
        cel.font = Font(bold=True, color="FFFFFF")
        cel.fill = PatternFill("solid", fgColor=ESCURO)
    for r in por_funcao.itertuples(index=False):
        wf.append([r.funcao, float(r.v2026), float(r.v2027), float(r.dif),
                   (None if not r.v2026 else float(r.dif) / float(r.v2026))])
    for row in wf.iter_rows(min_row=2, max_row=wf.max_row, min_col=2, max_col=4):
        for cel in row:
            cel.number_format = 'R$ #,##0.00'
    for row in wf.iter_rows(min_row=2, max_row=wf.max_row, min_col=5, max_col=5):
        for cel in row:
            cel.number_format = "0.0%"
    for i, largura in enumerate([52, 18, 18, 18, 12], start=1):
        wf.column_dimensions[get_column_letter(i)].width = largura

    grafico = BarChart()
    grafico.type = "bar"
    grafico.title = "2026 x 2027 por função (top 10)"
    grafico.height, grafico.width = 9, 16
    n = min(len(por_funcao), 10) + 1
    dados = Reference(wf, min_col=2, max_col=3, min_row=1, max_row=n)
    categorias = Reference(wf, min_col=1, min_row=2, max_row=n)
    grafico.add_data(dados, titles_from_data=True)
    grafico.set_categories(categorias)
    wf.add_chart(grafico, "G7")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------------ PDF
def gera_pdf(tabela: pd.DataFrame, por_funcao: pd.DataFrame, meta: dict, top=None) -> bytes:
    """top=None imprime TODAS as ações do recorte, na ordem em que vieram do painel."""
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4),
                            leftMargin=1.4 * cm, rightMargin=1.4 * cm,
                            topMargin=1.2 * cm, bottomMargin=1.5 * cm,
                            title="PLOA 2027 x 2026 — ações por função")
    estilos = getSampleStyleSheet()
    titulo = ParagraphStyle("titulo", parent=estilos["Title"], fontSize=17,
                            textColor=colors.HexColor("#" + ESCURO), alignment=0, spaceAfter=2)
    sub = ParagraphStyle("sub", parent=estilos["Normal"], fontSize=8.5,
                         textColor=colors.HexColor("#666666"), spaceAfter=10)
    h2 = ParagraphStyle("h2", parent=estilos["Heading2"], fontSize=11.5,
                        textColor=colors.HexColor("#" + LARANJA), spaceBefore=10, spaceAfter=4)
    normal = ParagraphStyle("normal", parent=estilos["Normal"], fontSize=8.5)

    partes = [
        Paragraph("PLOA 2027 x 2026 — ações por função", titulo),
        Paragraph("Fonte oficial: Anexo V (PDF) para 2027 · base da planilha para 2026", sub),
    ]

    filtros = _texto_filtros(meta)
    t_filtros = Table([[Paragraph(f"<b>{r}</b>", normal), Paragraph(str(v), normal)] for r, v in filtros],
                      colWidths=[4.6 * cm, 21 * cm])
    t_filtros.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ("LINEBELOW", (0, 0), (-1, -2), 0.25, colors.HexColor("#E4E7EC")),
    ]))
    partes += [t_filtros, Spacer(1, 8)]

    t26, t27 = float(tabela["v2026"].sum()), float(tabela["v2027"].sum())
    dif = t27 - t26
    kpis = [["2026", "2027 (proposta)", "Diferença", "Variação", "Ações"],
            [_brl(t26), _brl(t27), _brl(dif), _pct((dif / t26 * 100) if t26 else None), str(len(tabela))]]
    t_kpi = Table(kpis, colWidths=[5.4 * cm, 5.4 * cm, 5.4 * cm, 4 * cm, 4.6 * cm], rowHeights=[0.6 * cm, 0.85 * cm])
    t_kpi.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + ESCURO)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#" + LARANJA)),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#F3F4F6")),
        ("FONTNAME", (0, 0), (-1, 1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("FONTSIZE", (0, 1), (-1, 1), 11),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#D0D5DD")),
    ]))
    partes += [t_kpi]

    # tabela de acoes — todas do recorte, na ordem escolhida no painel
    mov = tabela if top is None else tabela.head(top)
    dados = [["Ação", "2026", "2027", "Diferença", "Dif. %"]]
    for r in mov.itertuples(index=False):
        nome = r.acao if len(r.acao) <= 62 else r.acao[:59] + "..."
        dados.append([Paragraph(nome, normal), _brl(r.v2026), _brl(r.v2027), _brl(r.dif), _pct(r.dif_pct)])
    t_acoes = Table(dados, colWidths=[13.4 * cm, 3.6 * cm, 3.6 * cm, 3.6 * cm, 2.4 * cm], repeatRows=1)
    t_acoes.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + ESCURO)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F8FA")]),
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D5DD")),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    titulo_tabela = ("Todas as ações do recorte" if top is None
                     else f"As {len(mov)} maiores diferenças do recorte")
    partes += [Paragraph(f"{titulo_tabela} ({len(mov)} linhas)", h2), t_acoes]

    # por funcao
    if por_funcao is not None and len(por_funcao):
        partes.append(PageBreak())
        partes.append(Paragraph("Por função", h2))
        df = [["Função", "2026", "2027", "Diferença", "Var. %"]]
        for r in por_funcao.itertuples(index=False):
            var = (float(r.dif) / float(r.v2026) * 100) if float(r.v2026) else None
            df.append([r.funcao.strip(), _brl(r.v2026), _brl(r.v2027), _brl(r.dif), _pct(var)])
        t_f = Table(df, colWidths=[12 * cm, 4 * cm, 4 * cm, 4 * cm, 2.6 * cm], repeatRows=1)
        t_f.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + ESCURO)),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7.5),
            ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7F8FA")]),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#D0D5DD")),
            ("TOPPADDING", (0, 0), (-1, -1), 2),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
        ]))
        partes.append(t_f)

    partes += [
        Spacer(1, 10),
        Paragraph("Regra de valor: Valor SUM; onde o valor de 2026 é vazio/zero entra a Dotação "
                  "Autorizada SUM. 2027 = Anexo V oficial (PDF). Em 11 UOs o PDF não detalha o "
                  "total do programa e vale a base anterior.", sub),
    ]

    largura, _altura = landscape(A4)

    def _rodape(canvas, documento):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor("#667085"))
        canvas.drawString(1.4 * cm, 0.75 * cm,
                          "PLOA 2027 x 2026 · Anexo V oficial (PDF) para 2027 · base da planilha para 2026")
        canvas.drawRightString(largura - 1.4 * cm, 0.75 * cm, f"página {documento.page}")
        canvas.restoreState()

    doc.build(partes, onFirstPage=_rodape, onLaterPages=_rodape)
    return buf.getvalue()


# ------------------------------------------------------------------ teste avulso
if __name__ == "__main__":
    from pathlib import Path

    base = pd.read_csv(Path(__file__).with_name("PLOA2027_Base_Dados_v2.csv"),
                       sep=";", encoding="utf-8-sig")
    base["FUN.DESC"] = base["FUN.DESC"].str.strip()
    base["ACAO.DESC"] = base["ACAO.DESC"].str.strip()
    base["Valor SUM"] = pd.to_numeric(base["Valor SUM"])
    d = base[base["Exercício"] == 2027].copy()
    t = d.groupby("ACAO.DESC")["Valor SUM"].sum().to_frame("v2027")
    t["v2026"] = 0.0
    t["dif"] = t["v2027"] - t["v2026"]
    t["dif_pct"] = None
    t["situacao"] = ""
    t = t.reset_index().rename(columns={"ACAO.DESC": "acao"}).head(60)
    f = (d.groupby("FUN.DESC").agg(v2026=("Valor SUM", "sum"), v2027=("Valor SUM", "sum"))
         .reset_index().rename(columns={"FUN.DESC": "funcao"}))
    f["dif"] = f["v2027"] - f["v2026"]
    meta = {"funcoes": ["SAÚDE"], "termo": "", "ordem": "Diferença", "complemento": True,
            "gerado": datetime.now().strftime("%d/%m/%Y %H:%M")}
    Path("_teste_relatorio.xlsx").write_bytes(gera_excel(t, f, meta))
    Path("_teste_relatorio.pdf").write_bytes(gera_pdf(t, f, meta))
    print("ok:", Path("_teste_relatorio.xlsx").stat().st_size, "bytes xlsx |",
          Path("_teste_relatorio.pdf").stat().st_size, "bytes pdf")
