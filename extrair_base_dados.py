"""Extrai a aba "Base Dados" de PLOA.2027x2026.xlsx para CSV sem NENHUMA
transformacao: o valor de cada celula e gravado exatamente como esta na planilha.

Regras (deliberadamente minimas):
- Texto: copiado byte a byte (espacos de preenchimento do inicio/fim preservados,
  acentos preservados).
- Numero inteiro (2027.0, 1101.0): gravado como inteiro (2027, 1101) -- e o mesmo
  que a celula mostra na tela; nao existe "2027.0" dentro do Excel.
- Numero com casas decimais: gravado com a precisao total armazenada (repr), sem
  arredondar. Celulas de SUM trazem ruido de ponto flutuante (ex.
  18776.670000000002) que e o valor real gravado no arquivo.
- Celula vazia: campo vazio.
- Separador ';' + UTF-8 com BOM, para abrir com duplo clique no Excel pt-BR.

Leitura: pd.read_csv('PLOA2027_Base_Dados.csv', sep=';', encoding='utf-8-sig",
                    dtype=str, keep_default_na=False)
"""
import csv
import sys
from pathlib import Path

import openpyxl

XLSX = Path(__file__).with_name("PLOA.2027x2026.xlsx")
OUT = Path(__file__).with_name("PLOA2027_Base_Dados.csv")
ABA = "Base Dados"


def texto(v):
    """Valor da celula como texto, sem normalizar nada."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "VERDADEIRO" if v else "FALSO"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v)


def main():
    wb = openpyxl.load_workbook(XLSX, read_only=True, data_only=True)
    if ABA not in wb.sheetnames:
        sys.exit(f"aba {ABA!r} nao encontrada: {wb.sheetnames}")
    ws = wb[ABA]

    it = ws.iter_rows(values_only=True)
    header = list(next(it))
    # colunas realmente usadas (a aba tem A..Z, mas o final e vazio)
    ncols = max(i for i, h in enumerate(header) if h not in (None, "")) + 1
    header = header[:ncols]

    n = 0
    with OUT.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";", quoting=csv.QUOTE_MINIMAL)
        w.writerow([texto(h) for h in header])
        for row in it:
            row = list(row[:ncols]) + [None] * (ncols - len(row))
            w.writerow([texto(v) for v in row])
            n += 1

    print(f"{OUT.name}: {n} linhas de dados, {ncols} colunas, "
          f"{OUT.stat().st_size / 1024:.0f} KB")
    print("colunas:", header)


if __name__ == "__main__":
    main()
