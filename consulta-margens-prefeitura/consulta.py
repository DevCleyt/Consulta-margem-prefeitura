"""Demonstração local de consulta de margem consignável."""
import argparse
import csv
import sqlite3
from contextlib import closing
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook

# Valores em centavos. Os identificadores existem apenas nesta demonstração.
RESULTADOS = {"DEMO-001": (12500, 4800, 3200), "DEMO-002": (0, 3500, 1800)}
CABECALHO = ("Identificador fictício", "Margem normal (R$)", "Margem crédito (R$)",
             "Margem benefícios (R$)", "Status")


def executar(modo, limite, destino):
    exemplo = Path(__file__).with_name("exemplo.csv")
    with exemplo.open(encoding="utf-8", newline="") as arquivo:
        leitores = csv.DictReader(arquivo)
        identificadores = list(dict.fromkeys(linha["identificador"] for linha in leitores))

    destino.mkdir(parents=True, exist_ok=True)
    with closing(sqlite3.connect(destino / "consultas.sqlite3")) as banco:
        with banco:
            banco.execute("""CREATE TABLE IF NOT EXISTS consultas (
                identificador TEXT PRIMARY KEY,
                normal INTEGER,
                credito INTEGER,
                beneficios INTEGER,
                status TEXT NOT NULL
            )""")
            anteriores = dict(banco.execute("SELECT identificador, status FROM consultas"))
            if modo == "novas":
                identificadores = [item for item in identificadores if item not in anteriores]
            elif modo == "falhas":
                identificadores = [item for item in identificadores
                                  if anteriores.get(item) == "Falha simulada"]

            lote = identificadores[:limite]
            for item in lote:
                valores = RESULTADOS.get(item)
                status = "Concluído" if valores is not None else "Falha simulada"
                banco.execute(
                    """INSERT INTO consultas VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(identificador) DO UPDATE SET normal=excluded.normal,
                    credito=excluded.credito, beneficios=excluded.beneficios, status=excluded.status""",
                    (item, *(valores or (None, None, None)), status),
                )

        planilha = Workbook()
        aba = planilha.active
        aba.title = "Consultas simuladas"
        aba.append(CABECALHO)
        aba.freeze_panes = "B2"
        for identificador, normal, credito, beneficios, status in banco.execute(
            "SELECT * FROM consultas ORDER BY identificador"
        ):
            margens = [None if valor is None else Decimal(valor) / 100
                       for valor in (normal, credito, beneficios)]
            aba.append([identificador, *margens, status])
            for celula in aba[aba.max_row][1:4]:
                celula.number_format = "0.00"
        aba.auto_filter.ref = aba.dimensions
        for coluna in "ABCDE":
            aba.column_dimensions[coluna].width = 26

        temporario = destino / "consultas.tmp.xlsx"
        try:
            planilha.save(temporario)
            temporario.replace(destino / "consultas.xlsx")
        finally:
            temporario.unlink(missing_ok=True)
    return len(lote)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--modo", choices=("novas", "falhas", "todas"), default="novas")
    parser.add_argument("--limite", type=int, default=100)
    parser.add_argument("--saida", type=Path, default=Path("saida"))
    args = parser.parse_args()
    if args.limite < 1:
        parser.error("--limite deve ser maior que zero")
    print(f"Consultas processadas nesta execução: {executar(args.modo, args.limite, args.saida)}")
