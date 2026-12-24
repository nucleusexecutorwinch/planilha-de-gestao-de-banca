#!/usr/bin/env python3
"""Gera a planilha .xlsx com formulas.

    python3 gerar_planilha.py                        # planilha vazia
    python3 gerar_planilha.py --csv minhas.csv --banca 2000 -o minha.xlsx
"""
import argparse

import banca


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--csv", help="CSV de apostas para preencher a planilha")
    p.add_argument("--banca", type=float, default=1000.0, help="banca inicial em R$ (padrao 1000)")
    p.add_argument("-o", "--saida", default="planilha-gestao-de-banca.xlsx")
    a = p.parse_args()
    linhas = banca.ler_csv(a.csv) if a.csv else []
    if len(linhas) > banca.ULTIMA - banca.PRIMEIRA + 1:
        raise SystemExit("A planilha comporta 500 apostas.")
    banca.construir_planilha(linhas, a.banca).save(a.saida)
    print(f"{a.saida}: {len(linhas)} apostas, banca inicial R$ {a.banca:.2f}")


if __name__ == "__main__":
    main()
