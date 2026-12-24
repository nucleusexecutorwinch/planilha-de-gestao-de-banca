#!/usr/bin/env python3
"""Imprime o resumo de um CSV de apostas, sem abrir a planilha.

    python3 calcular.py exemplos/exemplo-apostas.csv --banca 1000
"""
import argparse

import banca


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("csv")
    p.add_argument("--banca", type=float, default=1000.0)
    a = p.parse_args()
    print(banca.formatar_resumo(banca.metricas(banca.ler_csv(a.csv), a.banca)))


if __name__ == "__main__":
    main()
