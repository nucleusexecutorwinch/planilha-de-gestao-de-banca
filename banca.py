"""Metricas de gestao de banca: calculo em Python e planilha .xlsx com formulas.

Os dois caminhos usam as mesmas regras. Os testes recalculam as formulas da
planilha e comparam com o calculo em Python.
"""
import csv
from datetime import date

CAMPOS = ["data", "evento", "mercado", "odd", "stake", "resultado", "prob_estimada"]
PRIMEIRA = 2      # primeira linha de dados na aba Apostas
ULTIMA = 501      # 500 apostas cabem na planilha


def ler_csv(caminho):
    """Le o CSV de apostas. resultado: G (ganhou), P (perdeu), A (anulada) ou vazio."""
    linhas = []
    with open(caminho, newline="", encoding="utf-8") as f:
        for r in csv.DictReader(f):
            if not any((v or "").strip() for v in r.values()):
                continue
            res = (r.get("resultado") or "").strip().upper()
            if res not in ("G", "P", "A", ""):
                raise ValueError(f"resultado invalido: {res!r} (use G, P ou A)")
            prob = (r.get("prob_estimada") or "").strip()
            linhas.append({
                "data": (r.get("data") or "").strip(),
                "evento": (r.get("evento") or "").strip(),
                "mercado": (r.get("mercado") or "").strip(),
                "odd": float(r["odd"]),
                "stake": float(r["stake"]),
                "resultado": res,
                "prob_estimada": float(prob) if prob else None,
            })
    return linhas


def metricas(linhas, banca_inicial):
    """Resumo calculado em Python, igual ao da aba Resumo."""
    lucro = 0.0
    apostado = 0.0
    liquidadas = vitorias = 0
    soma_odds = 0.0
    esperadas = 0.0
    ev_estimado = 0.0
    banca = banca_inicial
    pico = banca_inicial
    max_dd = 0.0
    pior_seq = seq = 0
    for a in linhas:
        res = a["resultado"]
        if res == "":
            continue
        if res == "G":
            lucro_ap = a["stake"] * (a["odd"] - 1)
        elif res == "P":
            lucro_ap = -a["stake"]
        else:
            lucro_ap = 0.0
        if res in ("G", "P"):
            liquidadas += 1
            apostado += a["stake"]
            soma_odds += a["odd"]
            esperadas += 1 / a["odd"]
            if res == "G":
                vitorias += 1
            if a["prob_estimada"] is not None:
                ev_estimado += a["stake"] * (a["prob_estimada"] / 100 * a["odd"] - 1)
        lucro += lucro_ap
        banca += lucro_ap
        pico = max(pico, banca)
        max_dd = max(max_dd, (pico - banca) / pico)
        if res == "P":
            seq += 1
            pior_seq = max(pior_seq, seq)
        elif res == "G":
            seq = 0
    return {
        "apostas_liquidadas": liquidadas,
        "vitorias": vitorias,
        "taxa_acerto": vitorias / liquidadas if liquidadas else 0.0,
        "total_apostado": apostado,
        "lucro": lucro,
        "banca_atual": banca_inicial + lucro,
        "roi_banca": lucro / banca_inicial if banca_inicial else 0.0,
        "yield": lucro / apostado if apostado else 0.0,
        "odd_media": soma_odds / liquidadas if liquidadas else 0.0,
        "vitorias_esperadas": esperadas,
        "max_drawdown": max_dd,
        "pior_sequencia_derrotas": pior_seq,
        "ev_estimado": ev_estimado,
    }


def perda_esperada(odds, stake=100.0):
    """Margem do mercado e perda esperada por `stake` apostado.

    Suposicao: a probabilidade justa de cada resultado e a probabilidade
    implicita (1/odd) dividida pela soma, ou seja, a margem sai de todos os
    resultados na mesma proporcao. Com isso o retorno esperado de qualquer
    aposta do mercado e 1/soma - 1.
    """
    soma = sum(1 / o for o in odds)
    return {"soma_implicitas": soma, "margem": soma - 1, "perda_esperada": stake * (1 / soma - 1)}


# ---------------------------------------------------------------- planilha

def construir_planilha(linhas=None, banca_inicial=1000.0):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    cab_fill = PatternFill("solid", fgColor="0F3D2E")
    cab_font = Font(bold=True, color="FFFFFF")
    entrada = Font(color="0000FF")
    calc_fill = PatternFill("solid", fgColor="F1F5F2")

    wb = Workbook()
    ap = wb.active
    ap.title = "Apostas"
    cab = ["Data", "Evento", "Mercado", "Odd (decimal)", "Stake (R$)", "Resultado (G/P/A)",
           "Prob. estimada (%)", "Liquidada", "Lucro (R$)", "Stake liquidada", "Banca depois",
           "Pico da banca", "Queda desde o pico", "Prob. implicita", "EV pela sua estimativa",
           "Derrotas seguidas"]
    ap.append(cab)
    for c in ap[1]:
        c.fill, c.font = cab_fill, cab_font
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ap.row_dimensions[1].height = 32

    linhas = linhas or []
    for i in range(PRIMEIRA, ULTIMA + 1):
        a = linhas[i - PRIMEIRA] if i - PRIMEIRA < len(linhas) else None
        if a:
            try:
                ap.cell(i, 1, date.fromisoformat(a["data"])).number_format = "dd/mm/yyyy"
            except ValueError:
                ap.cell(i, 1, a["data"] or None)
            ap.cell(i, 2, a["evento"] or None)
            ap.cell(i, 3, a["mercado"] or None)
            ap.cell(i, 4, a["odd"])
            ap.cell(i, 5, a["stake"])
            ap.cell(i, 6, a["resultado"] or None)
            ap.cell(i, 7, a["prob_estimada"])
        r = i
        f = {
            8: f'=IF(OR(F{r}="G",F{r}="P"),1,0)',
            9: f'=IF(F{r}="G",E{r}*(D{r}-1),IF(F{r}="P",-E{r},0))',
            10: f"=IF(H{r}=1,E{r},0)",
            11: f'=IF(F{r}="","",Resumo!$B$3+SUM(I${PRIMEIRA}:I{r}))',
            12: f'=IF(K{r}="","",MAX(Resumo!$B$3,MAX(K${PRIMEIRA}:K{r})))',
            13: f'=IF(K{r}="","",(L{r}-K{r})/L{r})',
            14: f"=IF(H{r}=1,1/D{r},0)",
            15: f'=IF(AND(H{r}=1,G{r}<>""),E{r}*(G{r}/100*D{r}-1),0)',
        }
        if r == PRIMEIRA:
            f[16] = f'=IF(F{r}="P",1,0)'
        else:
            f[16] = f'=IF(F{r}="P",P{r-1}+1,IF(F{r}="G",0,P{r-1}))'
        for col, formula in f.items():
            c = ap.cell(i, col, formula)
            c.fill = calc_fill
        for col in (1, 2, 3, 4, 5, 6, 7):
            ap.cell(i, col).font = entrada
        ap.cell(i, 4).number_format = "0.00"
        for col in (5, 9, 10, 11, 12, 15):
            ap.cell(i, col).number_format = "#,##0.00"
        ap.cell(i, 13).number_format = "0.00%"
        ap.cell(i, 14).number_format = "0.00%"
    dv = DataValidation(type="list", formula1='"G,P,A"', allow_blank=True)
    dv.error = "Use G (ganhou), P (perdeu) ou A (anulada)."
    ap.add_data_validation(dv)
    dv.add(f"F{PRIMEIRA}:F{ULTIMA}")
    ap.freeze_panes = "A2"
    for col, w in zip("ABCDEFGHIJKLMNOP", [11, 24, 22, 10, 11, 12, 12, 10, 12, 12, 13, 13, 12, 11, 14, 11]):
        ap.column_dimensions[col].width = w

    rs = wb.create_sheet("Resumo")
    rng = lambda c: f"Apostas!{c}${PRIMEIRA}:{c}${ULTIMA}"
    rs["A1"], rs["B1"] = "Resumo da banca", None
    rs["A1"].font = Font(bold=True, size=14)
    itens = [
        ("Banca inicial (R$)", banca_inicial, "#,##0.00"),                                      # B3
        ("Apostas liquidadas", f"=SUM({rng('H')})", "0"),                                       # B4
        ("Vitorias", f'=COUNTIF({rng("F")},"G")', "0"),                                        # B5
        ("Taxa de acerto", "=IF(B4=0,0,B5/B4)", "0.00%"),                                        # B6
        ("Total apostado (R$)", f"=SUM({rng('J')})", "#,##0.00"),                               # B7
        ("Lucro ou prejuizo (R$)", f"=SUM({rng('I')})", "#,##0.00"),                            # B8
        ("Banca atual (R$)", "=B3+B8", "#,##0.00"),                                             # B9
        ("ROI da banca (lucro / banca inicial)", "=IF(B3=0,0,B8/B3)", "0.00%"),                 # B10
        ("Yield (lucro / total apostado)", "=IF(B7=0,0,B8/B7)", "0.00%"),                       # B11
        ("Odd media", f"=IF(B4=0,0,SUMIF({rng('H')},1,{rng('D')})/B4)", "0.00"),               # B12
        ("Maior queda desde o pico (drawdown)", f"=MAX({rng('M')})", "0.00%"),                  # B13
        ("Maior sequencia de derrotas", f"=MAX({rng('P')})", "0"),                              # B14
        ("Vitorias esperadas pelas odds (soma de 1/odd)", f"=SUM({rng('N')})", "0.00"),         # B15
        ("Vitorias reais menos esperadas", "=B5-B15", "0.00"),                                  # B16
        ("Lucro esperado pela sua probabilidade estimada (R$)", f"=SUM({rng('O')})", "#,##0.00"),  # B17
        ("Lucro real menos esperado (R$)", "=B8-B17", "#,##0.00"),                              # B18
    ]
    for k, (nome, val, fmt) in enumerate(itens):
        r = 3 + k
        rs.cell(r, 1, nome)
        c = rs.cell(r, 2, val)
        c.number_format = fmt
        if r == 3:
            c.font = entrada
    rs["A3"].font = Font(bold=True)
    rs["A21"] = ("Azul = voce preenche. Fundo cinza na aba Apostas = formula. "
                 "As odds ja trazem a margem da casa: a soma de 1/odd de mercados completos passa de 1. "
                 "Registrar apostas mostra o que aconteceu, nao muda o resultado esperado.")
    rs["A21"].alignment = Alignment(wrap_text=True, vertical="top")
    rs.merge_cells("A21:B24")
    rs.column_dimensions["A"].width = 52
    rs.column_dimensions["B"].width = 16

    mg = wb.create_sheet("Margem do mercado")
    mg["A1"] = "Margem embutida nas odds de um mercado completo"
    mg["A1"].font = Font(bold=True, size=14)
    mg["A3"], mg["A4"], mg["A5"] = "Odd do resultado 1", "Odd do resultado 2", "Odd do resultado 3 (deixe vazio se houver so dois)"
    for r, v in zip((3, 4, 5), (2.00, 3.50, 3.80)):
        mg.cell(r, 2, v).font = entrada
        mg.cell(r, 2).number_format = "0.00"
    mg["A7"], mg["B7"] = "Soma das probabilidades implicitas", '=1/B3+1/B4+IF(B5="",0,1/B5)'
    mg["A8"], mg["B8"] = "Margem do mercado", "=B7-1"
    mg["A9"], mg["B9"] = "Retorno esperado por R$ 1 apostado", "=1/B7-1"
    mg["A10"], mg["B10"] = "Perda esperada por R$ 100 apostados", "=100*(1/B7-1)"
    mg["B7"].number_format = "0.0000"
    mg["B8"].number_format = "0.00%"
    mg["B9"].number_format = "0.0000"
    mg["B10"].number_format = "#,##0.00"
    mg["A12"] = ("Suposicao: a margem se distribui igualmente entre os resultados, "
                 "entao qualquer aposta do mercado tem o mesmo retorno esperado.")
    mg["A12"].alignment = Alignment(wrap_text=True, vertical="top")
    mg.merge_cells("A12:B14")
    mg.column_dimensions["A"].width = 52
    mg.column_dimensions["B"].width = 14

    lm = wb.create_sheet("Como preencher")
    texto = [
        "Como preencher",
        "1. Em Resumo, escreva a banca inicial (celula azul B3).",
        "2. Em Apostas, uma linha por aposta: data, evento, mercado, odd decimal e stake em reais.",
        "3. Resultado: G se ganhou, P se perdeu, A se foi anulada (a stake volta e a aposta nao conta).",
        "4. Deixe o resultado vazio enquanto a aposta estiver aberta. Ela fica fora das contas.",
        "5. Prob. estimada (%) e opcional. Se preencher, o Resumo compara o lucro real com o esperado por ela.",
        "6. A planilha comporta 500 apostas. Para mais, copie as formulas da ultima linha para baixo.",
        "",
        "Apostas so para maiores de 18 anos. A planilha organiza registros e nao torna ninguem lucrativo.",
    ]
    for i, t in enumerate(texto, 1):
        lm.cell(i, 1, t)
    lm["A1"].font = Font(bold=True, size=14)
    lm.column_dimensions["A"].width = 110
    wb.move_sheet("Resumo", offset=-1)
    wb.active = 0
    wb.properties.creator = "planilha-de-gestao-de-banca"
    wb.properties.created = wb.properties.modified = __import__("datetime").datetime(2026, 12, 25)
    return wb


def formatar_resumo(m):
    return (
        f"Apostas liquidadas: {m['apostas_liquidadas']}\n"
        f"Vitorias: {m['vitorias']} (taxa de acerto {m['taxa_acerto']:.2%})\n"
        f"Total apostado: R$ {m['total_apostado']:.2f}\n"
        f"Lucro: R$ {m['lucro']:.2f}   Banca atual: R$ {m['banca_atual']:.2f}\n"
        f"ROI da banca: {m['roi_banca']:.2%}   Yield: {m['yield']:.2%}\n"
        f"Odd media: {m['odd_media']:.2f}\n"
        f"Maior queda desde o pico: {m['max_drawdown']:.2%}\n"
        f"Maior sequencia de derrotas: {m['pior_sequencia_derrotas']}\n"
        f"Vitorias esperadas pelas odds: {m['vitorias_esperadas']:.2f} (reais: {m['vitorias']})\n"
        f"Lucro esperado pela sua estimativa: R$ {m['ev_estimado']:.2f}"
    )
