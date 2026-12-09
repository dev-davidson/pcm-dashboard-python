"""
Dashboard de PCM com Python
===========================
Lê uma base de ordens de manutenção (aba "HH") e gera o arquivo
PCM_Dashboard.xlsx com os principais indicadores de PCM.

Uso:
    python pcm_dashboard.py

Por padrão lê "exemplo_base_oms.xlsx" (base fictícia de exemplo).
Para usar com a sua base real, troque ARQUIVO para "Pasta2.xlsx"
ou passe o nome do arquivo como argumento:
    python pcm_dashboard.py Pasta2.xlsx
"""

import sys

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ==========================================
# CONFIGURAÇÕES
# ==========================================

ARQUIVO = sys.argv[1] if len(sys.argv) > 1 else "exemplo_base_oms.xlsx"
CAPACIDADE_SEMANAL = 200

# ==========================================
# LEITURA DA BASE
# ==========================================

df = pd.read_excel(
    ARQUIVO,
    sheet_name="HH"
)

# ==========================================
# INDICADOR 03
# STATUS DAS OMS
# ==========================================

total_oms = len(df)

status = (
    df["Status O.M"]
    .value_counts()
)

status_perc = (
    df["Status O.M"]
    .value_counts(normalize=True)
    .mul(100)
    .round(2)
)

# ==========================================
# INDICADOR 16
# BACKLOG
# ==========================================

abertas = df[
    df["Status O.M"] != "Finalizada"
]

backlog_qtd = len(abertas)

backlog_hh = (
    abertas["HXH Total Prev."]
    .sum()
)

# ==========================================
# INDICADOR 17
# BACKLOG SEMANAS
# ==========================================

backlog_semanas = (
    backlog_hh /
    CAPACIDADE_SEMANAL
)

# ==========================================
# INDICADOR 10
# HH PREVISTO X REAL
# ==========================================

hh_prev = (
    df["HXH Total Prev."]
    .sum()
)

hh_real = (
    df["HXH Total Real"]
    .sum()
)

desvio_hh = (
    hh_real - hh_prev
)

# ==========================================
# INDICADOR 11
# EFICIÊNCIA
# ==========================================

eficiencia = (
    hh_prev / hh_real * 100
    if hh_real > 0
    else 0
)

cumprimento = (
    hh_real / hh_prev * 100
    if hh_prev > 0
    else 0
)

# ==========================================
# EXCEL
# ==========================================

wb = Workbook()

ws = wb.active

ws.title = "Dashboard PCM"

# ==========================================
# CORES
# ==========================================

AZUL = PatternFill(
    "solid",
    fgColor="1A365D"
)

VERDE = PatternFill(
    "solid",
    fgColor="38A169"
)

CINZA = PatternFill(
    "solid",
    fgColor="EDF2F7"
)

BRANCO = Font(
    color="FFFFFF",
    bold=True
)

TITULO = Font(
    bold=True,
    size=18
)

# ==========================================
# CABEÇALHO
# ==========================================

ws.merge_cells("A1:H2")

ws["A1"] = "PCM DASHBOARD EXECUTIVO"

ws["A1"].font = TITULO

ws["A1"].alignment = Alignment(
    horizontal="center"
)

# ==========================================
# KPI TOTAL OMS
# ==========================================

ws["A4"] = "TOTAL OMs"
ws["A5"] = total_oms

ws["A4"].fill = AZUL
ws["A4"].font = BRANCO

# ==========================================
# KPI BACKLOG
# ==========================================

ws["C4"] = "BACKLOG"

ws["C5"] = backlog_qtd

ws["C4"].fill = AZUL
ws["C4"].font = BRANCO

# ==========================================
# KPI HH PREV
# ==========================================

ws["E4"] = "HH PREVISTO"

ws["E5"] = round(hh_prev, 2)

ws["E4"].fill = AZUL
ws["E4"].font = BRANCO

# ==========================================
# KPI HH REAL
# ==========================================

ws["G4"] = "HH REAL"

ws["G5"] = round(hh_real, 2)

ws["G4"].fill = AZUL
ws["G4"].font = BRANCO

# ==========================================
# KPI EFICIÊNCIA
# ==========================================

ws["A8"] = "EFICIÊNCIA %"

ws["A9"] = round(
    eficiencia,
    2
)

ws["A8"].fill = VERDE
ws["A8"].font = BRANCO

# ==========================================
# KPI CUMPRIMENTO
# ==========================================

ws["C8"] = "CUMPRIMENTO %"

ws["C9"] = round(
    cumprimento,
    2
)

ws["C8"].fill = VERDE
ws["C8"].font = BRANCO

# ==========================================
# KPI BACKLOG SEMANAS
# ==========================================

ws["E8"] = "BACKLOG (SEM)"

ws["E9"] = round(
    backlog_semanas,
    2
)

ws["E8"].fill = VERDE
ws["E8"].font = BRANCO

# ==========================================
# STATUS DAS OMS
# ==========================================

linha = 13

ws[f"A{linha}"] = "STATUS DAS OMs"

ws[f"A{linha}"].fill = AZUL

ws[f"A{linha}"].font = BRANCO

linha += 1

for nome in status.index:

    ws[f"A{linha}"] = nome

    ws[f"B{linha}"] = int(
        status[nome]
    )

    ws[f"C{linha}"] = float(
        status_perc[nome]
    )

    linha += 1

# ==========================================
# LARGURAS
# ==========================================

for col in range(1, 15):

    ws.column_dimensions[
        get_column_letter(col)
    ].width = 20


# ==========================================
# INDICADOR 12
# CUMPRIMENTO DA PROGRAMAÇÃO
# ==========================================

validas = df.dropna(
    subset=[
        "Dt Manut.",
        "Primeiro Reporte"
    ]
).copy()

validas["Atraso_Inicio_Dias"] = (
    pd.to_datetime(
        validas["Primeiro Reporte"]
    )
    -
    pd.to_datetime(
        validas["Dt Manut."]
    )
).dt.days

no_prazo = (
    validas["Atraso_Inicio_Dias"]
    <= 0
).sum()

atrasadas = (
    validas["Atraso_Inicio_Dias"]
    > 0
).sum()

aderencia_prazo = (
    no_prazo /
    len(validas)
) * 100 if len(validas) > 0 else 0


# ==========================================
# INDICADOR 19
# TOP 15 OMs ATRASADAS
# ==========================================

atraso_df = validas.copy()

top15_atrasadas = (
    atraso_df[
        atraso_df["Atraso_Inicio_Dias"] > 0
    ]
    .sort_values(
        "Atraso_Inicio_Dias",
        ascending=False
    )
    .head(15)
)

# ==========================================
# INDICADOR 14
# TOP DESVIOS DE HH
# ==========================================

df["Desvio HH"] = (
    df["HXH Total Real"]
    -
    df["HXH Total Prev."]
)

top20_desvios = (
    df.sort_values(
        "Desvio HH",
        ascending=False
    )
    .head(20)
)

top20_hh = (
    df.sort_values(
        "HXH Total Real",
        ascending=False
    )
    .head(20)
)

# ==========================================
# INDICADOR 15
# HH POR DIA
# ==========================================

df["Dt Manut."] = pd.to_datetime(
    df["Dt Manut."],
    errors="coerce"
)

hh_dia = (
    df.groupby(
        "Dt Manut."
    )["HXH Total Real"]
    .sum()
)

media_hh_dia = hh_dia.mean()

dia_pico = hh_dia.idxmax()

hh_pico = hh_dia.max()

dia_menor = hh_dia.idxmin()

hh_menor = hh_dia.min()

# ==========================================
# PROGRAMAÇÃO
# ==========================================

ws["E13"] = "ADERÊNCIA"

ws["E14"] = round(
    aderencia_prazo,
    2
)

ws["F13"] = "NO PRAZO"

ws["F14"] = no_prazo

ws["G13"] = "ATRASADAS"

ws["G14"] = atrasadas

for celula in [
    "E13",
    "F13",
    "G13"
]:
    ws[celula].fill = AZUL
    ws[celula].font = BRANCO


# ==========================================
# HH POR DIA
# ==========================================

ws["J4"] = "MÉDIA HH/DIA"
ws["J5"] = round(
    media_hh_dia,
    2
)

ws["L4"] = "DIA DE PICO"
ws["L5"] = (
    dia_pico.strftime("%d/%m/%Y")
    if pd.notna(dia_pico)
    else ""
)

ws["N4"] = "HH PICO"
ws["N5"] = round(
    hh_pico,
    2
)

for celula in [
    "J4",
    "L4",
    "N4"
]:
    ws[celula].fill = AZUL
    ws[celula].font = BRANCO
    
    # ==========================================
# TOP 15 ATRASADAS
# ==========================================

linha = 30

ws[f"A{linha}"] = "TOP 15 OMs ATRASADAS"

ws[f"A{linha}"].fill = AZUL

ws[f"A{linha}"].font = BRANCO

linha += 1

cabecalho = [
    "O.M",
    "Descrição",
    "Plano",
    "Dias"
]

for col, valor in enumerate(
    cabecalho,
    start=1
):

    ws.cell(
        linha,
        col
    ).value = valor

linha += 1

for _, row in top15_atrasadas.iterrows():

    ws.cell(
        linha,
        1
    ).value = row["O.M"]

    ws.cell(
        linha,
        2
    ).value = row["Desc. Manutenção"]

    ws.cell(
        linha,
        3
    ).value = row["Plano"]

    ws.cell(
        linha,
        4
    ).value = row[
        "Atraso_Inicio_Dias"
    ]

    linha += 1


# ==========================================
# TOP 20 DESVIOS HH
# ==========================================

linha = 30

ws[f"H{linha}"] = "TOP 20 DESVIOS HH"

ws[f"H{linha}"].fill = AZUL

ws[f"H{linha}"].font = BRANCO

linha += 1

cab = [
    "O.M",
    "HH Real",
    "Desvio"
]

for i, txt in enumerate(
    cab,
    start=8
):

    ws.cell(
        linha,
        i
    ).value = txt

linha += 1

for _, row in (
    top20_desvios.head(20)
).iterrows():

    ws.cell(
        linha,
        8
    ).value = row["O.M"]

    ws.cell(
        linha,
        9
    ).value = round(
        row["HXH Total Real"],
        2
    )

    ws.cell(
        linha,
        10
    ).value = round(
        row["Desvio HH"],
        2
    )

    linha += 1
    
# ==========================================
# INDICADOR 20
# HH POR PLANO
# ==========================================

resumo_plano = (
    df.groupby("Plano")
    .agg(
        Qtd_OMs=("O.M", "count"),
        HH_Prev=("HXH Total Prev.", "sum"),
        HH_Real=("HXH Total Real", "sum")
    )
)

resumo_plano["Desvio"] = (
    resumo_plano["HH_Real"]
    - resumo_plano["HH_Prev"]
)

resumo_plano = (
    resumo_plano
    .sort_values(
        "HH_Real",
        ascending=False
    )
)

# ==========================================
# INDICADOR 21
# HH POR TIPO
# ==========================================

resumo_tipo = (
    df.groupby(
        "Desc. Tipo Manut."
    )
    .agg(
        Qtd=("O.M","count"),
        HH_Real=("HXH Total Real","sum"),
        HH_Prev=("HXH Total Prev.","sum")
    )
)

resumo_tipo["Percentual"] = (
    resumo_tipo["HH_Real"]
    /
    resumo_tipo["HH_Real"].sum()
) * 100

resumo_tipo = (
    resumo_tipo
    .sort_values(
        "HH_Real",
        ascending=False
    )
)

# ==========================================
# INDICADOR 22
# EQUIPES
# ==========================================

resumo_equipe = (
    df.groupby("Equipe")
    .agg(
        Qtd_OMs=("O.M","count"),
        HH_Total=("HXH Total Real","sum"),
        HH_Medio=("HXH Total Real","mean")
    )
)

resumo_equipe = (
    resumo_equipe
    .sort_values(
        "HH_Total",
        ascending=False
    )
)

# ==========================================
# PLANEJADORES
# ==========================================

resumo_planejador = (
    df.groupby(
        "Desc. Planejador"
    )
    .agg(
        Qtd_OMs=("O.M","count"),
        HH_Total=("HXH Total Real","sum"),
        HH_Medio=("HXH Total Real","mean")
    )
)

resumo_planejador = (
    resumo_planejador
    .sort_values(
        "HH_Total",
        ascending=False
    )
)

# ==========================================
# INDICADOR 23
# TOP 20 SERVIÇOS
# ==========================================

top_servicos = (
    df["Desc. Manutenção"]
    .value_counts()
    .head(20)
)

# ==========================================
# INDICADOR 24
# MTTR
# ==========================================

rep = (
    df.dropna(
        subset=[
            "Primeiro Reporte",
            "Ultimo Reporte"
        ]
    )
    .copy()
)

rep["Duracao_h"] = (
    pd.to_datetime(
        rep["Ultimo Reporte"]
    )
    -
    pd.to_datetime(
        rep["Primeiro Reporte"]
    )
).dt.total_seconds() / 3600

mttr = (
    rep[
        rep["Duracao_h"] > 0
    ]["Duracao_h"]
    .mean()
)

if pd.isna(mttr):
    mttr = 0

# ==========================================
# CARD MTTR
# ==========================================

ws["J8"] = "MTTR"

ws["J9"] = round(
    mttr,
    2
)

ws["J8"].fill = VERDE

ws["J8"].font = BRANCO

# ==========================================
# HH POR TIPO
# ==========================================

linha = 55

ws[f"A{linha}"] = "HH POR TIPO"

ws[f"A{linha}"].fill = AZUL

ws[f"A{linha}"].font = BRANCO

linha += 1

for tipo, row in (
    resumo_tipo.head(10)
    .iterrows()
):

    ws.cell(
        linha,
        1
    ).value = tipo

    ws.cell(
        linha,
        2
    ).value = round(
        row["HH_Real"],
        2
    )

    ws.cell(
        linha,
        3
    ).value = round(
        row["Percentual"],
        2
    )

    linha += 1
    
# ==========================================
# TOP PLANOS
# ==========================================

linha = 55

ws[f"F{linha}"] = "TOP PLANOS"

ws[f"F{linha}"].fill = AZUL

ws[f"F{linha}"].font = BRANCO

linha += 1

for plano, row in (
    resumo_plano.head(10)
    .iterrows()
):

    ws.cell(
        linha,
        6
    ).value = plano

    ws.cell(
        linha,
        7
    ).value = round(
        row["HH_Real"],
        2
    )

    linha += 1

# ==========================================
# EQUIPES
# ==========================================

linha = 55

ws[f"J{linha}"] = "EQUIPES"

ws[f"J{linha}"].fill = AZUL

ws[f"J{linha}"].font = BRANCO

linha += 1

for equipe, row in (
    resumo_equipe.head(10)
    .iterrows()
):

    ws.cell(
        linha,
        10
    ).value = equipe

    ws.cell(
        linha,
        11
    ).value = round(
        row["HH_Total"],
        2
    )

    linha += 1
    
# ==========================================
# TOP SERVIÇOS
# ==========================================

linha = 55

ws[f"N{linha}"] = (
    "TOP SERVIÇOS"
)

ws[f"N{linha}"].fill = AZUL

ws[f"N{linha}"].font = BRANCO

linha += 1

for servico, qtd in (
    top_servicos.items()
):

    ws.cell(
        linha,
        14
    ).value = servico

    ws.cell(
        linha,
        15
    ).value = qtd

    linha += 1
    
# ==========================================
# INDICADOR 26
# MTBF
# ==========================================

horas_operacao = 720.0

falhas = df[
    df["Desc. Tipo Manut."]
    .astype(str)
    .str.contains(
        "CORRET",
        case=False,
        na=False
    )
]

if len(falhas) > 0:

    mtbf = (
        horas_operacao /
        len(falhas)
    )

else:

    mtbf = 0
    
# ==========================================
# INDICADOR 27
# DISPONIBILIDADE
# ==========================================

mttr_calc = (
    mttr
    if mttr > 0
    else 1
)

disp_fisica = (
    mtbf /
    (
        mtbf +
        mttr_calc
    )
) * 100

horas_totais = 720

horas_paradas = (
    df[
        df["Intervenção"] == "PARADO"
    ]
    ["HXH Total Real"]
    .sum()
)

disp_operacional = (
    (
        horas_totais -
        horas_paradas
    )
    /
    horas_totais
) * 100

# ==========================================
# INDICADOR 28
# PARADO X FUNCIONANDO
# ==========================================

parado_func = (
    df.groupby("Intervenção")
    .agg(
        OMs=("O.M", "count"),
        HH=("HXH Total Real", "sum")
    )
)

parado_func["Perc_OM"] = (
    parado_func["OMs"]
    /
    parado_func["OMs"].sum()
) * 100

parado_func["Perc_HH"] = (
    parado_func["HH"]
    /
    parado_func["HH"].sum()
) * 100

# ==========================================
# INDICADOR 29
# RESUMO POR TIPO
# ==========================================

resumo_tipo_exec = (
    df.groupby(
        "Desc. Tipo Manut."
    )
    .agg(
        Qtd_OMs=("O.M", "count"),
        HH_Real=("HXH Total Real", "sum")
    )
)

resumo_tipo_exec["Perc_OM"] = (
    resumo_tipo_exec["Qtd_OMs"]
    /
    len(df)
) * 100

resumo_tipo_exec["Perc_HH"] = (
    resumo_tipo_exec["HH_Real"]
    /
    resumo_tipo_exec["HH_Real"].sum()
) * 100

resumo_tipo_exec = (
    resumo_tipo_exec
    .sort_values(
        "HH_Real",
        ascending=False
    )
)

# ==========================================
# INDICADOR 30
# ESTRATÉGIAS
# ==========================================

estrategias = {}

for termo in [
    "PREVENT",
    "CORRET",
    "PREDIT",
    "INSPEC",
    "LUBRIF"
]:

    sub = df[
        df["Desc. Tipo Manut."]
        .astype(str)
        .str.contains(
            termo,
            case=False,
            na=False
        )
    ]

    estrategias[termo] = {

        "Qtd":
        len(sub),

        "HH":
        sub[
            "HXH Total Real"
        ].sum()

    }
    
# ==========================================
# INDICADOR 31
# BOLETIM EXECUTIVO
# ==========================================

maquina_parada = (
    (
        df["Intervenção"]
        == "PARADO"
    )
    .sum()
)

percent_parada = (
    (
        df["Intervenção"]
        == "PARADO"
    )
    .mean()
) * 100

# ==========================================
# CARD MTBF
# ==========================================

ws["L8"] = "MTBF"

ws["L9"] = round(
    mtbf,
    2
)

ws["L8"].fill = VERDE

ws["L8"].font = BRANCO

# ==========================================
# DISPONIBILIDADE
# ==========================================

ws["N8"] = "DISP. FÍSICA"

ws["N9"] = round(
    disp_fisica,
    2
)

ws["P8"] = "DISP. OPER."

ws["P9"] = round(
    disp_operacional,
    2
)

for cel in ["N8", "P8"]:

    ws[cel].fill = VERDE

    ws[cel].font = BRANCO
    
# ==========================================
# PARADO X FUNCIONANDO
# ==========================================

linha = 75

ws[f"A{linha}"] = (
    "PARADO X FUNCIONANDO"
)

ws[f"A{linha}"].fill = AZUL

ws[f"A{linha}"].font = BRANCO

linha += 1

for interv, row in (
    parado_func.iterrows()
):

    ws.cell(
        linha,
        1
    ).value = interv

    ws.cell(
        linha,
        2
    ).value = row["OMs"]

    ws.cell(
        linha,
        3
    ).value = round(
        row["HH"],
        2
    )

    linha += 1
    
# ==========================================
# BOLETIM EXECUTIVO
# ==========================================

ws.merge_cells(
    "J75:P92"
)

boletim = f"""
BOLETIM EXECUTIVO PCM

Total OMs: {total_oms}

HH Previsto: {hh_prev:.2f}

HH Realizado: {hh_real:.2f}

Eficiência: {eficiencia:.2f}%

Cumprimento: {cumprimento:.2f}%

Backlog: {backlog_qtd}

MTTR: {mttr:.2f}

MTBF: {mtbf:.2f}

Disponibilidade:
{disp_fisica:.2f}%

Máquina Parada:
{maquina_parada}

({percent_parada:.2f}%)
"""

ws["J75"] = boletim

ws["J75"].alignment = Alignment(
    wrap_text=True,
    vertical="top"
)

ws["J75"].fill = CINZA

ws["J75"].font = Font(
    size=11
)

from openpyxl.chart import (
    BarChart,
    DoughnutChart,
    PieChart,
    Reference
)

from openpyxl.chart.label import DataLabelList

# ==========================================
# GRÁFICO STATUS DAS OMs
# ==========================================

grafico_status = DoughnutChart()

dados = Reference(
    ws,
    min_col=2,
    min_row=14,
    max_row=13 + len(status)
)

categorias = Reference(
    ws,
    min_col=1,
    min_row=14,
    max_row=13 + len(status)
)

grafico_status.add_data(
    dados,
    titles_from_data=False
)

grafico_status.set_categories(
    categorias
)

grafico_status.title = (
    "Status das OMs"
)

grafico_status.height = 10

grafico_status.width = 12

grafico_status.dLbls = (
    DataLabelList()
)

grafico_status.dLbls.showPercent = True

ws.add_chart(
    grafico_status,
    "E16"
)

# ==========================================
# BASE DO GRÁFICO HH
# ==========================================

ws["AA1"] = "Indicador"
ws["AB1"] = "Valor"

ws["AA2"] = "HH Prev"
ws["AB2"] = hh_prev

ws["AA3"] = "HH Real"
ws["AB3"] = hh_real

# ==========================================
# GRAFICO HH
# ==========================================

grafico_hh = BarChart()

dados = Reference(
    ws,
    min_col=28,
    min_row=1,
    max_row=3
)

categorias = Reference(
    ws,
    min_col=27,
    min_row=2,
    max_row=3
)

grafico_hh.add_data(
    dados,
    titles_from_data=True
)

grafico_hh.set_categories(
    categorias
)

grafico_hh.title = (
    "HH Previsto x HH Real"
)

grafico_hh.height = 8

grafico_hh.width = 14

ws.add_chart(
    grafico_hh,
    "J16"
)

linha_aux = 1

ws["AF1"] = "Tipo"
ws["AG1"] = "HH"

for tipo, row in (
    resumo_tipo.head(10)
    .iterrows()
):

    linha_aux += 1

    ws[f"AF{linha_aux}"] = tipo

    ws[f"AG{linha_aux}"] = (
        row["HH_Real"]
    )
    
graf_tipo = BarChart()

dados = Reference(
    ws,
    min_col=33,
    min_row=1,
    max_row=11
)

cats = Reference(
    ws,
    min_col=32,
    min_row=2,
    max_row=11
)

graf_tipo.add_data(
    dados,
    titles_from_data=True
)

graf_tipo.set_categories(
    cats
)

graf_tipo.title = (
    "HH por Tipo"
)

graf_tipo.height = 12

graf_tipo.width = 14

ws.add_chart(
    graf_tipo,
    "A90"
)

linha_aux = 1

ws["AJ1"] = "Plano"
ws["AK1"] = "HH"

for plano, row in (
    resumo_plano.head(10)
    .iterrows()
):

    linha_aux += 1

    ws[f"AJ{linha_aux}"] = plano

    ws[f"AK{linha_aux}"] = (
        row["HH_Real"]
    )
    
graf_plano = BarChart()

dados = Reference(
    ws,
    min_col=37,
    min_row=1,
    max_row=11
)

cats = Reference(
    ws,
    min_col=36,
    min_row=2,
    max_row=11
)

graf_plano.add_data(
    dados,
    titles_from_data=True
)

graf_plano.set_categories(
    cats
)

graf_plano.title = (
    "HH por Plano"
)

graf_plano.height = 12

graf_plano.width = 14

ws.add_chart(
    graf_plano,
    "S90"
)

linha_aux = 1

ws["AN1"] = "Intervencao"
ws["AO1"] = "OMs"

for interv, row in (
    parado_func.iterrows()
):

    linha_aux += 1

    ws[f"AN{linha_aux}"] = interv

    ws[f"AO{linha_aux}"] = (
        row["OMs"]
    )

graf_parado = PieChart()

dados = Reference(
    ws,
    min_col=41,
    min_row=1,
    max_row=linha_aux
)

cats = Reference(
    ws,
    min_col=40,
    min_row=2,
    max_row=linha_aux
)

graf_parado.add_data(
    dados,
    titles_from_data=True
)

graf_parado.set_categories(
    cats
)

graf_parado.title = (
    "Parado x Funcionando"
)

graf_parado.height = 10

graf_parado.width = 12

ws.add_chart(
    graf_parado,
    "S16"
)

# ==========================================
# CONGELAR PAINEL
# ==========================================

ws.freeze_panes = "A4"

# ==========================================
# ZOOM
# ==========================================

ws.sheet_view.zoomScale = 85


# ==========================================
# SALVAR
# ==========================================

wb.save(
    "PCM_Dashboard.xlsx"
)

print(
    "Dashboard criado com sucesso!"
)

