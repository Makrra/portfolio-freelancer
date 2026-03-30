import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

# ── 1. LEITURA E ANÁLISE ──────────────────────────────────────────────────────

df = pd.read_csv("vendas.csv", parse_dates=["data"])

total_geral       = df["total_venda"].sum()
ticket_medio      = df["total_venda"].mean()
total_vendas      = len(df)

por_categoria = (
    df.groupby("categoria")
      .agg(total=("total_venda", "sum"), qtd_vendas=("id_venda", "count"))
      .sort_values("total", ascending=False)
      .reset_index()
)

top5_produtos = (
    df.groupby("produto")
      .agg(total=("total_venda", "sum"), unidades=("quantidade", "sum"))
      .sort_values("total", ascending=False)
      .head(5)
      .reset_index()
)

por_vendedor = (
    df.groupby("vendedor")
      .agg(total=("total_venda", "sum"), qtd=("id_venda", "count"))
      .sort_values("total", ascending=False)
      .reset_index()
)

por_mes = (
    df.assign(mes=df["data"].dt.to_period("M"))
      .groupby("mes")["total_venda"].sum()
      .reset_index()
)
por_mes["mes"] = por_mes["mes"].astype(str)

# ── 2. ESTILOS ────────────────────────────────────────────────────────────────

COR_TITULO    = "1A1A2E"   # azul-marinho escuro
COR_CABECALHO = "16213E"   # azul escuro
COR_ACENTO    = "0F3460"   # azul médio
COR_DESTAQUE  = "E94560"   # vermelho-rosa
COR_CLARO     = "D9E8F5"   # azul bem claro
COR_ALTERNADO = "F0F7FF"   # alternado de linha

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color="000000", size=11):
    return Font(bold=bold, color=color, size=size, name="Calibri")

def borda_fina():
    lado = Side(style="thin", color="CCCCCC")
    return Border(left=lado, right=lado, top=lado, bottom=lado)

def centralizado(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def moeda(ws, celula):
    ws[celula].number_format = 'R$ #,##0.00'

def pct(ws, celula):
    ws[celula].number_format = '0.0%'

# ── 3. WORKBOOK ───────────────────────────────────────────────────────────────

wb = Workbook()

# ── ABA 1: RESUMO ─────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Resumo"
ws1.sheet_view.showGridLines = False
ws1.column_dimensions["A"].width = 3
ws1.column_dimensions["B"].width = 30
ws1.column_dimensions["C"].width = 22
ws1.column_dimensions["D"].width = 18
ws1.column_dimensions["E"].width = 3

# Cabeçalho geral
ws1.merge_cells("B1:D1")
ws1["B1"] = "EMPÓRIO DAS GALÁXIAS"
ws1["B1"].font  = font(bold=True, color="FFFFFF", size=20)
ws1["B1"].fill  = fill(COR_TITULO)
ws1["B1"].alignment = centralizado()
ws1.row_dimensions[1].height = 40

ws1.merge_cells("B2:D2")
ws1["B2"] = "Relatório de Vendas 2025"
ws1["B2"].font  = font(bold=True, color="FFFFFF", size=13)
ws1["B2"].fill  = fill(COR_ACENTO)
ws1["B2"].alignment = centralizado()
ws1.row_dimensions[2].height = 24

# KPIs
kpis = [
    ("Total Faturado", total_geral),
    ("Total de Vendas", total_vendas),
    ("Ticket Médio", ticket_medio),
]
for idx, (label, valor) in enumerate(kpis, start=4):
    row = idx + 1
    ws1.row_dimensions[row].height = 32
    ws1.merge_cells(f"B{row}:C{row}")
    ws1[f"B{row}"] = label
    ws1[f"B{row}"].font  = font(bold=True, color="FFFFFF", size=12)
    ws1[f"B{row}"].fill  = fill(COR_CABECALHO)
    ws1[f"B{row}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws1[f"B{row}"].border = borda_fina()

    ws1[f"D{row}"] = valor
    ws1[f"D{row}"].font      = font(bold=True, size=12)
    ws1[f"D{row}"].fill      = fill(COR_CLARO)
    ws1[f"D{row}"].alignment = centralizado()
    ws1[f"D{row}"].border    = borda_fina()
    if label != "Total de Vendas":
        ws1[f"D{row}"].number_format = 'R$ #,##0.00'

# ── ABA 2: POR CATEGORIA ──────────────────────────────────────────────────────
ws2 = wb.create_sheet("Por Categoria")
ws2.sheet_view.showGridLines = False
ws2.column_dimensions["A"].width = 3
ws2.column_dimensions["B"].width = 32
ws2.column_dimensions["C"].width = 20
ws2.column_dimensions["D"].width = 16
ws2.column_dimensions["E"].width = 16
ws2.column_dimensions["F"].width = 3

ws2.merge_cells("B1:E1")
ws2["B1"] = "FATURAMENTO POR CATEGORIA"
ws2["B1"].font      = font(bold=True, color="FFFFFF", size=15)
ws2["B1"].fill      = fill(COR_TITULO)
ws2["B1"].alignment = centralizado()
ws2.row_dimensions[1].height = 36

headers = ["Categoria", "Total (R$)", "Nº Vendas", "% do Total"]
for col, h in enumerate(headers, start=2):
    cell = ws2.cell(row=2, column=col, value=h)
    cell.font      = font(bold=True, color="FFFFFF", size=11)
    cell.fill      = fill(COR_CABECALHO)
    cell.alignment = centralizado()
    cell.border    = borda_fina()
ws2.row_dimensions[2].height = 22

for i, row in por_categoria.iterrows():
    r = i + 3
    bg = COR_ALTERNADO if i % 2 == 0 else "FFFFFF"
    dados = [row["categoria"], row["total"], row["qtd_vendas"],
             row["total"] / total_geral]
    for col, val in enumerate(dados, start=2):
        cell = ws2.cell(row=r, column=col, value=val)
        cell.fill      = fill(bg)
        cell.alignment = centralizado()
        cell.border    = borda_fina()
    ws2.cell(r, 3).number_format = 'R$ #,##0.00'
    ws2.cell(r, 5).number_format = '0.0%'
    ws2.row_dimensions[r].height = 20

# Total
tr = len(por_categoria) + 3
ws2.merge_cells(f"B{tr}:B{tr}")
ws2[f"B{tr}"] = "TOTAL GERAL"
ws2[f"B{tr}"].font      = font(bold=True, color="FFFFFF")
ws2[f"B{tr}"].fill      = fill(COR_DESTAQUE)
ws2[f"B{tr}"].alignment = centralizado()
ws2[f"B{tr}"].border    = borda_fina()
ws2[f"C{tr}"] = total_geral
ws2[f"C{tr}"].font            = font(bold=True, color="FFFFFF")
ws2[f"C{tr}"].fill            = fill(COR_DESTAQUE)
ws2[f"C{tr}"].alignment       = centralizado()
ws2[f"C{tr}"].border          = borda_fina()
ws2[f"C{tr}"].number_format   = 'R$ #,##0.00'
ws2[f"D{tr}"] = total_vendas
ws2[f"D{tr}"].font      = font(bold=True, color="FFFFFF")
ws2[f"D{tr}"].fill      = fill(COR_DESTAQUE)
ws2[f"D{tr}"].alignment = centralizado()
ws2[f"D{tr}"].border    = borda_fina()

# ── Gráfico de barras ─────────────────────────────────────────────────────────
chart = BarChart()
chart.type           = "col"
chart.title          = "Faturamento por Categoria"
chart.y_axis.title   = "R$"
chart.x_axis.title   = "Categoria"
chart.style          = 10
chart.width          = 22
chart.height         = 14
chart.grouping       = "clustered"

data_ref = Reference(ws2, min_col=3, min_row=2,
                     max_row=2 + len(por_categoria))
cats_ref = Reference(ws2, min_col=2, min_row=3,
                     max_row=2 + len(por_categoria))
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
chart.series[0].graphicalProperties.solidFill = COR_ACENTO

ws2.add_chart(chart, "B" + str(tr + 2))

# ── ABA 3: TOP 5 PRODUTOS ─────────────────────────────────────────────────────
ws3 = wb.create_sheet("Top 5 Produtos")
ws3.sheet_view.showGridLines = False
ws3.column_dimensions["A"].width = 3
ws3.column_dimensions["B"].width = 40
ws3.column_dimensions["C"].width = 20
ws3.column_dimensions["D"].width = 16
ws3.column_dimensions["E"].width = 3

ws3.merge_cells("B1:D1")
ws3["B1"] = "TOP 5 PRODUTOS POR FATURAMENTO"
ws3["B1"].font      = font(bold=True, color="FFFFFF", size=15)
ws3["B1"].fill      = fill(COR_TITULO)
ws3["B1"].alignment = centralizado()
ws3.row_dimensions[1].height = 36

for col, h in enumerate(["Produto", "Total (R$)", "Unidades Vendidas"], start=2):
    cell = ws3.cell(row=2, column=col, value=h)
    cell.font      = font(bold=True, color="FFFFFF")
    cell.fill      = fill(COR_CABECALHO)
    cell.alignment = centralizado()
    cell.border    = borda_fina()

MEDALHAS = ["🥇", "🥈", "🥉", "4º", "5º"]
CORES_TOP = ["FFD700", "C0C0C0", "CD7F32", COR_CLARO, "FFFFFF"]

for i, row in top5_produtos.iterrows():
    r = i + 3
    for col, val in enumerate(
        [f"{MEDALHAS[i]}  {row['produto']}", row["total"], row["unidades"]],
        start=2
    ):
        cell = ws3.cell(row=r, column=col, value=val)
        cell.fill      = fill(CORES_TOP[i])
        cell.alignment = centralizado(wrap=True)
        cell.border    = borda_fina()
        cell.font      = font(bold=(i == 0), size=11)
    ws3.cell(r, 3).number_format = 'R$ #,##0.00'
    ws3.row_dimensions[r].height = 28

# ── ABA 4: RANKING VENDEDORES ─────────────────────────────────────────────────
ws4 = wb.create_sheet("Vendedores")
ws4.sheet_view.showGridLines = False
ws4.column_dimensions["A"].width = 3
ws4.column_dimensions["B"].width = 28
ws4.column_dimensions["C"].width = 20
ws4.column_dimensions["D"].width = 16
ws4.column_dimensions["E"].width = 3

ws4.merge_cells("B1:D1")
ws4["B1"] = "RANKING DE VENDEDORES"
ws4["B1"].font      = font(bold=True, color="FFFFFF", size=15)
ws4["B1"].fill      = fill(COR_TITULO)
ws4["B1"].alignment = centralizado()
ws4.row_dimensions[1].height = 36

for col, h in enumerate(["Vendedor", "Total (R$)", "Nº Vendas"], start=2):
    cell = ws4.cell(row=2, column=col, value=h)
    cell.font      = font(bold=True, color="FFFFFF")
    cell.fill      = fill(COR_CABECALHO)
    cell.alignment = centralizado()
    cell.border    = borda_fina()

for i, row in por_vendedor.iterrows():
    r = i + 3
    bg = COR_ALTERNADO if i % 2 == 0 else "FFFFFF"
    for col, val in enumerate(
        [row["vendedor"], row["total"], row["qtd"]], start=2
    ):
        cell = ws4.cell(row=r, column=col, value=val)
        cell.fill      = fill(bg)
        cell.alignment = centralizado()
        cell.border    = borda_fina()
    ws4.cell(r, 3).number_format = 'R$ #,##0.00'
    ws4.row_dimensions[r].height = 20

# ── ABA 5: DADOS BRUTOS ───────────────────────────────────────────────────────
ws5 = wb.create_sheet("Dados Brutos")
ws5.sheet_view.showGridLines = False
ws5.freeze_panes = "A2"

col_widths = [10, 13, 42, 24, 13, 17, 17, 22, 16]
for i, w in enumerate(col_widths, start=1):
    ws5.column_dimensions[get_column_letter(i)].width = w

headers_brutos = ["ID Venda", "Data", "Produto", "Categoria",
                  "Qtd", "Preço Unit.", "Total Venda", "Vendedor", "Região"]
for col, h in enumerate(headers_brutos, start=1):
    cell = ws5.cell(row=1, column=col, value=h)
    cell.font      = font(bold=True, color="FFFFFF")
    cell.fill      = fill(COR_CABECALHO)
    cell.alignment = centralizado()
    cell.border    = borda_fina()
ws5.row_dimensions[1].height = 22

for row_idx, row in df.iterrows():
    r = row_idx + 2
    vals = [
        row["id_venda"],
        row["data"].strftime("%d/%m/%Y"),
        row["produto"],
        row["categoria"],
        row["quantidade"],
        row["preco_unitario"],
        row["total_venda"],
        row["vendedor"],
        row["regiao"],
    ]
    bg = COR_ALTERNADO if row_idx % 2 == 0 else "FFFFFF"
    for col, val in enumerate(vals, start=1):
        cell = ws5.cell(row=r, column=col, value=val)
        cell.fill      = fill(bg)
        cell.alignment = centralizado()
        cell.border    = borda_fina()
        cell.font      = Font(size=10, name="Calibri")
    ws5.cell(r, 6).number_format = 'R$ #,##0.00'
    ws5.cell(r, 7).number_format = 'R$ #,##0.00'

# ── 4. SALVAR ─────────────────────────────────────────────────────────────────
wb.save("relatorio_emporio_galaxias.xlsx")
print("Relatório gerado: relatorio_emporio_galaxias.xlsx")
print(f"  Total faturado : R$ {total_geral:,.2f}")
print(f"  Total de vendas: {total_vendas}")
print(f"  Ticket médio   : R$ {ticket_medio:.2f}")
