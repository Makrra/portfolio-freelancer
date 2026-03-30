"""
Dashboard Econômico Brasileiro
Coleta dados de APIs públicas, gera JSON para o dashboard web
e relatório Excel com gráficos.

APIs usadas (gratuitas, sem chave):
  - AwesomeAPI  : cotações de moedas
  - IBGE SIDRA  : IPCA (inflação) dos últimos 12 meses
"""

import json
from datetime import datetime
from pathlib import Path

import requests
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.utils import get_column_letter

ARQUIVO_JSON  = Path("dados/dashboard.json")
ARQUIVO_EXCEL = Path("relatorio/relatorio_economico.xlsx")

# ── ESTILOS ───────────────────────────────────────────────────────────────────

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color="000000", size=11):
    return Font(bold=bold, color=color, size=size, name="Calibri")

def borda():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def centro():
    return Alignment(horizontal="center", vertical="center")

# ── 1. COTAÇÕES ATUAIS ────────────────────────────────────────────────────────

def buscar_cotacoes() -> dict:
    pares = "USD-BRL,EUR-BRL,GBP-BRL,ARS-BRL,BTC-BRL"
    url   = f"https://economia.awesomeapi.com.br/json/last/{pares}"
    resp  = requests.get(url, timeout=10)
    resp.raise_for_status()
    raw = resp.json()

    moedas = {}
    for chave, dados in raw.items():
        moedas[chave] = {
            "nome":       dados["name"],
            "compra":     float(dados["bid"]),
            "venda":      float(dados["ask"]),
            "variacao":   float(dados["pctChange"]),
            "high":       float(dados["high"]),
            "low":        float(dados["low"]),
            "atualizado": dados["create_date"],
        }
    print(f"  [OK] {len(moedas)} cotações coletadas")
    return moedas

# ── 2. HISTÓRICO USD-BRL (30 dias) ────────────────────────────────────────────

def buscar_historico_usd(dias: int = 30) -> list[dict]:
    url  = f"https://economia.awesomeapi.com.br/json/daily/USD-BRL/{dias}"
    resp = requests.get(url, timeout=10)
    resp.raise_for_status()
    raw  = resp.json()

    historico = []
    for item in reversed(raw):          # mais antigo primeiro
        ts   = int(item["timestamp"])
        data = datetime.fromtimestamp(ts).strftime("%Y-%m-%d")
        historico.append({
            "data":   data,
            "compra": float(item["bid"]),
            "venda":  float(item["ask"]),
            "high":   float(item["high"]),
            "low":    float(item["low"]),
        })
    print(f"  [OK] Histórico USD-BRL: {len(historico)} dias")
    return historico

# ── 3. IPCA — ÚLTIMOS 12 MESES ────────────────────────────────────────────────

def buscar_ipca() -> list[dict]:
    url = (
        "https://servicodados.ibge.gov.br/api/v3/agregados/1737"
        "/periodos/-12/variaveis/63?localidades=N1[all]"
    )
    resp = requests.get(url, timeout=15)
    resp.raise_for_status()
    raw  = resp.json()

    resultados = raw[0]["resultados"][0]["series"][0]["serie"]
    ipca = []
    for periodo, valor in resultados.items():
        ano  = periodo[:4]
        mes  = periodo[4:]
        ipca.append({
            "periodo": f"{ano}-{mes}",
            "label":   f"{mes}/{ano}",
            "valor":   float(valor),
        })
    print(f"  [OK] IPCA: {len(ipca)} meses coletados")
    return ipca

# ── 4. GERAR JSON ─────────────────────────────────────────────────────────────

def gerar_json(cotacoes, historico_usd, ipca):
    payload = {
        "gerado_em":     datetime.now().strftime("%d/%m/%Y %H:%M"),
        "cotacoes":      cotacoes,
        "historico_usd": historico_usd,
        "ipca":          ipca,
    }
    ARQUIVO_JSON.parent.mkdir(exist_ok=True)
    ARQUIVO_JSON.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )
    print(f"  [OK] JSON salvo em {ARQUIVO_JSON}")

# ── 5. GERAR EXCEL ────────────────────────────────────────────────────────────

def gerar_excel(cotacoes, historico_usd, ipca):
    wb = Workbook()

    # ── ABA 1: COTAÇÕES ───────────────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Cotações"
    ws1.sheet_view.showGridLines = False

    larguras = [3, 28, 14, 14, 14, 14, 14, 3]
    for i, w in enumerate(larguras, 1):
        ws1.column_dimensions[get_column_letter(i)].width = w

    ws1.merge_cells("B1:G1")
    ws1["B1"] = "COTAÇÕES DO DIA — DASHBOARD ECONÔMICO"
    ws1["B1"].font      = font(bold=True, color="FFFFFF", size=15)
    ws1["B1"].fill      = fill("1A1A2E")
    ws1["B1"].alignment = centro()
    ws1.row_dimensions[1].height = 36

    cabecalhos = ["Moeda", "Compra (R$)", "Venda (R$)", "Variação %", "Máx", "Mín"]
    for col, h in enumerate(cabecalhos, 2):
        c = ws1.cell(row=2, column=col, value=h)
        c.font = font(bold=True, color="FFFFFF")
        c.fill = fill("16213E")
        c.alignment = centro()
        c.border = borda()

    CORES = ["F0F7FF", "FFFFFF"]
    for i, (chave, dados) in enumerate(cotacoes.items()):
        r  = i + 3
        bg = CORES[i % 2]
        sinal = "+" if dados["variacao"] >= 0 else ""
        valores = [
            dados["nome"],
            dados["compra"],
            dados["venda"],
            f"{sinal}{dados['variacao']:.2f}%",
            dados["high"],
            dados["low"],
        ]
        for col, val in enumerate(valores, 2):
            c = ws1.cell(row=r, column=col, value=val)
            c.fill = fill(bg)
            c.alignment = centro()
            c.border = borda()
        # cor vermelha/verde na variação
        var_cell = ws1.cell(r, 5)
        cor_var  = "27AE60" if dados["variacao"] >= 0 else "E94560"
        var_cell.font = font(bold=True, color=cor_var)

        for col in [3, 4, 6, 7]:
            ws1.cell(r, col).number_format = 'R$ #,##0.0000'
        ws1.row_dimensions[r].height = 20

    # ── ABA 2: HISTÓRICO USD ──────────────────────────────────────────────────
    ws2 = wb.create_sheet("Histórico USD-BRL")
    ws2.sheet_view.showGridLines = False

    for i, w in enumerate([3, 16, 14, 14, 14, 14, 3], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    ws2.merge_cells("B1:F1")
    ws2["B1"] = "HISTÓRICO USD-BRL — ÚLTIMOS 30 DIAS"
    ws2["B1"].font = font(bold=True, color="FFFFFF", size=14)
    ws2["B1"].fill = fill("1A1A2E")
    ws2["B1"].alignment = centro()
    ws2.row_dimensions[1].height = 34

    for col, h in enumerate(["Data", "Compra", "Venda", "Máxima", "Mínima"], 2):
        c = ws2.cell(row=2, column=col, value=h)
        c.font = font(bold=True, color="FFFFFF")
        c.fill = fill("16213E")
        c.alignment = centro()
        c.border = borda()

    for i, row in enumerate(historico_usd):
        r  = i + 3
        bg = CORES[i % 2]
        for col, val in enumerate(
            [row["data"], row["compra"], row["venda"], row["high"], row["low"]], 2
        ):
            c = ws2.cell(row=r, column=col, value=val)
            c.fill = fill(bg)
            c.alignment = centro()
            c.border = borda()
        for col in [3, 4, 5, 6]:
            ws2.cell(r, col).number_format = 'R$ #,##0.0000'
        ws2.row_dimensions[r].height = 18

    # Gráfico de linha — USD histórico
    chart = LineChart()
    chart.title  = "USD/BRL — Últimos 30 dias"
    chart.y_axis.title = "R$"
    chart.style  = 10
    chart.width  = 24
    chart.height = 14

    data_ref = Reference(ws2, min_col=3, min_row=2, max_row=2 + len(historico_usd))
    cats_ref = Reference(ws2, min_col=2, min_row=3, max_row=2 + len(historico_usd))
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    chart.series[0].graphicalProperties.line.solidFill = "0F3460"
    chart.series[0].graphicalProperties.line.width = 20000

    ws2.add_chart(chart, f"B{len(historico_usd) + 5}")

    # ── ABA 3: IPCA ───────────────────────────────────────────────────────────
    ws3 = wb.create_sheet("IPCA")
    ws3.sheet_view.showGridLines = False

    for i, w in enumerate([3, 18, 16, 3], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    ws3.merge_cells("B1:C1")
    ws3["B1"] = "IPCA — VARIAÇÃO MENSAL (ÚLTIMOS 12 MESES)"
    ws3["B1"].font = font(bold=True, color="FFFFFF", size=14)
    ws3["B1"].fill = fill("1A1A2E")
    ws3["B1"].alignment = centro()
    ws3.row_dimensions[1].height = 34

    for col, h in enumerate(["Período", "Variação (%)"], 2):
        c = ws3.cell(row=2, column=col, value=h)
        c.font = font(bold=True, color="FFFFFF")
        c.fill = fill("16213E")
        c.alignment = centro()
        c.border = borda()

    for i, row in enumerate(ipca):
        r  = i + 3
        bg = CORES[i % 2]
        c1 = ws3.cell(row=r, column=2, value=row["label"])
        c2 = ws3.cell(row=r, column=3, value=row["valor"])
        for c in [c1, c2]:
            c.fill = fill(bg)
            c.alignment = centro()
            c.border = borda()
        c2.number_format = '0.00"%"'
        cor = "E94560" if row["valor"] > 0.5 else "27AE60"
        c2.font = font(color=cor)
        ws3.row_dimensions[r].height = 20

    # Gráfico de barras — IPCA
    bar = BarChart()
    bar.type   = "col"
    bar.title  = "IPCA — Variação Mensal (%)"
    bar.y_axis.title = "%"
    bar.style  = 10
    bar.width  = 22
    bar.height = 14

    d_ref = Reference(ws3, min_col=3, min_row=2, max_row=2 + len(ipca))
    c_ref = Reference(ws3, min_col=2, min_row=3, max_row=2 + len(ipca))
    bar.add_data(d_ref, titles_from_data=True)
    bar.set_categories(c_ref)
    bar.series[0].graphicalProperties.solidFill = "E94560"

    ws3.add_chart(bar, f"B{len(ipca) + 5}")

    # ── SALVAR ────────────────────────────────────────────────────────────────
    ARQUIVO_EXCEL.parent.mkdir(exist_ok=True)
    wb.save(ARQUIVO_EXCEL)
    print(f"  [OK] Excel salvo em {ARQUIVO_EXCEL}")

# ── MAIN ──────────────────────────────────────────────────────────────────────

def main():
    print("\n" + "=" * 55)
    print("  Dashboard Economico Brasileiro")
    print("=" * 55)

    print("\nColetando dados...")
    cotacoes     = buscar_cotacoes()
    historico    = buscar_historico_usd(30)
    ipca         = buscar_ipca()

    print("\nGerando arquivos...")
    gerar_json(cotacoes, historico, ipca)
    gerar_excel(cotacoes, historico, ipca)

    print("\nConcluido!")
    print(f"  Dashboard : abra index.html no navegador")
    print(f"  Excel     : {ARQUIVO_EXCEL}")
    print("=" * 55 + "\n")

if __name__ == "__main__":
    main()
