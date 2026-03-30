"""
Monitor de Preços — books.toscrape.com
Execução: python monitor_precos.py
Agendar: Task Scheduler (Windows) ou cron (Linux/Mac)
"""

import csv
import smtplib
import sys
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path

import requests
from bs4 import BeautifulSoup

from config import (
    ARQUIVO_HISTORICO,
    EMAIL_DESTINO,
    EMAIL_REMETENTE,
    EMAIL_SENHA,
    PRODUTOS,
    QUEDA_MINIMA_PCT,
)

CABECALHO_CSV = ["data_hora", "produto", "preco_atual", "url"]


# ── 1. SCRAPING ───────────────────────────────────────────────────────────────

def raspar_preco(nome: str, url: str) -> dict | None:
    """Acessa a página do produto e extrai o preço."""
    try:
        resp = requests.get(url, timeout=10)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        preco_raw = soup.select_one("p.price_color").text.strip()
        # Remove símbolo (£ ou Â£) e converte para float
        preco = float("".join(c for c in preco_raw if c.isdigit() or c == "."))
        return {"produto": nome, "preco_atual": preco, "url": url}
    except Exception as e:
        print(f"  [ERRO] {nome}: {e}")
        return None


# ── 2. HISTÓRICO ──────────────────────────────────────────────────────────────

def carregar_historico() -> list[dict]:
    """Lê o CSV de histórico e retorna lista de registros."""
    path = Path(ARQUIVO_HISTORICO)
    if not path.exists():
        return []
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def salvar_registro(registros: list[dict]) -> None:
    """Acrescenta novos registros ao CSV de histórico."""
    path = Path(ARQUIVO_HISTORICO)
    novo = not path.exists()
    with open(path, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CABECALHO_CSV)
        if novo:
            writer.writeheader()
        writer.writerows(registros)


def preco_anterior(historico: list[dict], nome: str) -> float | None:
    """Retorna o último preço registrado para o produto, ou None."""
    registros_produto = [r for r in historico if r["produto"] == nome]
    if not registros_produto:
        return None
    ultimo = sorted(registros_produto, key=lambda r: r["data_hora"])[-1]
    return float(ultimo["preco_atual"])


# ── 3. ALERTA POR E-MAIL ──────────────────────────────────────────────────────

def montar_html_alerta(alertas: list[dict]) -> str:
    linhas = ""
    for a in alertas:
        linhas += f"""
        <tr>
          <td style="padding:8px;border:1px solid #ddd;">{a['produto']}</td>
          <td style="padding:8px;border:1px solid #ddd;text-align:center;">
            £{a['anterior']:.2f}</td>
          <td style="padding:8px;border:1px solid #ddd;text-align:center;
              color:#c0392b;font-weight:bold;">£{a['atual']:.2f}</td>
          <td style="padding:8px;border:1px solid #ddd;text-align:center;
              color:#27ae60;font-weight:bold;">▼ {a['queda_pct']:.1f}%</td>
        </tr>"""

    return f"""
    <html><body>
    <h2 style="color:#1a1a2e;">📉 Alerta de Queda de Preço</h2>
    <p>Os seguintes produtos tiveram queda superior a {QUEDA_MINIMA_PCT}%:</p>
    <table style="border-collapse:collapse;width:100%;font-family:Calibri,sans-serif;">
      <thead>
        <tr style="background:#16213e;color:#fff;">
          <th style="padding:10px;">Produto</th>
          <th style="padding:10px;">Preço Anterior</th>
          <th style="padding:10px;">Preço Atual</th>
          <th style="padding:10px;">Queda</th>
        </tr>
      </thead>
      <tbody>{linhas}</tbody>
    </table>
    <p style="font-size:12px;color:#888;">
      Monitorado em {datetime.now().strftime('%d/%m/%Y %H:%M')}
    </p>
    </body></html>
    """


def enviar_alerta(alertas: list[dict]) -> None:
    """Envia e-mail HTML com os produtos que caíram de preço."""
    msg = MIMEMultipart("alternative")
    msg["Subject"] = f"📉 Alerta: {len(alertas)} produto(s) com queda de preço"
    msg["From"]    = EMAIL_REMETENTE
    msg["To"]      = EMAIL_DESTINO
    msg.attach(MIMEText(montar_html_alerta(alertas), "html"))

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(EMAIL_REMETENTE, EMAIL_SENHA)
            server.sendmail(EMAIL_REMETENTE, EMAIL_DESTINO, msg.as_string())
        print(f"  [EMAIL] Alerta enviado para {EMAIL_DESTINO}")
    except Exception as e:
        print(f"  [ERRO EMAIL] {e}")
        print("  Dica: configure EMAIL_REMETENTE e EMAIL_SENHA em config.py")


# ── 4. EXECUÇÃO PRINCIPAL ─────────────────────────────────────────────────────

def main():
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"\n{'='*55}")
    print(f"  Monitor de Preços — {agora}")
    print(f"{'='*55}")

    historico = carregar_historico()
    novos_registros = []
    alertas = []

    for nome, url in PRODUTOS:
        print(f"\n  Verificando: {nome}")
        resultado = raspar_preco(nome, url)
        if resultado is None:
            continue

        preco_atual = resultado["preco_atual"]
        anterior    = preco_anterior(historico, nome)

        if anterior is None:
            print(f"    Primeiro registro: £{preco_atual:.2f}")
        else:
            variacao = ((preco_atual - anterior) / anterior) * 100
            sinal = "▼" if variacao < 0 else "▲" if variacao > 0 else "="
            print(f"    Anterior: £{anterior:.2f} → Atual: £{preco_atual:.2f}"
                  f"  {sinal} {abs(variacao):.1f}%")

            if variacao <= -(QUEDA_MINIMA_PCT):
                alertas.append({
                    "produto":    nome,
                    "anterior":   anterior,
                    "atual":      preco_atual,
                    "queda_pct":  abs(variacao),
                })
                print(f"    *** QUEDA DE {abs(variacao):.1f}% — alerta gerado! ***")

        novos_registros.append({
            "data_hora":   agora,
            "produto":     nome,
            "preco_atual": preco_atual,
            "url":         url,
        })

    salvar_registro(novos_registros)
    print(f"\n  {len(novos_registros)} registro(s) salvo(s) em '{ARQUIVO_HISTORICO}'")

    if alertas:
        print(f"\n  Enviando alerta para {len(alertas)} produto(s)...")
        enviar_alerta(alertas)
    else:
        print("  Nenhuma queda acima do limiar. Sem alertas.")

    print(f"\n{'='*55}\n")


if __name__ == "__main__":
    main()
