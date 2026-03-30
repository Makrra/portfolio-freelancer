import csv
import random
from datetime import datetime, timedelta

random.seed(42)

PRODUTOS = {
    "Cristais Estelares": [
        ("Cristal de Quartzo Lunar", 89.90),
        ("Ametista das Nebulosas", 149.90),
        ("Obsidiana do Buraco Negro", 199.90),
        ("Topázio Solar", 74.90),
        ("Rubi de Supernova", 299.90),
    ],
    "Poções Nebulares": [
        ("Poção de Antimatéria (50ml)", 45.00),
        ("Elixir do Vácuo Cósmico", 67.50),
        ("Extrato de Pulsar", 39.90),
        ("Soro de Buraco de Minhoca", 112.00),
        ("Essência de Quasar", 88.00),
    ],
    "Tecnologia Alienígena": [
        ("Tradutor Telepático Zorgon X3", 459.90),
        ("Óculos de Visão Infraestelar", 339.00),
        ("Relógio de Dobra Temporal", 899.90),
        ("Mochila de Gravidade Zero", 549.00),
        ("Scanner de DNA Cósmico", 780.00),
    ],
    "Mapas Astrais": [
        ("Mapa da Via Láctea Personalizado", 59.90),
        ("Atlas das Constelações Ocultas", 129.00),
        ("Carta Astral Holográfica", 219.00),
        ("Guia das 88 Constelações", 44.90),
        ("Mapa do Universo Observável", 349.90),
    ],
    "Comidas Exóticas": [
        ("Geleia de Meteorito (200g)", 29.90),
        ("Chá de Flores de Saturno", 22.50),
        ("Biscoitos de Poeira Estelar", 18.90),
        ("Mel de Abelhas de Andrômeda", 54.00),
        ("Especiarias da Nebulosa do Caranguejo", 37.90),
    ],
}

VENDEDORES = [
    "Zara Kowalski", "Orion Figueiredo", "Luna Takahashi",
    "Cosmo Barbosa", "Nova Pereira", "Astro Mendes",
]

REGIOES = ["Sudeste", "Sul", "Nordeste", "Centro-Oeste", "Norte"]

inicio = datetime(2025, 1, 1)

linhas = []
for i in range(1, 1001):
    categoria = random.choice(list(PRODUTOS.keys()))
    produto, preco = random.choice(PRODUTOS[categoria])
    quantidade = random.randint(1, 10)
    variacao = random.uniform(-0.05, 0.10)
    preco_final = round(preco * (1 + variacao), 2)
    data = inicio + timedelta(days=random.randint(0, 364))
    linhas.append({
        "id_venda": i,
        "data": data.strftime("%Y-%m-%d"),
        "produto": produto,
        "categoria": categoria,
        "quantidade": quantidade,
        "preco_unitario": preco_final,
        "total_venda": round(quantidade * preco_final, 2),
        "vendedor": random.choice(VENDEDORES),
        "regiao": random.choice(REGIOES),
    })

with open("vendas.csv", "w", newline="", encoding="utf-8") as f:
    campos = ["id_venda", "data", "produto", "categoria", "quantidade",
              "preco_unitario", "total_venda", "vendedor", "regiao"]
    writer = csv.DictWriter(f, fieldnames=campos)
    writer.writeheader()
    writer.writerows(linhas)

print("vendas.csv gerado com 1000 registros.")
