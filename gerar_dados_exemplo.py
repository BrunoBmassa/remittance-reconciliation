# -*- coding: utf-8 -*-
"""
gerar_dados_exemplo.py
======================
Gera arquivos de remessa FICTÍCIOS para testar o Batimento de Remessas.

Cada arquivo representa a carteira de um dia. De um dia para o outro,
alguns contratos saem da base e outros entram, simulando a rotina real.
Todos os CPFs/CNPJs têm dígitos verificadores válidos, mas são aleatórios.

Uso:
    python gerar_dados_exemplo.py
    python gerar_dados_exemplo.py --dias 10 --clientes 500 --pasta exemplos/remessas
"""

import argparse
import os
import random
from datetime import date, timedelta

COOPERATIVAS = ["Cooperativa Alfa", "Cooperativa Beta", "Cooperativa Gama", "Cooperativa Delta"]

COLUNAS = [
    "CPF/CNPJ", "Nome", "Cooperativa", "ContratoFinal", "ContaFinal",
    "Flag Judicial", "Flag VIP", "Valor Divida", "Dias Atraso",
]


def _digito(numeros, pesos):
    resto = sum(n * p for n, p in zip(numeros, pesos)) % 11
    return 0 if resto < 2 else 11 - resto


def gerar_cpf(rnd: random.Random) -> str:
    base = [rnd.randint(0, 9) for _ in range(9)]
    d1 = _digito(base, range(10, 1, -1))
    d2 = _digito(base + [d1], range(11, 1, -1))
    return "".join(map(str, base + [d1, d2]))


def gerar_cnpj(rnd: random.Random) -> str:
    base = [rnd.randint(0, 9) for _ in range(8)] + [0, 0, 0, 1]
    d1 = _digito(base, [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])
    d2 = _digito(base + [d1], [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2])
    return "".join(map(str, base + [d1, d2]))


def novo_cliente(rnd: random.Random, seq: int) -> dict:
    documento = gerar_cnpj(rnd) if rnd.random() < 0.15 else gerar_cpf(rnd)
    return {
        "documento": documento,
        "nome": f"Cliente {seq:05d}",
        "cooperativa": rnd.choice(COOPERATIVAS),
        "conta": f"{rnd.randint(1000000, 9999999)}",
        "vip": "S" if rnd.random() < 0.05 else "N",
    }


def novo_contrato(rnd: random.Random, cliente: dict) -> dict:
    return {
        **cliente,
        "contrato": f"{rnd.randint(100000000, 999999999)}",
        "judicial": "S" if rnd.random() < 0.25 else "N",
        "valor": round(rnd.uniform(300, 85000), 2),
        "atraso": rnd.randint(30, 900),
    }


def escrever_remessa(caminho: str, contratos: list):
    linhas = [";".join(COLUNAS)]
    for c in contratos:
        linhas.append(";".join([
            f'="{c["documento"]}"',          # formato texto do Excel (preserva zeros à esquerda)
            c["nome"],
            c["cooperativa"],
            f'="{c["contrato"]}"',
            c["conta"],
            c["judicial"],
            c["vip"],
            f'{c["valor"]:.2f}'.replace(".", ","),
            str(c["atraso"]),
        ]))
    with open(caminho, "w", encoding="latin-1", newline="") as f:
        f.write("\r\n".join(linhas) + "\r\n")


def dias_uteis(inicio: date, quantidade: int):
    dia = inicio
    while quantidade:
        if dia.weekday() < 5:
            yield dia
            quantidade -= 1
        dia += timedelta(days=1)


def main():
    parser = argparse.ArgumentParser(description="Gera remessas fictícias para teste.")
    parser.add_argument("--pasta", default=os.path.join("exemplos", "remessas"))
    parser.add_argument("--dias", type=int, default=5, help="quantidade de dias úteis")
    parser.add_argument("--clientes", type=int, default=200, help="clientes na carteira inicial")
    parser.add_argument("--inicio", default="2026-12-01", help="primeiro dia (AAAA-MM-DD)")
    parser.add_argument("--seed", type=int, default=42)
    args = parser.parse_args()

    rnd = random.Random(args.seed)
    os.makedirs(args.pasta, exist_ok=True)

    seq = 0
    carteira = []
    for _ in range(args.clientes):
        seq += 1
        cliente = novo_cliente(rnd, seq)
        # ~20% dos clientes têm mais de um contrato
        for _ in range(2 if rnd.random() < 0.2 else 1):
            carteira.append(novo_contrato(rnd, cliente))

    for dia in dias_uteis(date.fromisoformat(args.inicio), args.dias):
        nome = f"remessa_{dia:%d.%m.%Y}.csv"
        escrever_remessa(os.path.join(args.pasta, nome), carteira)
        print(f"{nome}: {len(carteira)} contratos")

        # Movimento para o próximo dia: ~4% saem, ~5% entram
        carteira = [c for c in carteira if rnd.random() > 0.04]
        for _ in range(max(1, int(args.clientes * 0.05))):
            seq += 1
            carteira.append(novo_contrato(rnd, novo_cliente(rnd, seq)))


if __name__ == "__main__":
    main()
