"""Cria planilhas de exemplo como as que filiais enviam todo mês (uma por filial),
incluindo alguns problemas reais: linhas vazias, valores negativos e datas fora do mês."""
from pathlib import Path

import numpy as np
import pandas as pd

RNG = np.random.default_rng(11)
ENTRADA = Path(__file__).resolve().parents[1] / "data" / "entrada"
FILIAIS = ["Campinas", "Santos", "Ribeirão Preto", "Sorocaba", "São José dos Campos"]
PRODUTOS = {"Plano Básico": 89.9, "Plano Plus": 149.9, "Plano Premium": 249.9, "Instalação": 120.0, "Suporte avulso": 60.0}
VENDEDORES = ["Ana", "Bruno", "Carla", "Diego", "Eva", "Fábio", "Gil", "Helena"]


def main(ano: int = 2025, mes: int = 10) -> None:
    ENTRADA.mkdir(parents=True, exist_ok=True)
    dias = pd.date_range(f"{ano}-{mes:02d}-01", periods=pd.Period(f"{ano}-{mes:02d}").days_in_month)
    for f in FILIAIS:
        n = int(RNG.integers(120, 260))
        df = pd.DataFrame({
            "Data": RNG.choice(dias, n),
            "Vendedor": RNG.choice(VENDEDORES[:int(RNG.integers(4, 8))], n),
            "Produto": RNG.choice(list(PRODUTOS), n, p=[0.35, 0.3, 0.15, 0.12, 0.08]),
            "Quantidade": RNG.integers(1, 5, n),
        })
        df["Valor Unitário"] = df.Produto.map(PRODUTOS)
        # Problemas típicos de planilhas manuais
        df.loc[RNG.choice(n, 2, replace=False), "Quantidade"] = -1
        df.loc[RNG.choice(n, 1), "Data"] = pd.Timestamp(f"{ano}-{mes:02d}-01") - pd.Timedelta(days=3)
        df = pd.concat([df, pd.DataFrame([{}] * 2)], ignore_index=True)  # linhas vazias
        df.sort_values("Data").to_excel(ENTRADA / f"vendas_{f.lower().replace(' ', '_')}_{ano}_{mes:02d}.xlsx", index=False)
    print(f"{len(FILIAIS)} planilhas criadas em {ENTRADA}")


if __name__ == "__main__":
    main()
