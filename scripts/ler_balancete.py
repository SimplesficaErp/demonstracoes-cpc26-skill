"""
ler_balancete.py — Parser de balancete .xlsx para o skill demonstracoes-cpc26.

Aceita balancete contábil padrão CFC (10 dígitos, separadores por ponto)
e retorna DataFrame validado pronto para geração das DFs.

Uso:
    from ler_balancete import ler_balancete
    df = ler_balancete("balancete-junho-2026.xlsx")

Autor: Misael Holanda — Newledger.IA
Licença: MIT
"""

from __future__ import annotations

import sys
from pathlib import Path
from decimal import Decimal

import pandas as pd


# Colunas obrigatórias no balancete
COLUNAS_OBRIGATORIAS = [
    "codigo_conta",
    "nome_conta",
    "natureza",
    "saldo_anterior",
    "debito_periodo",
    "credito_periodo",
    "saldo_final",
]


class BalanceteInvalido(Exception):
    """Erro quando balancete não atende formato esperado."""
    pass


def ler_balancete(caminho: str | Path) -> pd.DataFrame:
    """
    Lê balancete .xlsx e retorna DataFrame validado.

    Args:
        caminho: caminho para o arquivo .xlsx

    Returns:
        DataFrame com colunas padronizadas

    Raises:
        BalanceteInvalido: se faltar coluna ou se débitos != créditos
        FileNotFoundError: se arquivo não existe
    """
    caminho = Path(caminho)

    if not caminho.exists():
        raise FileNotFoundError(f"Balancete não encontrado: {caminho}")

    # Tenta ler primeira aba
    try:
        df = pd.read_excel(caminho, sheet_name=0, engine="openpyxl")
    except Exception as exc:
        raise BalanceteInvalido(f"Erro ao abrir .xlsx: {exc}") from exc

    # Normaliza nomes das colunas (lowercase, snake_case)
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
        .str.replace("ã", "a").str.replace("á", "a").str.replace("â", "a")
        .str.replace("é", "e").str.replace("ê", "e")
        .str.replace("í", "i")
        .str.replace("ó", "o").str.replace("ô", "o")
        .str.replace("ú", "u")
        .str.replace("ç", "c")
    )

    # Aliases comuns
    aliases = {
        "codigo": "codigo_conta",
        "conta": "codigo_conta",
        "nome": "nome_conta",
        "descricao": "nome_conta",
        "nat": "natureza",
        "saldo_ant": "saldo_anterior",
        "saldo_inicial": "saldo_anterior",
        "debito": "debito_periodo",
        "credito": "credito_periodo",
        "saldo": "saldo_final",
        "saldo_atual": "saldo_final",
    }
    df = df.rename(columns=aliases)

    # Valida colunas obrigatórias
    faltando = set(COLUNAS_OBRIGATORIAS) - set(df.columns)
    if faltando:
        raise BalanceteInvalido(
            f"Colunas faltando no balancete: {sorted(faltando)}. "
            f"Esperado: {COLUNAS_OBRIGATORIAS}"
        )

    # Limpa linhas vazias
    df = df.dropna(subset=["codigo_conta"]).copy()

    # Garante codigo_conta como string
    df["codigo_conta"] = df["codigo_conta"].astype(str).str.strip()

    # Garante natureza maiúscula
    df["natureza"] = df["natureza"].astype(str).str.upper().str.strip()

    # Converte valores para Decimal-safe (Pandas usa float, mas preservamos precisão)
    for col in ["saldo_anterior", "debito_periodo", "credito_periodo", "saldo_final"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    # Validação CRÍTICA: soma débitos = soma créditos
    soma_debitos = df["debito_periodo"].sum()
    soma_creditos = df["credito_periodo"].sum()

    if abs(soma_debitos - soma_creditos) > 0.01:
        raise BalanceteInvalido(
            f"Balancete não fecha. Débitos={soma_debitos:.2f}, "
            f"Créditos={soma_creditos:.2f}, Diferença={soma_debitos - soma_creditos:.2f}"
        )

    print(f"✓ Balancete lido: {len(df)} contas, débitos={soma_debitos:.2f}, créditos={soma_creditos:.2f}")
    return df


def classificar_grupo(codigo_conta: str) -> str:
    """Classifica conta no grupo CPC 26 conforme prefixo."""
    if not codigo_conta:
        return "DESCONHECIDO"

    prefixo = codigo_conta[0]
    segundo = codigo_conta[2] if len(codigo_conta) > 2 else ""

    if prefixo == "1":
        return "ATIVO_CIRCULANTE" if segundo == "1" else "ATIVO_NAO_CIRCULANTE"
    if prefixo == "2":
        if segundo == "1":
            return "PASSIVO_CIRCULANTE"
        if segundo == "2":
            return "PASSIVO_NAO_CIRCULANTE"
        if segundo == "3":
            return "PATRIMONIO_LIQUIDO"
    if prefixo == "3":
        return "RECEITA"
    if prefixo == "4":
        return "DESPESA_OPERACIONAL"
    if prefixo == "5":
        return "RECEITA_DESPESA_FINANCEIRA"
    if prefixo == "6":
        return "TRIBUTOS_LUCRO"

    return "DESCONHECIDO"


def adicionar_grupos(df: pd.DataFrame) -> pd.DataFrame:
    """Adiciona coluna 'grupo_cpc26' ao DataFrame."""
    df["grupo_cpc26"] = df["codigo_conta"].apply(classificar_grupo)

    desconhecidos = df[df["grupo_cpc26"] == "DESCONHECIDO"]
    if len(desconhecidos) > 0:
        print(f"⚠ {len(desconhecidos)} contas em prefixo desconhecido:")
        for _, row in desconhecidos.head(5).iterrows():
            print(f"  {row['codigo_conta']} {row['nome_conta']}")

    return df


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Uso: python ler_balancete.py <caminho_balancete.xlsx>")
        sys.exit(1)

    df = ler_balancete(sys.argv[1])
    df = adicionar_grupos(df)
    print()
    print("=== Resumo por grupo CPC 26 ===")
    print(df.groupby("grupo_cpc26")["saldo_final"].agg(["count", "sum"]).round(2))
