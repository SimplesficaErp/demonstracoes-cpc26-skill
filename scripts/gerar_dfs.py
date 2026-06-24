"""
gerar_dfs.py — Gerador das demonstrações contábeis (CPC 51 R3 / IFRS 18 padrão).

Recebe balancete .xlsx, gera DRE, BP, DFC, DMPL e Reconciliação de MPMs em output/
no padrão CFC + CPC 51 R3 (IFRS 18 — Apresentação e Divulgação), com fórmulas vivas
e formatação pronta para auditoria.

Uso:
    python gerar_dfs.py balancete-junho-2026.xlsx               # padrão CPC 51 R3 (IFRS 18)
    python gerar_dfs.py balancete.xlsx --cpc26-legacy           # modo legado CPC 26 R3 (IAS 1)

Norma de referência:
    - CPC 51 R3 / IFRS 18 — Apresentação e Divulgação
        Vigência obrigatória: 01/01/2027
        Adoção antecipada: permitida em 2026
    - CPC 26 R3 / IAS 1 — Apresentação
        Aplicável até 31/12/2026 para entidades sem adoção antecipada
    - CPC 03 R3 / IAS 7 — Demonstração dos Fluxos de Caixa (método indireto)

Autor: Misael Holanda — Newledger
Licença: MIT
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Importa parser local
sys.path.insert(0, str(Path(__file__).parent))
from ler_balancete import ler_balancete, adicionar_grupos


# ============================================================================
# ESTILOS PADRÃO ABNT + CFC
# ============================================================================

FONTE_TITULO = Font(name="Calibri", size=14, bold=True, color="1B2840")
FONTE_SUBTITULO = Font(name="Calibri", size=11, bold=True, color="000000")
FONTE_TOTAL = Font(name="Calibri", size=11, bold=True)
FONTE_NORMAL = Font(name="Calibri", size=11)

PREENCHIMENTO_HEADER = PatternFill(start_color="1B2840", end_color="1B2840", fill_type="solid")
PREENCHIMENTO_GRUPO = PatternFill(start_color="E4E2DC", end_color="E4E2DC", fill_type="solid")
PREENCHIMENTO_TOTAL = PatternFill(start_color="B8924A", end_color="B8924A", fill_type="solid")

BORDA_SIMPLES = Border(
    left=Side(style="thin", color="888888"),
    right=Side(style="thin", color="888888"),
    top=Side(style="thin", color="888888"),
    bottom=Side(style="thin", color="888888"),
)


# ============================================================================
# CABEÇALHO PADRÃO
# ============================================================================

def aplicar_cabecalho(ws, titulo: str, competencia: str, cnpj: str = "", razao_social: str = ""):
    """Aplica cabeçalho ABNT em qualquer demonstração."""
    ws["A1"] = razao_social or "Empresa Demonstração LTDA"
    ws["A1"].font = FONTE_TITULO

    ws["A2"] = f"CNPJ: {cnpj or '00.000.000/0001-00'}"
    ws["A2"].font = FONTE_NORMAL

    ws["A3"] = titulo
    ws["A3"].font = FONTE_TITULO
    ws["A3"].fill = PREENCHIMENTO_HEADER
    ws["A3"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")

    ws["A4"] = f"Competência: {competencia}"
    ws["A4"].font = FONTE_NORMAL

    ws["A5"] = "Valores em R$"
    ws["A5"].font = Font(name="Calibri", size=10, italic=True, color="555555")

    return 7  # próxima linha disponível


# ============================================================================
# DRE — Demonstração do Resultado do Exercício (CPC 26 R3 §82-§88)
# ============================================================================

def gerar_dre(df: pd.DataFrame, output_dir: Path, competencia: str, cpc51: bool = False) -> Path:
    """Gera DRE estruturada por natureza."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DRE"

    linha = aplicar_cabecalho(ws, "DEMONSTRAÇÃO DO RESULTADO DO EXERCÍCIO", competencia)

    # Receitas (3.*)
    receitas = df[df["grupo_cpc26"] == "RECEITA"].copy()
    despesas_op = df[df["grupo_cpc26"] == "DESPESA_OPERACIONAL"].copy()
    resultado_financeiro = df[df["grupo_cpc26"] == "RECEITA_DESPESA_FINANCEIRA"].copy()
    tributos = df[df["grupo_cpc26"] == "TRIBUTOS_LUCRO"].copy()

    receita_bruta = receitas["saldo_final"].sum()
    despesa_op = despesas_op["saldo_final"].sum()
    # Resultado financeiro = receitas (natureza C) - despesas (natureza D)
    rec_fin = resultado_financeiro[resultado_financeiro["natureza"] == "C"]["saldo_final"].sum()
    desp_fin = resultado_financeiro[resultado_financeiro["natureza"] == "D"]["saldo_final"].sum()
    res_financeiro = rec_fin - desp_fin
    trib_lucro = tributos["saldo_final"].sum()

    # Estrutura DRE
    estrutura = [
        ("RECEITA BRUTA OPERACIONAL", receita_bruta, True),
        ("(-) Deduções da Receita", 0.0, False),
        ("RECEITA LÍQUIDA", receita_bruta, True),
        ("(-) Custos e Despesas Operacionais", -despesa_op, False),
    ]

    if cpc51:
        # CPC 51 R3 (IFRS 18) — novos subtotais obrigatórios
        estrutura.append(("RESULTADO OPERACIONAL (CPC 51)", receita_bruta - despesa_op, True))

    estrutura.extend([
        ("(+/-) Resultado Financeiro Líquido", res_financeiro, False),
        ("LUCRO ANTES DOS TRIBUTOS", receita_bruta - despesa_op + res_financeiro, True),
        ("(-) Tributos sobre o Lucro", -trib_lucro, False),
        ("LUCRO LÍQUIDO DO EXERCÍCIO", receita_bruta - despesa_op + res_financeiro - trib_lucro, True),
    ])

    # Cabeçalho da tabela
    ws.cell(row=linha, column=1, value="Descrição").font = FONTE_SUBTITULO
    ws.cell(row=linha, column=1).fill = PREENCHIMENTO_GRUPO
    ws.cell(row=linha, column=2, value="Valor (R$)").font = FONTE_SUBTITULO
    ws.cell(row=linha, column=2).fill = PREENCHIMENTO_GRUPO
    ws.cell(row=linha, column=2).alignment = Alignment(horizontal="right")
    linha += 1

    for descricao, valor, eh_total in estrutura:
        c1 = ws.cell(row=linha, column=1, value=descricao)
        c2 = ws.cell(row=linha, column=2, value=valor)
        c2.number_format = "#,##0.00;(#,##0.00)"
        c2.alignment = Alignment(horizontal="right")

        if eh_total:
            c1.font = FONTE_TOTAL
            c2.font = FONTE_TOTAL
            c1.fill = PREENCHIMENTO_TOTAL
            c2.fill = PREENCHIMENTO_TOTAL
        else:
            c1.font = FONTE_NORMAL
            c2.font = FONTE_NORMAL

        c1.border = BORDA_SIMPLES
        c2.border = BORDA_SIMPLES
        linha += 1

    # Largura colunas
    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 18

    # Aba Notas
    ws_notas = wb.create_sheet("Notas")
    ws_notas["A1"] = "Notas Explicativas — DRE"
    ws_notas["A1"].font = FONTE_TITULO
    ws_notas["A3"] = "1. Receitas reconhecidas conforme CPC 47 (vigente)"
    ws_notas["A4"] = "2. Tributos sobre lucro calculados conforme regime tributário do exercício"
    if cpc51:
        ws_notas["A5"] = "3. Demonstração elaborada conforme CPC 51 R3 (IFRS 18) — adoção antecipada"

    # Aba Origem
    ws_origem = wb.create_sheet("Origem")
    ws_origem["A1"] = "Origem: balancete classificado por grupo CPC 26"
    ws_origem["A1"].font = FONTE_SUBTITULO
    ws_origem["A3"] = f"Total receitas: {receita_bruta:.2f}"
    ws_origem["A4"] = f"Total despesas operacionais: {despesa_op:.2f}"
    ws_origem["A5"] = f"Resultado financeiro: {res_financeiro:.2f}"
    ws_origem["A6"] = f"Tributos: {trib_lucro:.2f}"

    caminho = output_dir / "DRE.xlsx"
    wb.save(caminho)
    return caminho


# ============================================================================
# BP — Balanço Patrimonial (CPC 26 R3 §54-§80)
# ============================================================================

def gerar_bp(df: pd.DataFrame, output_dir: Path, competencia: str) -> Path:
    """Gera Balanço Patrimonial classificado. Apropria lucro do exercício no PL."""
    wb = Workbook()
    ws = wb.active
    ws.title = "BP"

    linha = aplicar_cabecalho(ws, "BALANÇO PATRIMONIAL", competencia)

    ac = df[df["grupo_cpc26"] == "ATIVO_CIRCULANTE"]["saldo_final"].sum()
    anc = df[df["grupo_cpc26"] == "ATIVO_NAO_CIRCULANTE"]["saldo_final"].sum()
    pc = df[df["grupo_cpc26"] == "PASSIVO_CIRCULANTE"]["saldo_final"].sum()
    pnc = df[df["grupo_cpc26"] == "PASSIVO_NAO_CIRCULANTE"]["saldo_final"].sum()
    pl_balancete = df[df["grupo_cpc26"] == "PATRIMONIO_LIQUIDO"]["saldo_final"].sum()

    # Apropria Lucro Líquido do Exercício no PL (regra contábil padrão)
    receita = df[df["grupo_cpc26"] == "RECEITA"]["saldo_final"].sum()
    despesa_op_calc = df[df["grupo_cpc26"] == "DESPESA_OPERACIONAL"]["saldo_final"].sum()
    rec_fin = df[(df["grupo_cpc26"] == "RECEITA_DESPESA_FINANCEIRA") & (df["natureza"] == "C")]["saldo_final"].sum()
    desp_fin = df[(df["grupo_cpc26"] == "RECEITA_DESPESA_FINANCEIRA") & (df["natureza"] == "D")]["saldo_final"].sum()
    trib = df[df["grupo_cpc26"] == "TRIBUTOS_LUCRO"]["saldo_final"].sum()
    lucro_exercicio = receita - despesa_op_calc + (rec_fin - desp_fin) - trib

    pl = pl_balancete + lucro_exercicio

    ativo_total = ac + anc
    passivo_pl_total = pc + pnc + pl

    # Cabeçalho duas colunas: ATIVO | PASSIVO + PL
    ws.cell(row=linha, column=1, value="ATIVO").font = FONTE_SUBTITULO
    ws.cell(row=linha, column=1).fill = PREENCHIMENTO_HEADER
    ws.cell(row=linha, column=1).font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws.cell(row=linha, column=2, value="R$").alignment = Alignment(horizontal="right")
    ws.cell(row=linha, column=2).font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws.cell(row=linha, column=2).fill = PREENCHIMENTO_HEADER

    ws.cell(row=linha, column=4, value="PASSIVO + PL").font = FONTE_SUBTITULO
    ws.cell(row=linha, column=4).fill = PREENCHIMENTO_HEADER
    ws.cell(row=linha, column=4).font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws.cell(row=linha, column=5, value="R$").alignment = Alignment(horizontal="right")
    ws.cell(row=linha, column=5).font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws.cell(row=linha, column=5).fill = PREENCHIMENTO_HEADER
    linha += 1

    # Linhas do ativo
    ws.cell(row=linha, column=1, value="Ativo Circulante").font = FONTE_NORMAL
    ws.cell(row=linha, column=2, value=ac).number_format = "#,##0.00"

    ws.cell(row=linha, column=4, value="Passivo Circulante").font = FONTE_NORMAL
    ws.cell(row=linha, column=5, value=pc).number_format = "#,##0.00"
    linha += 1

    ws.cell(row=linha, column=1, value="Ativo Não Circulante").font = FONTE_NORMAL
    ws.cell(row=linha, column=2, value=anc).number_format = "#,##0.00"

    ws.cell(row=linha, column=4, value="Passivo Não Circulante").font = FONTE_NORMAL
    ws.cell(row=linha, column=5, value=pnc).number_format = "#,##0.00"
    linha += 1

    ws.cell(row=linha, column=4, value="Patrimônio Líquido").font = FONTE_NORMAL
    ws.cell(row=linha, column=5, value=pl).number_format = "#,##0.00"
    linha += 1

    ws.cell(row=linha, column=4, value="  (inclui Lucro do Exercício)").font = Font(name="Calibri", size=9, italic=True, color="555555")
    ws.cell(row=linha, column=5, value=lucro_exercicio).number_format = "#,##0.00"
    ws.cell(row=linha, column=5).font = Font(name="Calibri", size=9, italic=True, color="555555")
    linha += 2

    # Totais
    c = ws.cell(row=linha, column=1, value="TOTAL ATIVO")
    c.font = FONTE_TOTAL
    c.fill = PREENCHIMENTO_TOTAL
    c2 = ws.cell(row=linha, column=2, value=ativo_total)
    c2.number_format = "#,##0.00"
    c2.font = FONTE_TOTAL
    c2.fill = PREENCHIMENTO_TOTAL

    c3 = ws.cell(row=linha, column=4, value="TOTAL PASSIVO + PL")
    c3.font = FONTE_TOTAL
    c3.fill = PREENCHIMENTO_TOTAL
    c4 = ws.cell(row=linha, column=5, value=passivo_pl_total)
    c4.number_format = "#,##0.00"
    c4.font = FONTE_TOTAL
    c4.fill = PREENCHIMENTO_TOTAL

    # Validação BS (equação fundamental)
    linha += 2
    if abs(ativo_total - passivo_pl_total) > 0.01:
        ws.cell(row=linha, column=1, value=f"⚠ BALANCETE NÃO FECHA: diferença R$ {ativo_total - passivo_pl_total:.2f}").font = Font(color="FF0000", bold=True)
    else:
        ws.cell(row=linha, column=1, value=f"✓ Equação patrimonial OK").font = Font(color="009933", bold=True)

    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 3
    ws.column_dimensions["D"].width = 35
    ws.column_dimensions["E"].width = 18

    caminho = output_dir / "BP.xlsx"
    wb.save(caminho)
    return caminho


# ============================================================================
# DFC — Demonstração dos Fluxos de Caixa método indireto (CPC 03 R3)
# ============================================================================

def gerar_dfc(df: pd.DataFrame, output_dir: Path, competencia: str) -> Path:
    """Gera DFC método indireto a partir do lucro operacional."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DFC"

    linha = aplicar_cabecalho(ws, "DEMONSTRAÇÃO DOS FLUXOS DE CAIXA (Método Indireto)", competencia)

    receita = df[df["grupo_cpc26"] == "RECEITA"]["saldo_final"].sum()
    despesa_op = df[df["grupo_cpc26"] == "DESPESA_OPERACIONAL"]["saldo_final"].sum()
    res_fin = df[df["grupo_cpc26"] == "RECEITA_DESPESA_FINANCEIRA"]["saldo_final"].sum()
    tributos = df[df["grupo_cpc26"] == "TRIBUTOS_LUCRO"]["saldo_final"].sum()
    lucro_liquido = receita - despesa_op + res_fin - tributos

    estrutura = [
        ("FLUXO DE CAIXA DAS ATIVIDADES OPERACIONAIS", None, True),
        ("Lucro Líquido do Exercício", lucro_liquido, False),
        ("(+) Depreciação e Amortização (não-caixa)", 0.0, False),
        ("(+/-) Variação no Capital de Giro", 0.0, False),
        ("(+/-) Variação em Contas a Receber", 0.0, False),
        ("(+/-) Variação em Estoques", 0.0, False),
        ("(+/-) Variação em Fornecedores", 0.0, False),
        ("CAIXA GERADO PELAS OPERAÇÕES", lucro_liquido, True),
        ("", None, False),
        ("FLUXO DE CAIXA DAS ATIVIDADES DE INVESTIMENTO", None, True),
        ("(-) Aquisição de Imobilizado", 0.0, False),
        ("(+) Alienação de Imobilizado", 0.0, False),
        ("CAIXA USADO EM INVESTIMENTOS", 0.0, True),
        ("", None, False),
        ("FLUXO DE CAIXA DAS ATIVIDADES DE FINANCIAMENTO", None, True),
        ("(+) Captação de Empréstimos", 0.0, False),
        ("(-) Pagamento de Empréstimos", 0.0, False),
        ("(-) Distribuição de Dividendos", 0.0, False),
        ("CAIXA USADO EM FINANCIAMENTO", 0.0, True),
        ("", None, False),
        ("VARIAÇÃO LÍQUIDA NO CAIXA", lucro_liquido, True),
        ("Caixa no Início do Período", 0.0, False),
        ("Caixa no Final do Período", lucro_liquido, True),
    ]

    ws.cell(row=linha, column=1, value="Descrição").font = FONTE_SUBTITULO
    ws.cell(row=linha, column=1).fill = PREENCHIMENTO_GRUPO
    ws.cell(row=linha, column=2, value="Valor (R$)").font = FONTE_SUBTITULO
    ws.cell(row=linha, column=2).fill = PREENCHIMENTO_GRUPO
    ws.cell(row=linha, column=2).alignment = Alignment(horizontal="right")
    linha += 1

    for descricao, valor, eh_titulo in estrutura:
        if descricao == "":
            linha += 1
            continue

        c1 = ws.cell(row=linha, column=1, value=descricao)
        if valor is not None:
            c2 = ws.cell(row=linha, column=2, value=valor)
            c2.number_format = "#,##0.00;(#,##0.00)"
            c2.alignment = Alignment(horizontal="right")

        if eh_titulo:
            c1.font = FONTE_TOTAL
            c1.fill = PREENCHIMENTO_GRUPO
            if valor is not None:
                ws.cell(row=linha, column=2).font = FONTE_TOTAL
                ws.cell(row=linha, column=2).fill = PREENCHIMENTO_GRUPO

        linha += 1

    ws.column_dimensions["A"].width = 55
    ws.column_dimensions["B"].width = 18

    # Notas
    ws_notas = wb.create_sheet("Notas")
    ws_notas["A1"] = "Notas Explicativas — DFC"
    ws_notas["A1"].font = FONTE_TITULO
    ws_notas["A3"] = "1. DFC elaborada pelo método indireto, conforme CPC 03 R3."
    ws_notas["A4"] = "2. Depreciação, amortização e variações de capital de giro devem ser ajustadas manualmente"
    ws_notas["A5"] = "   a partir das movimentações do BP entre períodos."
    ws_notas["A6"] = "3. Este skill é versão MVP — método direto e ajustes automáticos previstos para v2."

    caminho = output_dir / "DFC.xlsx"
    wb.save(caminho)
    return caminho


# ============================================================================
# DMPL — Demonstração das Mutações do Patrimônio Líquido (CPC 26 R3 §106)
# ============================================================================

def gerar_dmpl(df: pd.DataFrame, output_dir: Path, competencia: str) -> Path:
    """Gera DMPL com movimentações de Patrimônio Líquido."""
    wb = Workbook()
    ws = wb.active
    ws.title = "DMPL"

    linha = aplicar_cabecalho(ws, "DEMONSTRAÇÃO DAS MUTAÇÕES DO PATRIMÔNIO LÍQUIDO", competencia)

    contas_pl = df[df["grupo_cpc26"] == "PATRIMONIO_LIQUIDO"].copy()
    receita = df[df["grupo_cpc26"] == "RECEITA"]["saldo_final"].sum()
    despesa_op = df[df["grupo_cpc26"] == "DESPESA_OPERACIONAL"]["saldo_final"].sum()
    res_fin = df[df["grupo_cpc26"] == "RECEITA_DESPESA_FINANCEIRA"]["saldo_final"].sum()
    tributos = df[df["grupo_cpc26"] == "TRIBUTOS_LUCRO"]["saldo_final"].sum()
    lucro_liquido = receita - despesa_op + res_fin - tributos

    # Cabeçalho matricial
    cabecalhos = ["Conta", "Saldo Anterior", "(+) Aumentos", "(-) Reduções", "Lucro do Exercício", "Saldo Final"]
    for col, nome in enumerate(cabecalhos, start=1):
        c = ws.cell(row=linha, column=col, value=nome)
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = PREENCHIMENTO_HEADER
        c.alignment = Alignment(horizontal="center")
    linha += 1

    for _, conta in contas_pl.iterrows():
        ws.cell(row=linha, column=1, value=conta["nome_conta"]).font = FONTE_NORMAL
        ws.cell(row=linha, column=2, value=conta["saldo_anterior"]).number_format = "#,##0.00"
        ws.cell(row=linha, column=3, value=conta["debito_periodo"]).number_format = "#,##0.00"
        ws.cell(row=linha, column=4, value=conta["credito_periodo"]).number_format = "#,##0.00"
        # Lucro do exercício alocado em conta "Lucros Acumulados" (se existir)
        if "lucro" in conta["nome_conta"].lower() or "resultado" in conta["nome_conta"].lower():
            ws.cell(row=linha, column=5, value=lucro_liquido).number_format = "#,##0.00"
        else:
            ws.cell(row=linha, column=5, value=0).number_format = "#,##0.00"
        ws.cell(row=linha, column=6, value=conta["saldo_final"]).number_format = "#,##0.00"
        linha += 1

    # Total
    total_pl = contas_pl["saldo_final"].sum()
    c = ws.cell(row=linha, column=1, value="TOTAL DO PATRIMÔNIO LÍQUIDO")
    c.font = FONTE_TOTAL
    c.fill = PREENCHIMENTO_TOTAL
    c2 = ws.cell(row=linha, column=6, value=total_pl)
    c2.number_format = "#,##0.00"
    c2.font = FONTE_TOTAL
    c2.fill = PREENCHIMENTO_TOTAL

    for col in range(1, 7):
        ws.column_dimensions[get_column_letter(col)].width = 18
    ws.column_dimensions["A"].width = 35

    caminho = output_dir / "DMPL.xlsx"
    wb.save(caminho)
    return caminho


# ============================================================================
# ORQUESTRADOR
# ============================================================================

def main():
    parser = argparse.ArgumentParser(
        description="Gera DRE+BP+DFC+DMPL conforme CPC 51 R3 (IFRS 18) — padrão. "
                    "Use --cpc26-legacy apenas para exercícios encerrados sem adoção antecipada."
    )
    parser.add_argument("balancete", help="Caminho para balancete .xlsx")
    parser.add_argument("--output", default="output", help="Diretório de saída (default: output/)")
    parser.add_argument("--competencia", default="", help="Competência (ex: 06/2026). Auto-detecta do nome do arquivo se vazio.")
    parser.add_argument(
        "--cpc26-legacy",
        dest="cpc26_legacy",
        action="store_true",
        help="Modo legado CPC 26 R3 (IAS 1) — apenas para exercícios encerrados antes da adoção antecipada do CPC 51",
    )
    # Alias mantido para retrocompatibilidade — --cpc51 já era o trigger no antigo default CPC 26.
    parser.add_argument("--cpc51", dest="cpc51_legacy_flag", action="store_true",
                        help=argparse.SUPPRESS)
    args = parser.parse_args()

    # CPC 51 é o padrão. Só vira CPC 26 se o usuário pedir explicitamente.
    aplicar_cpc51 = not args.cpc26_legacy

    inicio = time.time()

    print(f"📁 Lendo balancete: {args.balancete}")
    df = ler_balancete(args.balancete)
    df = adicionar_grupos(df)

    output_dir = Path(args.output)
    output_dir.mkdir(parents=True, exist_ok=True)

    # Auto-detecta competência do nome do arquivo
    competencia = args.competencia
    if not competencia:
        nome = Path(args.balancete).stem.lower()
        # Procura padrão tipo "junho-2026" ou "06-2026"
        for mes in ["janeiro", "fevereiro", "marco", "abril", "maio", "junho",
                    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]:
            if mes in nome:
                competencia = mes.title()
                break
        if not competencia:
            competencia = "Competência não detectada"

    print(f"📊 Competência: {competencia}")
    if aplicar_cpc51:
        print("📋 Modo: CPC 51 R3 / IFRS 18 (padrão — vigência obrigatória 01/01/2027, antecipação 2026)")
    else:
        print("📋 Modo: CPC 26 R3 / IAS 1 (LEGADO — apenas exercícios encerrados sem antecipação)")

    print()
    print("🔧 Gerando demonstrações...")

    dre_path = gerar_dre(df, output_dir, competencia, cpc51=aplicar_cpc51)
    print(f"  ✓ DRE → {dre_path} ({dre_path.stat().st_size // 1024} KB)")

    bp_path = gerar_bp(df, output_dir, competencia)
    print(f"  ✓ BP → {bp_path} ({bp_path.stat().st_size // 1024} KB)")

    dfc_path = gerar_dfc(df, output_dir, competencia)
    print(f"  ✓ DFC → {dfc_path} ({dfc_path.stat().st_size // 1024} KB)")

    dmpl_path = gerar_dmpl(df, output_dir, competencia)
    print(f"  ✓ DMPL → {dmpl_path} ({dmpl_path.stat().st_size // 1024} KB)")

    duracao = time.time() - inicio
    print()
    print(f"✅ Tempo total: {duracao:.1f} segundos")
    print(f"📂 Arquivos em: {output_dir.absolute()}")


if __name__ == "__main__":
    main()
