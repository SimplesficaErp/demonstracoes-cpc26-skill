---
name: demonstracoes-cpc26
description: Gera DRE, BP, DFC e DMPL conforme CPC 26 R3 + CPC 03 R3 a partir de balancete .xlsx. Use SEMPRE que receber um arquivo balancete*.xlsx ou quando o usuário pedir "fechar competência", "gerar demonstrações", "DRE do mês", "balanço", "fluxo de caixa indireto", "DMPL". Aplica padrão CFC + CPC 51 R3 (IFRS 18 vigente 2027) com adoção antecipada permitida em 2026. Triggers — balancete, DRE, BP, balanço, DFC, fluxo de caixa, DMPL, CPC 26, CPC 03, CPC 51, IFRS 18, fechar competência, demonstrações contábeis, fechamento.
---

# Demonstrações CPC 26 — Skill

Recebe um balancete em `.xlsx` e gera as 4 demonstrações contábeis no padrão CFC + CPC 26 R3, com fórmulas vivas e formatação pronta para auditoria.

## Regra Zero — Ler ANTES de executar

```
OBRIGATÓRIO: validar que o balancete tem as colunas:
  - codigo_conta (string com pontos: 1.1.01.001)
  - nome_conta (string)
  - natureza (D ou C)
  - saldo_anterior (decimal)
  - debito_periodo (decimal)
  - credito_periodo (decimal)
  - saldo_final (decimal)

Se faltar qualquer coluna → PARAR e pedir balancete formatado.
```

## O que esta skill gera

| Demonstração | Norma | Output |
|---|---|---|
| **DRE** estruturada por natureza | CPC 26 R3 §82 + §88 | `output/DRE.xlsx` |
| **BP** classificado (AC, ANC, PC, PNC, PL) | CPC 26 R3 §54-§80 | `output/BP.xlsx` |
| **DFC** método indireto | CPC 03 R3 §18-§24 | `output/DFC.xlsx` |
| **DMPL** com todas movimentações de PL | CPC 26 R3 §106 | `output/DMPL.xlsx` |

Todas as 4 com:
- Fórmulas vivas (não valores estáticos)
- Cabeçalho com CNPJ, razão social, competência, regime tributário
- Notas explicativas numeradas
- Formatação ABNT + CFC
- Total ativo = total passivo + PL (validação BS)

## Pipeline de execução

```
1. ler_balancete($input)         → DataFrame validado
2. mapear_contas()               → Mapping conta → grupo CPC 26
3. gerar_dre()                   → output/DRE.xlsx
4. gerar_bp()                    → output/BP.xlsx
5. gerar_dfc()                   → output/DFC.xlsx (a partir de DRE.LucroOperacional + BP)
6. gerar_dmpl()                  → output/DMPL.xlsx
7. validar_balancete_fechado()   → assert ATIVO == PASSIVO + PL
```

## Mapeamento conta → grupo (CPC 26)

| Prefixo conta | Grupo CPC 26 | Onde aparece |
|---|---|---|
| `1.1.*` | Ativo Circulante | BP |
| `1.2.*` | Ativo Não Circulante | BP |
| `2.1.*` | Passivo Circulante | BP |
| `2.2.*` | Passivo Não Circulante | BP |
| `2.3.*` | Patrimônio Líquido | BP + DMPL |
| `3.*` | Receita | DRE |
| `4.*` | Despesa Operacional | DRE |
| `5.*` | Receita/Despesa Financeira | DRE |
| `6.*` | Tributos sobre Lucro | DRE |

## CPC 51 R3 (IFRS 18) — adoção antecipada 2026

A partir de 2026, demonstrações podem seguir o novo modelo do CPC 51 R3 (IFRS 18 vigente obrigatoriamente em 01/01/2027):

- Receita líquida com 3 categorias obrigatórias (operacional, investimento, financiamento)
- 2 subtotais novos no resultado: **Resultado Operacional** e **Resultado antes do financiamento e tributos**
- Reconciliação obrigatória de **MPMs (Management Performance Measures)** — métricas não-GAAP

Para gerar no modelo CPC 51, passar flag `--cpc51` no input do skill.

## Validações obrigatórias (FAIL FAST)

| Check | Falha → |
|---|---|
| Coluna `codigo_conta` presente | PARAR — pedir balancete formatado |
| Soma débitos = soma créditos | PARAR — balancete não fecha |
| ATIVO == PASSIVO + PL | PARAR — equação patrimonial quebrada |
| Sem conta em prefixo desconhecido | WARNING — pedir mapeamento manual |
| Data de implantação anterior à competência | PARAR — período inválido |

## Como rodar

```bash
# Diretamente
python scripts/gerar_dfs.py path/to/balancete-junho-2026.xlsx

# Via hook (automático quando arquivo balancete-*.xlsx é salvo)
.claude/hooks/post-tool-use.sh path/to/balancete-junho-2026.xlsx

# Com CPC 51 (IFRS 18 antecipado)
python scripts/gerar_dfs.py balancete.xlsx --cpc51
```

## Output esperado

```
output/
├── DRE.xlsx       (Demonstração do Resultado do Exercício)
├── BP.xlsx        (Balanço Patrimonial)
├── DFC.xlsx       (Demonstração dos Fluxos de Caixa)
└── DMPL.xlsx      (Demonstração das Mutações do Patrimônio Líquido)
```

Cada arquivo com:
- Aba `Demonstração` (formatada)
- Aba `Notas` (explicativas)
- Aba `Origem` (referência ao balancete)

## Limites conhecidos

- Aceita 1 competência por vez (não consolida múltiplas empresas)
- Requer plano de contas alinhado com CFC (10 dígitos, separadores por ponto)
- Não calcula tributos diferidos automaticamente (input manual)
- DFC método direto não implementado nesta versão

## Próximas versões

- [ ] Suporte a multi-tenant (várias empresas no mesmo balancete)
- [ ] DFC método direto
- [ ] Tributos diferidos calculados automaticamente
- [ ] Notas explicativas auto-geradas via IA
- [ ] Consolidação CPC 36
