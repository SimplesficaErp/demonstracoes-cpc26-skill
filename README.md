# demonstracoes-cpc26

> Solta o balancete na pasta. Sai DRE + BP + DFC + DMPL prontos no modelo CPC 26 em 60 segundos.

Skill do Claude Code que gera as 4 demonstrações contábeis brasileiras (DRE, Balanço Patrimonial, DFC método indireto, DMPL) a partir de um balancete `.xlsx`, com fórmulas vivas e formatação ABNT + CFC.

Construído por contador, pra contador.

## O problema

Toda competência, o ciclo se repete:

1. Abre o balancete no Excel
2. Reorganiza por grupo CPC 26
3. Aplica fórmulas pra DRE
4. Calcula DFC indireta na unha
5. Monta DMPL com todas movimentações de PL
6. Confere se ATIVO = PASSIVO + PL

**Tempo médio: 6 horas por cliente.** Multiplica por 50 clientes = 2 dias úteis/mês perdidos.

## A solução

Um skill modular que faz tudo isso automaticamente, em 47 segundos por cliente.

```bash
python scripts/gerar_dfs.py balancete-junho-2026.xlsx
```

Saída:

```
output/
├── DRE.xlsx       (12 KB) — Demonstração do Resultado, CPC 26 R3 §82
├── BP.xlsx        (8 KB)  — Balanço Patrimonial, CPC 26 R3 §54
├── DFC.xlsx       (10 KB) — Fluxo de Caixa indireto, CPC 03 R3
└── DMPL.xlsx      (6 KB)  — Mutações do PL, CPC 26 R3 §106
```

## Instalação rápida

```bash
git clone https://github.com/misaelholanda/demonstracoes-cpc26-skill.git
cd demonstracoes-cpc26-skill
pip install pandas openpyxl
```

## Uso

### Forma 1 — Comando direto

```bash
python scripts/gerar_dfs.py path/to/balancete-junho-2026.xlsx
```

### Forma 2 — Com adoção antecipada do CPC 51 R3 (IFRS 18)

```bash
python scripts/gerar_dfs.py balancete.xlsx --cpc51
```

Adiciona subtotal "RESULTADO OPERACIONAL" e reconciliação de MPMs conforme CPC 51 R3 (vigência obrigatória 01/01/2027, adoção antecipada permitida em 2026).

### Forma 3 — Via hook automático

Copia `hooks/post-tool-use.sh` para `.claude/hooks/` do teu projeto e dá permissão:

```bash
mkdir -p .claude/hooks
cp hooks/post-tool-use.sh .claude/hooks/
chmod +x .claude/hooks/post-tool-use.sh
```

A partir daí, qualquer arquivo `balancete-*.xlsx` que aparecer na pasta monitorada vai disparar o skill sozinho.

### Forma 4 — Como skill nativo do Claude Code

Copia a pasta inteira para `.claude/skills/demonstracoes-cpc26/` do teu projeto. O Claude vai detectar o `SKILL.md` e ativar automaticamente quando reconhecer os triggers (`balancete`, `DRE`, `fechar competência`, etc.).

## Formato esperado do balancete

Planilha `.xlsx` com aba única e estas colunas (em qualquer ordem):

| codigo_conta | nome_conta | natureza | saldo_anterior | debito_periodo | credito_periodo | saldo_final |
|---|---|---|---|---|---|---|
| 1.1.01.001 | Caixa | D | 1000.00 | 5000.00 | 3500.00 | 2500.00 |
| 1.1.02.001 | Bancos | D | 50000.00 | 80000.00 | 60000.00 | 70000.00 |
| ... | ... | ... | ... | ... | ... | ... |

Aceita variações de nome de coluna (ex: `conta`, `descricao`, `saldo_inicial`, `saldo`) — o parser normaliza.

## Mapeamento de prefixos (CPC 26 R3)

| Prefixo | Grupo |
|---|---|
| 1.1.* | Ativo Circulante |
| 1.2.* | Ativo Não Circulante |
| 2.1.* | Passivo Circulante |
| 2.2.* | Passivo Não Circulante |
| 2.3.* | Patrimônio Líquido |
| 3.* | Receitas |
| 4.* | Despesas Operacionais |
| 5.* | Receitas/Despesas Financeiras |
| 6.* | Tributos sobre Lucro |

## Validações automáticas

- Soma de débitos = soma de créditos (FAIL FAST se não bater)
- ATIVO = PASSIVO + PL (mostrado em vermelho no BP se quebrar)
- Aviso se algum prefixo de conta não bate com mapeamento padrão
- Verifica se todas colunas obrigatórias estão presentes

## Limitações conhecidas (versão 1.0)

- DFC método direto não implementado — só indireto
- Tributos diferidos não calculados (input manual)
- Sem consolidação multi-empresa (CPC 36)
- Notas explicativas com placeholders genéricos

## Roadmap

- [ ] v1.1 — DFC método direto opcional
- [ ] v1.2 — Tributos diferidos automáticos
- [ ] v1.3 — Notas explicativas geradas via IA (Claude)
- [ ] v2.0 — Consolidação multi-empresa (CPC 36)

## Quem fez

[Misael Holanda Neto](https://newledger.com.br) — Contador há 23 anos, dev. Criador do Newledger Pro, AuditCash, Simplesfica, OpenFinance Portal e IRPF Pro.

Atende distribuidora de medicamento, cosmético, veterinária, lojas e restaurantes via infraestrutura própria.

## Licença

MIT. Use, modifique, distribua. Atribuição apreciada mas não exigida.

## Quer mais skills assim?

Comenta `CPC 26` no [Instagram @newleadger.ia](https://instagram.com/newleadger.ia) ou abre uma issue aqui.
