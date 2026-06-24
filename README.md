# demonstracoes-cpc26 — skill CPC 51 (IFRS 18) + CPC 26 legado

> ⚠️ **Atenção:** o nome do repo é histórico. Esta skill agora gera demonstrações no padrão **CPC 51 R3 (IFRS 18 — Apresentação e Divulgação)** por padrão — vigência obrigatória **01/01/2027**, com adoção antecipada permitida em **2026**. O modelo CPC 26 R3 (norma anterior, IAS 1) continua disponível como `--cpc26-legacy` para exercícios encerrados sem adoção antecipada.

Solta o balancete na pasta. Sai **DRE em 3 categorias CPC 51 + BP + DFC + DMPL + reconciliação de MPMs** prontos em 60 segundos.

Skill do Claude Code que gera as demonstrações contábeis brasileiras (DRE estruturada em Operacional/Investimento/Financiamento, Balanço Patrimonial, DFC método indireto, DMPL e reconciliação de Management Performance Measures) a partir de um balancete `.xlsx`, com fórmulas vivas e formatação ABNT + CFC.

Construído por contador, pra contador.

## O problema

Toda competência, o ciclo se repete:

1. Abre o balancete no Excel
2. Reorganiza por grupo
3. Aplica fórmulas pra DRE
4. Calcula DFC indireta na unha
5. Monta DMPL com todas movimentações de PL
6. Confere se ATIVO = PASSIVO + PL
7. **Agora também:** classifica receita/despesa em 3 categorias CPC 51 (operacional, investimento, financiamento) e reconcilia MPMs

**Tempo médio: 6 horas por cliente.** Multiplica por 50 clientes = 2 dias úteis/mês perdidos.

## A solução

Um skill modular que faz tudo isso automaticamente, em 47 segundos por cliente, já no novo padrão CPC 51 (IFRS 18).

```bash
python scripts/gerar_dfs.py balancete-junho-2026.xlsx
```

Saída padrão (modelo CPC 51 R3):

```
output/
├── DRE.xlsx       — 3 categorias CPC 51 + 2 subtotais novos (Resultado Operacional, Resultado antes Financ. e Tributos)
├── BP.xlsx        — Balanço Patrimonial, CPC 51 R3 §76-§79
├── DFC.xlsx       — Fluxo de Caixa indireto, CPC 03 R3
├── DMPL.xlsx      — Mutações do PL, CPC 51 R3 §103
└── MPMs.xlsx      — Reconciliação de MPMs com medidas GAAP, CPC 51 R3 §122-§128
```

## O que o CPC 51 R3 (IFRS 18) muda

### 1. DRE em 3 categorias obrigatórias

| Categoria | O que entra |
|---|---|
| **Operacional** | Vendas, CMV, comercial, administrativo, outras operacionais |
| **Investimento** | Equivalência patrimonial, dividendos recebidos, ganho/perda em investimentos |
| **Financiamento** | Juros sobre empréstimos, variação cambial de dívida, JCP |

### 2. Dois subtotais novos

```
(=) Resultado Operacional
(±) Resultado de Investimentos
(=) Resultado antes do Financiamento e Tributos    ← NOVO subtotal CPC 51
(±) Resultado de Financiamento
(=) Resultado antes dos Tributos
(±) IR e CSLL
(=) Resultado Líquido do Exercício
```

### 3. Reconciliação obrigatória de MPMs

Toda métrica não-GAAP divulgada pela administração (EBITDA, EBIT ajustado, Lucro Recorrente) deve ser reconciliada com a medida GAAP mais próxima, mostrando cada ajuste e seu efeito tributário (§122-§128).

### 4. Agregação/desagregação útil

CPC 51 R3 §41-§44 exige nível de detalhamento que permita comparabilidade. A skill aplica heurística automática + emite warning para itens duvidosos.

## Instalação rápida

```bash
git clone https://github.com/SimplesficaErp/demonstracoes-cpc26-skill.git
cd demonstracoes-cpc26-skill
pip install pandas openpyxl
```

## Uso

### Forma 1 — Comando direto (padrão CPC 51 / IFRS 18)

```bash
python scripts/gerar_dfs.py path/to/balancete-junho-2026.xlsx
```

Aplica automaticamente o modelo CPC 51 R3 (IFRS 18) — recomendado para 2026 (adoção antecipada) e obrigatório a partir de 01/01/2027.

### Forma 2 — Modo legado CPC 26 R3 (apenas exercícios encerrados sem adoção antecipada)

```bash
python scripts/gerar_dfs.py balancete.xlsx --cpc26-legacy
```

Use apenas se a entidade está encerrando exercício 2025 ou anterior sem antecipar o CPC 51.

### Forma 3 — Via hook automático

Copia `hooks/post-tool-use.sh` para `.claude/hooks/` do teu projeto e dá permissão:

```bash
mkdir -p .claude/hooks
cp hooks/post-tool-use.sh .claude/hooks/
chmod +x .claude/hooks/post-tool-use.sh
```

A partir daí, qualquer arquivo `balancete-*.xlsx` que aparecer na pasta monitorada vai disparar o skill sozinho.

### Forma 4 — Como skill nativo do Claude Code

Copia a pasta inteira para `.claude/skills/demonstracoes-cpc26/` do teu projeto. O Claude vai detectar o `SKILL.md` e ativar automaticamente quando reconhecer os triggers (`balancete`, `DRE`, `IFRS 18`, `CPC 51`, `fechar competência`, etc.).

## Formato esperado do balancete

Planilha `.xlsx` com aba única e estas colunas (em qualquer ordem):

| codigo_conta | nome_conta | natureza | saldo_anterior | debito_periodo | credito_periodo | saldo_final |
|---|---|---|---|---|---|---|
| 1.1.01.001 | Caixa | D | 1000.00 | 5000.00 | 3500.00 | 2500.00 |
| 1.1.02.001 | Bancos | D | 50000.00 | 80000.00 | 60000.00 | 70000.00 |
| ... | ... | ... | ... | ... | ... | ... |

Aceita variações de nome de coluna (ex: `conta`, `descricao`, `saldo_inicial`, `saldo`) — o parser normaliza.

## Mapeamento de prefixos — CPC 51 R3 (padrão)

| Prefixo | Categoria CPC 51 | Onde aparece |
|---|---|---|
| `1.1.*` | Ativo Circulante | BP |
| `1.2.*` | Ativo Não Circulante | BP |
| `2.1.*` | Passivo Circulante | BP |
| `2.2.*` | Passivo Não Circulante | BP |
| `2.3.*` | Patrimônio Líquido | BP + DMPL |
| `3.1.*` | Receita Operacional | DRE — Operacional |
| `3.2.*` | Custos (CMV/CSP) | DRE — Operacional |
| `3.3.*` | Despesas Operacionais (comercial/admin) | DRE — Operacional |
| `3.4.*` | Outras Operacionais | DRE — Operacional |
| `4.1.*` | Equivalência Patrimonial | DRE — Investimento |
| `4.2.*` | Dividendos Recebidos | DRE — Investimento |
| `4.3.*` | Ganho/Perda em Investimentos | DRE — Investimento |
| `5.1.*` | Despesas Financeiras (juros, VC passiva) | DRE — Financiamento |
| `5.2.*` | Receitas Financeiras (aplicações, JCP) | DRE — Financiamento |
| `6.*` | IR + CSLL | DRE — após Resultado antes dos Tributos |

> Se o plano de contas tem só 1 nível em `3.*`, `4.*`, `5.*`, a skill aplica heurística por palavras-chave do nome de conta + emite warning pedindo revisão humana.

## Mapeamento legado — CPC 26 R3 (com `--cpc26-legacy`)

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

## Validações automáticas (FAIL FAST)

- Soma de débitos = soma de créditos
- ATIVO = PASSIVO + PL (mostrado em vermelho no BP se quebrar)
- Aviso se algum prefixo de conta não bate com mapeamento padrão
- Verifica se todas colunas obrigatórias estão presentes
- **CPC 51:** Resultado Operacional + Resultado antes Financiamento bate com soma das categorias
- **CPC 51:** MPM declarado SEM reconciliação → PARAR

## Norma de referência

| Norma | Vigência | Status nesta skill |
|---|---|---|
| **CPC 51 R3 / IFRS 18** — Apresentação e Divulgação | 01/01/2027 obrigatório; antecipação permitida em 2026 | **Padrão (default)** |
| **CPC 26 R3 / IAS 1** — Apresentação | Até 31/12/2026 sem antecipação | Modo legado (`--cpc26-legacy`) |
| **CPC 03 R3 / IAS 7** — DFC | Vigente | Aplicado (método indireto) |
| **CPC 36 / IFRS 10** — Consolidação | Vigente | Não implementado (roadmap) |

## Limitações conhecidas

- DFC método direto não implementado — só indireto
- Tributos diferidos não calculados (input manual)
- Sem consolidação multi-empresa (CPC 36)
- Heurística CPC 51 precisa revisão humana se plano de contas é raso
- Notas explicativas com placeholders genéricos

## Roadmap

- [ ] v2.1 — DFC método direto opcional
- [ ] v2.2 — Tributos diferidos automáticos
- [ ] v2.3 — Notas explicativas geradas via IA (Claude) com agregação/desagregação CPC 51
- [ ] v3.0 — Consolidação multi-empresa (CPC 36)
- [ ] v3.1 — PDF assinado digitalmente (ICP-Brasil)

## Quem fez

[Misael Holanda Neto](https://newledger.com.br) — Contador há 23 anos, dev. Criador do Newledger Pro, AuditCash, Simplesfica, OpenFinance Portal e IRPF Pro.

Atende distribuidora de medicamento, cosmético, veterinária, lojas e restaurantes via infraestrutura própria.

## Licença

MIT. Use, modifique, distribua. Atribuição apreciada mas não exigida.

## Quer mais skills assim?

Comenta `CPC 51` no [Instagram @misaelholandaia](https://instagram.com/misaelholandaia) ou abre uma issue aqui.
