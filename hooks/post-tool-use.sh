#!/bin/bash
# .claude/hooks/post-tool-use.sh
# Dispara o skill demonstracoes-cpc26 automaticamente quando um arquivo
# balancete-*.xlsx chega na pasta monitorada.
#
# Instalação:
#   1. Copia este arquivo para .claude/hooks/post-tool-use.sh do teu projeto
#   2. Dá permissão: chmod +x .claude/hooks/post-tool-use.sh
#   3. Garante que o skill demonstracoes-cpc26/ está em .claude/skills/
#
# Uso manual:
#   ./post-tool-use.sh /caminho/balancete-junho-2026.xlsx

set -euo pipefail

FILE="${1:-}"

if [[ -z "$FILE" ]]; then
  echo "[hook] Sem arquivo passado. Saindo silenciosamente."
  exit 0
fi

# Só processa balancetes
if [[ "$FILE" != *balancete*.xlsx ]]; then
  exit 0
fi

# Verifica que arquivo existe
if [[ ! -f "$FILE" ]]; then
  echo "[hook] Arquivo não encontrado: $FILE"
  exit 1
fi

echo "[hook] Detectado balancete: $FILE"
echo "[hook] Disparando skill demonstracoes-cpc26..."

# Localiza o skill
SKILL_DIR="$(dirname "$0")/../skills/demonstracoes-cpc26"
if [[ ! -d "$SKILL_DIR" ]]; then
  # Fallback: procura na pasta global do Claude
  SKILL_DIR="$HOME/.claude/skills/demonstracoes-cpc26"
fi

if [[ ! -d "$SKILL_DIR" ]]; then
  echo "[hook] Skill demonstracoes-cpc26 não encontrado em .claude/skills/ ou ~/.claude/skills/"
  exit 1
fi

# Roda o gerador
python3 "$SKILL_DIR/scripts/gerar_dfs.py" "$FILE" --output "$(dirname "$FILE")/output"

echo "[hook] Demonstrações geradas em $(dirname "$FILE")/output/"
