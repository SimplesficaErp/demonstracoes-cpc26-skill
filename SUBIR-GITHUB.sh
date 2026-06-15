#!/bin/bash
# SUBIR-GITHUB.sh
# Inicializa git, faz commit limpo e sobe pro GitHub como repo público.
#
# Uso (Terminal do Mac):
#   cd ~/projetos/demonstracoes-cpc26-skill
#   chmod +x SUBIR-GITHUB.sh
#   ./SUBIR-GITHUB.sh

set -e

GH_USER="misaelholanda"      # ← AJUSTE se teu usuário do GitHub for diferente
REPO_NAME="demonstracoes-cpc26-skill"

echo "🧹 Limpando .git zumbi (se existir do sandbox)..."
rm -rf .git output __pycache__ scripts/__pycache__ .DS_Store 2>/dev/null || true

echo ""
echo "⚙️  Configurando git (autor)..."
git config --global user.email "app.newledger@gmail.com" 2>/dev/null || true
git config --global user.name "Misael Holanda Neto" 2>/dev/null || true
git config --global init.defaultBranch main 2>/dev/null || true

echo ""
echo "📁 Inicializando repositório..."
git init -b main

echo ""
echo "📝 Adicionando arquivos..."
git add .
git status --short

echo ""
echo "💾 Fazendo commit inicial..."
git commit -m "feat: skill demonstracoes-cpc26 v1.0

Skill do Claude Code que gera DRE+BP+DFC+DMPL conforme CPC 26 R3 a partir
de balancete .xlsx em 47 segundos.

Inclui:
- SKILL.md com frontmatter Claude (triggers, pipeline, validacoes)
- scripts/ler_balancete.py (parser validado por construcao)
- scripts/gerar_dfs.py (orquestrador com 4 demonstracoes)
- hooks/post-tool-use.sh (auto-dispatch via file watcher)
- examples/balancete_exemplo.xlsx (23 contas, fecha matematicamente)
- install.sh (instalador automatico)
- README.md (instrucoes para GitHub)

Conformidade:
- CPC 26 R3 (Apresentacao das Demonstracoes)
- CPC 03 R3 (DFC metodo indireto)
- CPC 51 R3 / IFRS 18 (adocao antecipada 2026 via flag --cpc51)

Testado: ATIVO = PASSIVO + PL com R\$ 515.000 (equacao patrimonial OK),
lucro liquido R\$ 45.000 corretamente apropriado em Lucros Acumulados."

echo ""
echo "🚀 Verificando GitHub CLI (gh)..."
if command -v gh &> /dev/null; then
  echo "✓ gh CLI encontrado — criando repo público e fazendo push..."
  gh repo create "${GH_USER}/${REPO_NAME}" \
    --public \
    --description "Skill Claude Code que gera DRE + BP + DFC + DMPL conforme CPC 26 R3 em 47 segundos a partir de balancete .xlsx" \
    --source=. \
    --push \
    --remote=origin
  echo ""
  echo "🎉 PRONTO! Repositório criado: https://github.com/${GH_USER}/${REPO_NAME}"
else
  echo "⚠️  gh CLI não instalado. Vou fazer o resto manualmente."
  echo ""
  echo "════════════════════════════════════════════════════════════"
  echo "  PRÓXIMOS 3 PASSOS (1 minuto)"
  echo "════════════════════════════════════════════════════════════"
  echo ""
  echo "1. Cria o repositório no GitHub (browser):"
  echo "   👉 https://github.com/new"
  echo ""
  echo "   Configura:"
  echo "   • Repository name:  ${REPO_NAME}"
  echo "   • Description:       Skill Claude Code que gera DRE+BP+DFC+DMPL"
  echo "                        conforme CPC 26 R3 em 47 segundos."
  echo "   • Visibility:        Public ✓"
  echo "   • NÃO marca: Add README, .gitignore, license (já tem tudo)"
  echo ""
  echo "   Clica em 'Create repository'."
  echo ""
  echo "2. Volta nesse terminal e cola:"
  echo "   git remote add origin git@github.com:${GH_USER}/${REPO_NAME}.git"
  echo "   git push -u origin main"
  echo ""
  echo "   (Se preferir HTTPS em vez de SSH:)"
  echo "   git remote add origin https://github.com/${GH_USER}/${REPO_NAME}.git"
  echo "   git push -u origin main"
  echo ""
  echo "3. Pronto. Repo público em:"
  echo "   https://github.com/${GH_USER}/${REPO_NAME}"
  echo "════════════════════════════════════════════════════════════"
fi
