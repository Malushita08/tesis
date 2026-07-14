#!/usr/bin/env bash
# compile_latex.sh — Compila el proyecto LaTeX con pdflatex + bibtex
# Uso: bash compile_latex.sh <directorio_raiz_del_proyecto>
set -euo pipefail

RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
NC='\033[0m'

PROJECT_DIR="${1:-.}"
cd "$PROJECT_DIR"

echo "=== Compilando proyecto LaTeX ==="
echo "  Directorio: $(pwd)"
echo ""

run_step() {
    local step="$1"
    shift
    echo -e "${YELLOW}[$step]${NC} $*"
    if "$@"; then
        echo -e "${GREEN}[$step OK]${NC}"
    else
        echo -e "${RED}[$step FALLÓ]${NC} Revisa el log: main.log"
        exit 1
    fi
    echo ""
}

# Paso 1: primera pasada pdflatex (genera .aux para bibtex)
run_step "1/4" pdflatex -interaction=nonstopmode -halt-on-error main.tex

# Paso 2: bibtex (procesa la bibliografía)
run_step "2/4" bibtex main

# Paso 3: segunda pasada pdflatex (incorpora referencias)
run_step "3/4" pdflatex -interaction=nonstopmode -halt-on-error main.tex

# Paso 4: tercera pasada pdflatex (resuelve referencias cruzadas)
run_step "4/4" pdflatex -interaction=nonstopmode -halt-on-error main.tex

echo -e "${GREEN}=== Compilación exitosa → main.pdf ===${NC}"
