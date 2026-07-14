#!/usr/bin/env bash
# check_deps.sh — Valida e instala prerequisites para el agente word-to-latex
set -euo pipefail

RED='\033[0;31m'
GREEN='\033[0;32m'
YELLOW='\033[1;33m'
NC='\033[0m'

ok()   { echo -e "${GREEN}[OK]${NC}    $1"; }
warn() { echo -e "${YELLOW}[WARN]${NC}  $1"; }
fail() { echo -e "${RED}[ERROR]${NC} $1"; }

echo "=== Validando prerequisites ==="

# ── pdflatex ──────────────────────────────────────────────────────────────────
if command -v pdflatex &>/dev/null; then
    ok "pdflatex encontrado: $(pdflatex --version | head -1)"
else
    fail "pdflatex no está instalado."
    echo ""
    echo "  Instalar MacTeX (macOS, ~4GB):"
    echo "    https://www.tug.org/mactex/mactex-download.html"
    echo ""
    echo "  O BasicTeX (macOS, ~100MB — versión mínima):"
    echo "    https://www.tug.org/mactex/morepackages.html"
    echo ""
    echo "  O TeX Live (Linux):"
    echo "    sudo apt-get install texlive-full"
    echo ""
    exit 1
fi

# ── bibtex ────────────────────────────────────────────────────────────────────
if command -v bibtex &>/dev/null; then
    ok "bibtex encontrado"
else
    fail "bibtex no encontrado. Viene incluido con MacTeX/TeX Live."
    exit 1
fi

# ── python3 ───────────────────────────────────────────────────────────────────
if command -v python3 &>/dev/null; then
    ok "python3 encontrado: $(python3 --version)"
else
    fail "python3 no está instalado."
    echo ""
    echo "  Instalar via Homebrew (macOS):"
    echo "    brew install python"
    echo ""
    echo "  O descargar desde:"
    echo "    https://www.python.org/downloads/"
    echo ""
    exit 1
fi

# ── python-docx ───────────────────────────────────────────────────────────────
if python3 -c "import docx" &>/dev/null; then
    ok "python-docx encontrado"
else
    warn "python-docx no encontrado. Instalando..."
    if python3 -m pip install python-docx --quiet; then
        ok "python-docx instalado correctamente"
    else
        fail "No se pudo instalar python-docx. Intenta manualmente: pip install python-docx"
        exit 1
    fi
fi

# ── Pillow ────────────────────────────────────────────────────────────────────
if python3 -c "import PIL" &>/dev/null; then
    ok "Pillow encontrado"
else
    warn "Pillow no encontrado. Instalando..."
    if python3 -m pip install Pillow --quiet; then
        ok "Pillow instalado correctamente"
    else
        fail "No se pudo instalar Pillow. Intenta manualmente: pip install Pillow"
        exit 1
    fi
fi

echo ""
echo -e "${GREEN}=== Todos los prerequisites están listos ===${NC}"
