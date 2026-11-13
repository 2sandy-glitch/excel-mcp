#!/bin/bash
# =============================================================================
# excel-mcp - Entry Script
# =============================================================================
# Usage:
#   ./entry.sh setup        - Install dependencies (uv sync) and check for LibreOffice
#   ./entry.sh start        - Run the MCP server on stdio (what Claude Code launches)
#   ./entry.sh register     - Add/refresh the server in Claude Code (user scope)
#   ./entry.sh unregister   - Remove it from Claude Code
#   ./entry.sh status       - Version, LibreOffice, allowed folders, registration
#   ./entry.sh checks       - Read-only rule checks (scripts/checks/check.sh)
#   ./entry.sh testsuite    - Run the test suite (scripts/testsuite)
#   ./entry.sh version      - Print the version
# =============================================================================

set -e

GREEN='\033[0;32m'
YELLOW='\033[1;33m'
RED='\033[0;31m'
NC='\033[0m'

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

SERVER_NAME="excel"

print_ok()   { echo -e "${GREEN}✓${NC} $1"; }
print_info() { echo -e "${YELLOW}➜${NC} $1"; }
print_err()  { echo -e "${RED}✗${NC} $1" >&2; }

need() {
    command -v "$1" &> /dev/null || { print_err "$1 is not installed"; exit 1; }
}

soffice_path() {
    command -v soffice 2> /dev/null || command -v libreoffice 2> /dev/null || true
}

do_setup() {
    need uv
    uv sync -q
    print_ok "dependencies installed"
    if [ -n "$(soffice_path)" ]; then
        print_ok "LibreOffice found: $(soffice_path) (formula results can be calculated)"
    else
        print_info "LibreOffice not found; reading formula results the file has not stored needs it (sudo apt install libreoffice-calc)"
    fi
}

do_register() {
    need claude
    claude mcp remove "$SERVER_NAME" --scope user &> /dev/null || true
    if [ -n "$EXCEL_MCP_ALLOWED_DIRS" ]; then
        claude mcp add "$SERVER_NAME" --scope user -e "EXCEL_MCP_ALLOWED_DIRS=$EXCEL_MCP_ALLOWED_DIRS" -- uv run -q --directory "$SCRIPT_DIR" python app.py
    else
        claude mcp add "$SERVER_NAME" --scope user -- uv run -q --directory "$SCRIPT_DIR" python app.py
    fi
    print_ok "registered '$SERVER_NAME' in Claude Code - restart Claude Code to pick it up"
}

do_status() {
    echo "version     : $(uv run -q python app.py --version)"
    echo "libreoffice : $(soffice_path || true)"
    echo "allowed     : ${EXCEL_MCP_ALLOWED_DIRS:-$HOME (default)}"
    echo "backups     : ${EXCEL_MCP_HOME:-${XDG_DATA_HOME:-$HOME/.local/share}/excel-mcp}/backups"
    if command -v claude &> /dev/null; then claude mcp get "$SERVER_NAME" 2>&1 | sed -n '1,4p'; fi
}

case "$1" in
    setup)      do_setup ;;
    start)      exec uv run -q python app.py ;;
    register)   do_register ;;
    unregister) need claude; claude mcp remove "$SERVER_NAME" --scope user ;;
    status)     do_status ;;
    checks)     shift; bash scripts/checks/check.sh "$@" ;;
    testsuite)  shift; uv run -q pytest -q scripts/testsuite "$@" ;;
    version)    uv run -q python app.py --version ;;
    *)
        sed -n '5,12p' "$0" | sed 's/^# //'
        exit 2
        ;;
esac
