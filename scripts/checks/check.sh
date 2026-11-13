#!/bin/bash
# Read-only rule checks: syntax | imports | all.   ./entry.sh checks [name]
DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ROOT="$(cd "$DIR/../.." && pwd)"
cd "$ROOT"
case "${1:-all}" in
    syntax)  uv run -q python -m py_compile app.py agent/*.py src/*.py excel/*.py tools/*.py prompts/*.py scripts/checks/*.py scripts/testsuite/*.py && echo "syntax ok" ;;
    imports) uv run -q python "$DIR/check_imports.py" ;;
    all)     "$0" syntax && "$0" imports ;;
    *)       echo "unknown check '$1' - syntax | imports | all"; exit 2 ;;
esac
