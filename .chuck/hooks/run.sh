#!/usr/bin/env bash
set -euo pipefail
case "${1:-}" in
  guard|audit) script="${BASH_SOURCE[0]%/*}/$1.py" ;;
  *) exit 2 ;;
esac

case "${OSTYPE:-}" in
  msys*|cygwin*)
    if py -3 -I -c 'import sys; sys.exit(sys.version_info < (3, 8))' </dev/null >/dev/null 2>&1; then
      exec py -3 -I "$script"
    fi
    if python -I -c 'import sys; sys.exit(sys.version_info < (3, 8))' </dev/null >/dev/null 2>&1; then
      exec python -I "$script"
    fi
    if [[ -n "${LOCALAPPDATA:-}" ]]; then
      python_manager="$(cygpath -u "$LOCALAPPDATA")/Python/bin/python.exe"
      if "$python_manager" -I -c 'import sys; sys.exit(sys.version_info < (3, 8))' </dev/null >/dev/null 2>&1; then
        exec "$python_manager" -I "$script"
      fi
    fi
    echo 'Chuck: Python 3.8 ou superior não está acessível ao hook.' >&2
    exit 2
    ;;
  linux*) exec /usr/bin/python3 -I "$script" ;;
  *) exec python3 -I "$script" ;;
esac
