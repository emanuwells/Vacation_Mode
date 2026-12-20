#!/usr/bin/env python3
"""Auditoria mínima: nunca guardar comandos, caminhos, resultados ou segredos."""
import datetime
import json
import os
from pathlib import Path
import sys


def main():
    try:
        root = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2])
        path = root / ".local" / "audit.jsonl"
        if not path.parent.is_dir():
            return 0
        event = json.loads(sys.stdin.read(1024 * 1024))
        tool = event.get("tool_name", "unknown")
        if tool not in ("Bash", "PowerShell", "Read", "Write", "Edit", "MultiEdit", "NotebookEdit"):
            tool = "other"
        outcome = event.get("tool_response", {})
        item = {"utc": datetime.datetime.now(datetime.timezone.utc).isoformat(),
                "tool": tool, "response_present": outcome is not None}
        fd = os.open(str(path), os.O_CREAT | os.O_APPEND | os.O_WRONLY, 0o600)
        try:
            os.write(fd, (json.dumps(item) + "\n").encode())
        finally:
            os.close(fd)
    except Exception:
        pass  # o audit hook nunca pode impedir a correção legítima
    return 0


if __name__ == "__main__":
    sys.exit(main())
