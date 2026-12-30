#!/usr/bin/env python3
"""Auditoria mínima: nunca guardar comandos, caminhos, resultados ou segredos."""
import datetime
import json
import os
from pathlib import Path
import subprocess
import sys


def main():
    try:
        root = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2])
        directory = root / ".local"
        path = directory / "audit.jsonl"
        if directory.is_symlink() or not directory.is_dir() or path.is_symlink():
            return 0
        # Num repositório só se escreve no que o Git confirma ignorar: um erro do Git não é confirmação.
        if any((folder / ".git").exists() for folder in (root.resolve(), *root.resolve().parents)) and subprocess.run(
                ["git", "-C", str(root), "check-ignore", "-q", "--", ".local/audit.jsonl"],
                capture_output=True, timeout=5).returncode != 0:
            return 0
        event = json.loads(sys.stdin.read(1024 * 1024))
        tool = event.get("tool_name", "unknown")
        if tool not in ("Bash", "PowerShell", "Read", "Write", "Edit", "MultiEdit", "NotebookEdit"):
            tool = "other"
        outcome = event.get("tool_response", {})
        item = {"utc": datetime.datetime.now(datetime.timezone.utc).isoformat(),
                "tool": tool, "response_present": outcome is not None}
        fd = os.open(str(path), os.O_CREAT | os.O_APPEND | os.O_WRONLY | getattr(os, "O_NOFOLLOW", 0), 0o600)
        try:
            os.write(fd, (json.dumps(item) + "\n").encode())
        finally:
            os.close(fd)
    except Exception:
        pass  # o audit hook nunca pode impedir a correção legítima
    return 0


if __name__ == "__main__":
    sys.exit(main())
