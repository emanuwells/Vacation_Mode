#!/usr/bin/env python3
"""Defesa complementar para Claude Code; não substitui permissões do SO."""
import json
import os
from pathlib import Path
import re
import shlex
import sys

MAX_EVENT = 1024 * 1024
SENSITIVE = re.compile(
    r"(^|/)(?:\.env(?:\.[^/\s'\"]*)?|secrets?|\.ssh|\.aws|\.gnupg|"
    r"\.credentials\.json|\.mylogin\.cnf|id_rsa|id_ed25519|"
    r"[^/]+\.(?:pem|key|p12|pfx))(?=[/\s'\";|&<>)]|$)", re.I
)
# Atenção: a análise de Bash é heurística, não uma fronteira de segurança.
PRIVILEGED = re.compile(
    r"(?:^|[;&|($`\n]\s*)\s*(?:(?:env|command|builtin|exec)\s+)?"
    r"(?:sudo|doas|su|pkexec|docker|podman|apt-get|apt(?!-cache)|dnf|yum|"
    r"systemctl|service|reboot|shutdown|poweroff|useradd|usermod|"
    r"chown|chmod|mount|umount)\b", re.I
)
OPERATOR_COMMAND = re.compile(r"\b(?:chuck|chuckctl\.py)[\"']?\s+(?:apply|rollback|accounts)\b", re.I)
GIT_PUSH = re.compile(r"(?:^|[;&|($`\n]\s*)\s*git\s+(?:-\S+\s+)*push\b", re.I)
INLINE_SECRET = re.compile(
    r"(?:--password(?:=|\s+\S)|--token(?:=|\s+\S)|"
    r"--api[-_]key(?:=|\s+\S)|"
    r"(?:PASSWORD|PASSWD|TOKEN|API_KEY|SECRET_KEY|MYSQL_PWD)\s*=)", re.I
)
BYPASS = re.compile(r"--dangerously-skip-permissions|dangerouslyDisableSandbox|"
                    r"--permission-mode\s+bypassPermissions", re.I)
SYSTEMCTL = re.compile(r"(?:^|[^\w/])(?:/usr/bin/|/bin/)?systemctl\b", re.I)
SYSTEMCTL_QUERY = re.compile(
    r"(?:/usr/bin/|/bin/)?systemctl\s+(?:is-active|is-enabled|is-failed)\s+"
    r"(?:--quiet\s+)?[A-Za-z0-9_][A-Za-z0-9_.@-]*"
    r"(?:\s+[A-Za-z0-9_][A-Za-z0-9_.@-]*)*\s*", re.I
)


def within(path, parent):
    return path == parent or parent in path.parents


def split_simple(command):
    """Permite sondagens encadeadas sem abrir exceções a `systemctl restart`."""
    if re.search(r"\$\(|`|\\\n|\$\{|\n|<\(|>\(", command):
        return None
    # `|` para pipes de leitura; `;`, `&&` e `||` dividem comandos.
    parts = re.split(r"\s*(?:;|&&|\|\||\|)\s*", command)
    return parts if all(parts) else None


def bash_reason(command):
    if not isinstance(command, str):
        return "comando inválido"
    if BYPASS.search(command):
        return "bypass de proteções proibido"
    if INLINE_SECRET.search(command):
        return "possível credencial em comando ou variável"
    if OPERATOR_COMMAND.search(command):
        return "aprovação ou execução exclusiva do operador"
    if GIT_PUSH.search(command):
        return "publicação Git reservada ao operador"
    # Nunca executar `systemctl` com subcomandos mutáveis, incluindo compostos.
    if SYSTEMCTL.search(command):
        parts = split_simple(command)
        if parts is None:
            return "comando systemctl complexo não permitido"
        for part in parts:
            if SYSTEMCTL.search(part) and not SYSTEMCTL_QUERY.fullmatch(part.strip()):
                return "systemctl permite apenas is-active/is-enabled/is-failed"
    # Bloquear execução privilegiada direta, sem bloquear o TEXTO sudo em getent, grep, etc.
    for match in PRIVILEGED.finditer(command):
        name = match.group(0).strip().split()[-1].lower()
        if name == "systemctl":
            continue  # validado acima
        return "comando privilegiado ou modificador reservado ao operador"
    # Bloquear leitura explícita de caminhos sensíveis em Bash, sem tentar analisar shell complexo.
    # As permissões do SO delimitam o acesso dos subprocessos.
    if SENSITIVE.search(command.replace("\\ ", " ").replace("\\", "/")):
        return "referência a caminho sensível"
    return ""


def claude_home():
    return Path(os.environ.get("CLAUDE_CONFIG_DIR") or Path.home() / ".claude").expanduser().resolve()


def agent_note(path, home):
    """Memória e planos do Claude Code: só ficheiros .md diretamente em memory/ de um projeto ou em plans/."""
    if path.suffix.lower() != ".md" or path.is_symlink():
        return False
    folder = path.parent
    return folder == home / "plans" or (folder.name == "memory" and folder.parent.parent == home / "projects")


def writable(path, root):
    """Áreas de trabalho em qualquer instalação; num checkout Git, também o código do projeto.

    A instalação operacional não tem `.git`: aí o executor e a configuração continuam só de leitura.
    Os controlos, as provas, os contratos e as cópias de rollback ficam protegidos nos dois casos.
    """
    areas = (root / "workspaces", root / ".local" / "changes", root / ".local" / "reports")
    if any(within(path, area.resolve()) for area in areas):
        return True
    if not (root / ".git").exists() or root not in path.parents:
        return False
    parts = [part.lower().rstrip(". ") for part in path.relative_to(root).parts]
    if parts[0] == ".wells":
        return False
    if parts[0] == ".chuck":
        return parts[1:2] == ["state"]
    return parts[0] not in {".local", ".rollbacks", "agents.md"} and not {".git", ".chuck", ".claude"} & set(parts)


def decide(event, root, home=None):
    tool = event.get("tool_name")
    entry = event.get("tool_input", {})
    if not isinstance(entry, dict):
        return "parâmetros inválidos"
    if tool in ("Read", "Write", "Edit", "MultiEdit", "NotebookEdit"):
        target = entry.get("file_path") or entry.get("notebook_path") or entry.get("path")
        if not isinstance(target, str) or not target:
            return "caminho não identificado"
        cwd = Path(event.get("cwd") or root).resolve()
        path = Path(target).expanduser()
        if not path.is_absolute():
            path = cwd / path
        path = path.resolve()
        if SENSITIVE.search(path.as_posix()):
            return "ficheiro sensível"
        if tool != "Read":
            if not writable(path, root) and not agent_note(path, home or claude_home()):
                return "escrita fora das áreas de trabalho autorizadas"
    elif tool in ("Bash", "PowerShell"):
        return bash_reason(entry.get("command"))
    return ""


def main():
    try:
        raw = sys.stdin.read(MAX_EVENT + 1)
        if len(raw) > MAX_EVENT:
            raise ValueError("evento excessivo")
        event = json.loads(raw)
        if not isinstance(event, dict):
            raise ValueError("evento inválido")
        root = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2]).resolve()
        reason = decide(event, root)
        if reason:
            print("Chuck bloqueou: " + reason, file=sys.stderr)
            return 2
        return 0
    except Exception:
        print("Chuck bloqueou: falha do hook", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
