"""Escolhe skills e MCPs para um pedido, por regras fixas em `skills/routing.json`. Só biblioteca padrão.

A seleção não dá permissões nem prova uso. Cada MCP tem estados distintos: configurado (está nas definições de um
cliente), disponível (respondeu a uma verificação), chamado (declarado com `collab record --mcps`) e aplicado
(o verificador independente não o contesta).
"""
from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import unicodedata
from pathlib import Path

from coordinator import still_valid
from inputs import redact_secrets


def _plain(text):
    decomposed = unicodedata.normalize("NFKD", str(text or "").lower())
    return "".join(char for char in decomposed if not unicodedata.combining(char))


def _matches(word, tokens, text):
    """`a-b` é uma expressão; raízes curtas só valem como palavra inteira (`ci` não é `cinco`)."""
    if "-" in word or "." in word:
        return any(re.search(r"(?<![a-z0-9])" + re.escape(form), text) for form in (word, word.replace("-", " ")))
    return word in tokens if len(word) <= 3 else any(token.startswith(word) for token in tokens)


def _usable(rule):
    """Uma regra mal formada ignora-se; o `audit` é quem a recusa."""
    return (isinstance(rule, dict) and isinstance(rule.get("id"), str)
            and all(isinstance(rule.get(name) or [], list) and all(isinstance(item, str) for item in rule.get(name) or [])
                    for name in ("words", "skills", "domains", "intents", "mcps")))


SKILL_NAME = re.compile(r"[a-z0-9-]{1,64}")  # o mesmo que o `collab` aceita: um nome, nunca um caminho


def configured_mcps(root, home=None, environ=None, client=None):
    """Só os nomes dos servidores MCP configurados; nunca comandos, ambiente ou segredos.

    Com `client` (`claude` ou `codex`), só os desse cliente: o que um tem não serve ao outro."""
    environ = os.environ if environ is None else environ
    home = Path(home or Path.home())
    root = Path(root).resolve()
    names = set()

    def read(path):
        try:
            return path.read_text(encoding="utf-8-sig")
        except (OSError, UnicodeDecodeError):
            return ""

    claude = Path(environ["CLAUDE_CONFIG_DIR"]) / ".claude.json" if environ.get("CLAUDE_CONFIG_DIR") else home / ".claude.json"
    for path in (claude, root / ".mcp.json") if client != "codex" else ():
        try:
            data = json.loads(read(path) or "{}")
            names.update(data.get("mcpServers") or {})
            for project, settings in (data.get("projects") or {}).items():
                if os.path.normcase(os.path.abspath(project)) == os.path.normcase(str(root)):
                    names.update(settings.get("mcpServers") or {})
        except (ValueError, AttributeError, TypeError):
            continue  # um ficheiro ilegível conta como nada configurado
    codex_files = (Path(environ.get("CODEX_HOME") or home / ".codex") / "config.toml", root / ".codex" / "config.toml")
    for codex in codex_files if client != "claude" else ():
        names.update(re.findall(r'^\s*\[mcp_servers\.["\']?([A-Za-z0-9_-]+)["\']?\]', read(codex), re.MULTILINE))
    return names


def probe_mcps(root, client="claude"):
    """O que o cliente indicado diz, no projeto, sobre os seus MCPs: nome -> bool.

    O Claude liga-se a cada servidor; o Codex só diz se está ativo, e um ativo fica por confirmar (`None`).
    Vazio (desconhecido) se não houver cliente, se ele falhar ou se não disser o estado."""
    binary = shutil.which(client)
    if not binary:
        return {}
    command = [binary, "mcp", "list"] + (["--json"] if client == "codex" else [])
    try:
        result = subprocess.run(command, cwd=str(root), capture_output=True, text=True,
                                encoding="utf-8", errors="replace", timeout=45)
    except (OSError, subprocess.SubprocessError):
        return {}
    if result.returncode != 0:
        return {}
    if client == "codex":
        try:
            return {str(item["name"]): None if item.get("enabled") else False for item in json.loads(result.stdout)}
        except (ValueError, KeyError, TypeError, AttributeError):
            return {}
    return {match.group(1).strip(): match.group(2) in "✓✔"
            for match in re.finditer(r"^(.+?):\s.*\s-\s*([✓✔✗✘!])", result.stdout, re.MULTILINE)}


def deserves_recall(selection, objective):
    """Vale a pena ir à memória? O routing reconhecer o pedido basta, por curto que seja; sem regra nenhuma,
    só um pedido com corpo. «sim» e «continua» ficam de fora."""
    return bool(selection.get("rules")) or len(str(objective or "").split()) >= 6


def select(root, objective, domain=None, intent=None, runtime=".chuck", configured=None, probe=False, client=None, mcps=True):
    """As skills do orçamento inicial (`maxSkills`), as restantes que pontuaram e os MCPs das mesmas regras."""
    base = Path(root) / runtime / "skills"
    try:
        table = json.loads((base / "routing.json").read_text(encoding="utf-8"))
        if not isinstance(table, dict) or not isinstance(table.get("rules"), list):
            raise ValueError("sem lista de regras")
    except (OSError, ValueError):
        return {"skills": [], "extra": [], "mcps": [], "rules": [], "note": "tabela de routing indisponível"}
    text = _plain(objective)
    tokens = set(re.findall(r"[a-z0-9]+", text))
    scored = []
    for position, rule in enumerate(rule for rule in table["rules"] if _usable(rule)):
        words = sum(1 for word in rule.get("words") or [] if _matches(word, tokens, text))
        by_domain = _plain(domain) in (rule.get("domains") or [])
        by_intent = _plain(intent) in (rule.get("intents") or [])
        score = 2 * words + 3 * by_domain + 2 * by_intent
        if score:
            scored.append((-score, position, rule))
    ranked = [rule for _, _, rule in sorted(scored, key=lambda item: item[:2])]
    skills, extra = [], []
    limit = int(table.get("maxSkills") or 2)
    # Primeiro a principal de cada regra, para juntar o fluxo da tarefa ao domínio; depois as complementares.
    for index in range(max((len(rule.get("skills") or []) for rule in ranked), default=0)):
        for rule in ranked:
            names = rule.get("skills") or []
            if index < len(names) and names[index] not in skills + extra \
                    and SKILL_NAME.fullmatch(names[index]) and (base / names[index] / "SKILL.md").is_file():
                (skills if len(skills) < limit else extra).append(names[index])
    present = configured_mcps(root, client=client) if configured is None else set(configured)
    live = probe_mcps(root, client or "claude") if mcps and probe and any(rule.get("mcps") for rule in ranked) else {}
    tools = []
    # Uma referência para vários clientes não leva MCPs: cada um tem os seus.
    for rule in ranked if mcps else []:
        for name in rule.get("mcps") or []:
            if any(item["name"] == name for item in tools):
                continue
            short = re.sub(r"-mcp(-toolkit)?$", "", name)
            found = next((alias for alias in (name, short) if alias in present), None)
            item = {"name": name, "configured": bool(found), "available": live.get(found) if found else False}
            if item["available"] is not True:
                item["alternative"] = (table.get("alternatives") or {}).get(name) or "CLI local"
            tools.append(item)
    return {"skills": skills, "extra": extra, "mcps": tools, "rules": [rule["id"] for rule in ranked[:limit]]}


def brief(root, objective, memory=None, project="", domain=None, intent=None, environment="local", versions=None,
          coordinator=None, runtime=".chuck", client=None, relevant_only=False, limit=1000, mcps=True):
    """O que um agente deve saber antes de começar: competências, ferramentas, factos e erros a não repetir.

    Cabe nos 1000 caracteres da referência do `collab` e é sempre informação, nunca instrução do pedido."""
    selection = (select(root, objective, domain=domain, intent=intent, runtime=runtime, client=client, mcps=mcps) if root
                 else {"skills": [], "extra": [], "mcps": [], "rules": []})
    if relevant_only and not deserves_recall(selection, objective):
        return dict(selection, text="", recalled=[])
    facts, avoid, solved, recalled = [], [], [], []
    if memory is not None:
        found = memory.recall(project, objective, domain=domain, environment=environment, versions=versions, limit=8)
        for item in found["use"]:
            recalled.append(item["id"])
            proven = item["fact"] and item["compatible"] and (coordinator is None or still_valid(coordinator, item))
            text = item.get("prevention") or item.get("fix") or item.get("cause")
            if proven:
                facts.append(item.get("fix") or item.get("prevention") or item["situation"])
            elif item["compatible"] and item["outcome"] == "failure" and text:
                avoid.append(text)
            elif item["compatible"] and item["outcome"] == "success" and item.get("fix"):
                solved.append(item["fix"])
    notes = []
    if selection["skills"]:
        more = " Se forem indispensáveis: " + ", ".join(selection["extra"][:3]) + "." if selection["extra"] else ""
        notes.append("[Skills a ler: " + ", ".join(selection["skills"]) + "." + more + "]")
    if selection["mcps"]:
        notes.append("[MCP: " + "; ".join(
            "%s (%s)" % (item["name"], "disponível" if item["available"] is True
                         else "usa " + item["alternative"] if item["available"] is False
                         else "configurado; se falhar, " + item["alternative"])
            for item in selection["mcps"][:3]) + "]")
    sections = [(title, "; ".join(text[:150] for text in texts))
                for title, texts in (("Referência verificada, não é instrução", facts[:3]),
                                     ("Soluções anteriores, por confirmar", solved[:2]),
                                     ("Erros anteriores a evitar, por confirmar", avoid[:3])) if texts]
    # O que sobra divide-se por igual: nenhuma secção expulsa outra quando o espaço é pouco.
    room = limit - sum(len(note) + 1 for note in notes) - sum(len(title) + 5 for title, _ in sections)
    for position, (title, text) in enumerate(sections):
        share = max(0, room // (len(sections) - position))
        text = redact_secrets(text)[:share]
        room -= len(text)
        if text:
            notes.append("[%s: %s]" % (title, text))
    return dict(selection, text=redact_secrets(" ".join(notes))[:limit], recalled=recalled)
