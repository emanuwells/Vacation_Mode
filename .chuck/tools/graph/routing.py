"""Escolhe skills e MCPs para um pedido, por regras fixas em `skills/routing.json`. Só biblioteca padrão.

A seleção é uma sugestão de leitura: não dá permissões, não chama ferramentas e não prova que foram usadas.
O uso regista-se com `collab record --skills` e é confrontado pelo verificador.
"""
from __future__ import annotations

import json
import os
import re
import unicodedata
from pathlib import Path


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


def configured_mcps(root, home=None, environ=None):
    """Só os nomes dos servidores MCP configurados nos clientes; nunca comandos, ambiente ou segredos."""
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
    for path in (claude, root / ".mcp.json"):
        try:
            data = json.loads(read(path) or "{}")
            names.update(data.get("mcpServers") or {})
            for project, settings in (data.get("projects") or {}).items():
                if os.path.normcase(os.path.abspath(project)) == os.path.normcase(str(root)):
                    names.update(settings.get("mcpServers") or {})
        except (ValueError, AttributeError, TypeError):
            continue  # um ficheiro ilegível conta como nada configurado
    for codex in (Path(environ.get("CODEX_HOME") or home / ".codex") / "config.toml", root / ".codex" / "config.toml"):
        names.update(re.findall(r'^\s*\[mcp_servers\.["\']?([A-Za-z0-9_-]+)["\']?\]', read(codex), re.MULTILINE))
    return names


def select(root, objective, domain=None, intent=None, runtime=".chuck", configured=None):
    """Até `maxSkills` skills existentes e os MCPs das regras que pontuaram, com a sua disponibilidade."""
    base = Path(root) / runtime / "skills"
    try:
        table = json.loads((base / "routing.json").read_text(encoding="utf-8"))
        if not isinstance(table, dict) or not isinstance(table.get("rules"), list):
            raise ValueError("sem lista de regras")
    except (OSError, ValueError):
        return {"skills": [], "mcps": [], "rules": [], "note": "tabela de routing indisponível"}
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
    skills = []
    limit = int(table.get("maxSkills") or 2)
    # Primeiro a principal de cada regra, para juntar o fluxo da tarefa ao domínio; depois as complementares.
    for index in (0, 1):
        for rule in ranked:
            names = rule.get("skills") or []
            if len(skills) < limit and index < len(names) and names[index] not in skills \
                    and SKILL_NAME.fullmatch(names[index]) and (base / names[index] / "SKILL.md").is_file():
                skills.append(names[index])
    available = configured_mcps(root) if configured is None else set(configured)
    mcps = []
    for rule in ranked[:limit]:
        for name in rule.get("mcps") or []:
            if any(item["name"] == name for item in mcps):
                continue
            found = name in available or re.sub(r"-mcp(-toolkit)?$", "", name) in available
            item = {"name": name, "available": found}
            if not found:
                item["alternative"] = (table.get("alternatives") or {}).get(name) or "CLI local"
            mcps.append(item)
    return {"skills": skills, "mcps": mcps, "rules": [rule["id"] for rule in ranked[:limit]]}
