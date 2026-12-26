"""Validação do que entra no grafo e na memória. Espelho de `lib/inputs.mjs`; um teste mantém os dois iguais."""
from __future__ import annotations

import re

MAX_OBJECTIVE_BYTES = 24 * 1024

ROUTE_VALUES = {
    "risk": ("low", "medium", "high", "critical"),
    "complexity": ("simple", "medium", "complex"),
    "intent": ("consultation", "diagnosis", "bugfix", "feature", "implementation", "refactor", "review", "simplify",
               "documentation", "test", "release", "deploy", "security", "migration", "cleanup", "onboarding",
               "incident", "frontend", "backend", "api", "database", "infra"),
    "environment": ("local", "development", "test", "qa", "staging", "preprod", "preview", "production"),
}
ALIASES = {"environment": {"dev": "development", "prod": "production", "producao": "production",
                           "produção": "production"}}
# Os brancos do `strip` do Python e os do `trim` do JavaScript (U+FEFF).
_EDGE = re.compile(r"^[\s\x1c-\x1f\x85\ufeff]+|[\s\x1c-\x1f\x85\ufeff]+$")


def environment_name(value):
    """O mesmo ambiente escrito de outra forma é o mesmo contexto; um nome livre fica como está, em minúsculas."""
    text = _EDGE.sub("", str(value or "")).lower()
    return ALIASES["environment"].get(text, text)


def normalize_route(route):
    result = dict(route)
    for name, allowed in ROUTE_VALUES.items():
        if route.get(name) is None:
            continue
        text = _EDGE.sub("", str(route[name])).lower()
        value = ALIASES.get(name, {}).get(text, text)
        if value not in allowed:
            raise ValueError("--%s: usa %s." % (name, ", ".join(allowed)))
        result[name] = value
    return result


def _rule(pattern, replacement, flags=0):
    return re.compile(pattern, flags | re.ASCII), replacement


_KEY = (r"((?:pass(?:word|wd)?|palavra[-_ ]?passe|senha|secret|token(?!s)|api[-_]?key|authorization|cookie|dsn|credential)"
        r"""[A-Za-z0-9_-]*(?<![_-]file)(?<![_-]path)["']?""")
_PLACEHOLDER = (r"(?:\$\{\{[^}\n]*\}\}|\$env:[A-Za-z_][A-Za-z0-9_]*|\$\{?[A-Za-z_][A-Za-z0-9_]*\}?|\$\([^)\n]*\)"
                r"|%[A-Za-z_][A-Za-z0-9_]*%|<[^>\n]*>|\[[^\]\n]*\]|\{\{[^}\n]*\}\}"
                r"""|(?:process\.env|os\.environ|os\.getenv)[^\s"',;]*"""
                r"|(?:string|str|number|boolean|bool|null|none|undefined|true|false|required|optional|opcional"
                r"|obrigat[oó]ri[oa]|omitido|bearer|basic)[.)\]]*)")
_SECRETS = (
    _rule(r"-----BEGIN [A-Z ]*PRIVATE KEY-----[\s\S]*?(?:-----END [A-Z ]*PRIVATE KEY-----|\Z)", "[chave privada]"),
    _rule(r"\b(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|sk-[A-Za-z0-9_-]{20,}"
          r"|(?:AKIA|ASIA)[0-9A-Z]{16}|xox[abprs]-[A-Za-z0-9-]{10,}"
          r"|eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{5,})", "[omitido]"),
    _rule(r"\b([a-z][a-z0-9+.-]{0,31}://)[^/\s:@]*:(?![$<\[{])[^/\s@]+@", r"\1[omitido]@", re.IGNORECASE),
    _rule(r"""(authorization["']?\s*[:=]\s*["']?(?:bearer|basic)\s+)(?![$<\[{%])[^\s"',;]{4,}""",
          r"\1[omitido]", re.IGNORECASE),
    _rule(r"\b([Bb]earer|BEARER|[Bb]asic|BASIC)(\s+)(?=[A-Za-z._~+/=-]*[0-9]|[A-Za-z0-9._~+/=-]*[a-z][A-Z])"
          r"[A-Za-z0-9._~+/=-]{16,}", r"\1\2[omitido]"),
    _rule(_KEY + r"\s*[:=]\s*)(?:\"(?!" + _PLACEHOLDER + r"\")[^\"\n]+\"|'(?!" + _PLACEHOLDER + r"')[^'\n]+')",
          r"\1[omitido]", re.IGNORECASE),
    # Também numa linha seguinte; um marcador de lista ou de tabela não é um valor.
    _rule(_KEY + r"\s*[:=]\s*)(?!" + _PLACEHOLDER + r"""(?![^\s"',;]))(?![-*•#|>](?:\s|\Z))[^\s"',;=][^\s"',;]*""",
          r"\1[omitido]", re.IGNORECASE),
    _rule(r"((?<![A-Za-z0-9_])--?(?:password|passwd|senha|secret|token|api[-_]?key)(?![A-Za-z0-9_-])[ \t]+)(?!-)(?!"
          + _PLACEHOLDER + r"""(?![^\s"',;]))(?:"[^"\n]+"|'[^'\n]+'|[^\s"',;]+)""", r"\1[omitido]", re.IGNORECASE),
)


def redact_secrets(text):
    value = str(text or "")
    for pattern, replacement in _SECRETS:
        value = pattern.sub(replacement, value)
    return value


def refuse_secrets(name, value):
    """Percorre o que vai ser persistido; a mensagem nunca repete o valor."""
    if isinstance(value, dict):
        for item in value.values():
            refuse_secrets(name, item)
    elif isinstance(value, (list, tuple)):
        for item in value:
            refuse_secrets(name, item)
    elif isinstance(value, str) and redact_secrets(value) != value:
        raise ValueError("%s contém o que parece um segredo; retira-o e refere onde está guardado." % name)


def check_objective(value):
    # Segue tal como foi escrito; aparar serve só para saber se há conteúdo.
    text = str(value or "")
    if not _EDGE.sub("", text):
        raise ValueError("Indica --objective.")
    try:
        size = len(text.encode("utf-8"))
    except UnicodeError:
        raise ValueError("O objetivo tem caracteres Unicode inválidos.")
    if "\0" in text:
        raise ValueError("O objetivo tem caracteres Unicode inválidos.")
    if size > MAX_OBJECTIVE_BYTES:
        raise ValueError("O objetivo excede %d bytes; guarda o detalhe num ficheiro e refere-o." % MAX_OBJECTIVE_BYTES)
    refuse_secrets("O objetivo", text)
    return text
