"""Memória operacional do Chuck: sucessos e erros, com proveniência, validade e pesquisa determinística.

Só a biblioteca padrão (Python 3.8+), para continuar a funcionar sem o LangGraph. Os dados ficam no estado local
do projeto, que não se publica nem se distribui.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import sqlite3
from datetime import datetime, timezone
from pathlib import Path

from inputs import environment_name, redact_secrets

STATUSES = ("observation", "hypothesis", "verified", "obsolete", "contradicted")
OUTCOMES = ("success", "failure")
TEXT_FIELDS = ("situation", "action", "result", "cause", "fix", "prevention", "limitations")
REQUIRED = ("project", "domain", "situation", "action", "outcome")
MAX_TEXT = 600

# Cada padrão apaga o valor e deixa o nome, para se perceber o que foi omitido.
_SECRETS = (
    (re.compile(r"-----BEGIN [A-Z ]*PRIVATE KEY-----.*?(-----END [A-Z ]*PRIVATE KEY-----|\Z)", re.S), "[chave privada]"),
    (re.compile(r"(?i)\b(bearer|basic|token)\s+[A-Za-z0-9._~+/=-]{8,}"), r"\1 [omitido]"),
    (re.compile(r"(?i)\b([\w-]*(?:pass(?:word|wd)?|secret|token|api[_-]?key|authorization|cookie|dsn)[\w-]*)"
                r"(\s*[\"']?\s*[:=]\s*[\"']?)(?!\[)[^\s\"',;]+"), r"\1\2[omitido]"),
    (re.compile(r"(?i)\b([a-z][a-z0-9+.-]*://)[^/\s:@]+:[^/\s@]+@"), r"\1[omitido]@"),
    (re.compile(r"\b(AKIA[0-9A-Z]{16}|gh[pousr]_[A-Za-z0-9]{20,}|sk-[A-Za-z0-9_-]{20,}|eyJ[\w-]{10,}\.[\w-]{10,}\.[\w-]{5,})"),
     "[omitido]"),
    (re.compile(r"\b[\w.+-]+@[\w-]+\.[\w.-]+\b"), "[email]"),
)


def scrub(text):
    """Sem segredos nem emails e sem corte: é o texto inteiro que distingue um pedido de outro."""
    value = redact_secrets(text)
    for pattern, replacement in _SECRETS:
        value = pattern.sub(replacement, value)
    return value


def redact(text):
    return scrub(text)[:MAX_TEXT]


def _evidence(value):
    """Uma lista de referências; o que fica vazio depois de redigido não é prova."""
    if value in (None, []):
        return []
    if not isinstance(value, list) or not all(isinstance(item, str) for item in value):
        raise ValueError("evidence: lista de textos")
    return [clean for clean in (redact(item).strip() for item in value) if clean]


def _now():
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _normal(text):
    return " ".join(str(text or "").lower().split())


def _versions(value):
    return {redact(key): redact(item) for key, item in sorted((value or {}).items())}


_MARKER = re.compile(r"(?i)\[(email|omitido|chave privada)\]")


def _intact(value):
    """Um identificador redigido, agora ou quando foi guardado, já não distingue nada: não prova o contexto."""
    text = str(value or "")
    return redact(text) == text and not _MARKER.search(text)


def same_domain(item, domain):
    return _intact(domain) and _normal(item["domain"]) == _normal(domain)


def same_context(item, environment, versions):
    """Como na identidade: maiúsculas e espaços não fazem outro ambiente."""
    if not all(map(_intact, [environment, *(versions or {}).keys(), *(versions or {}).values()])):
        return False
    return environment_name(item["environment"]) == environment_name(environment) and item["versions"] == _versions(versions)


class Memory:
    def __init__(self, path):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        if os.name != "nt":
            os.chmod(self.path.parent, 0o700)
        ignore = self.path.parent / ".gitignore"
        if not ignore.exists():
            ignore.write_text("*\n", encoding="utf-8")
        created = not self.path.exists()
        with self._open() as db:
            db.execute("CREATE TABLE IF NOT EXISTS learnings (id TEXT PRIMARY KEY, project TEXT NOT NULL,"
                       " domain TEXT NOT NULL, scope TEXT NOT NULL, status TEXT NOT NULL, outcome TEXT NOT NULL,"
                       " signature TEXT NOT NULL, record TEXT NOT NULL, updated_at TEXT NOT NULL)")
            db.execute("CREATE INDEX IF NOT EXISTS learnings_signature ON learnings (project, signature)")
        if created and os.name != "nt":
            os.chmod(self.path, 0o600)

    def _open(self):
        db = sqlite3.connect(str(self.path), timeout=15)
        return _Closing(db)

    @staticmethod
    def signature(domain, environment, versions, action):
        parts = [_normal(domain), environment_name(environment), json.dumps(_versions(versions), sort_keys=True), _normal(action)]
        return hashlib.sha256("\x00".join(parts).encode("utf-8")).hexdigest()

    def record(self, entry):
        """Acrescenta ou reforça uma aprendizagem. O mesmo conteúdo não duplica; um estado anterior não se apaga."""
        missing = [field for field in REQUIRED if not str(entry.get(field) or "").strip()]
        if missing:
            raise ValueError("Faltam campos: " + ", ".join(missing))
        if entry["outcome"] not in OUTCOMES:
            raise ValueError("outcome: " + " ou ".join(OUTCOMES))
        status = entry.get("status") or "observation"
        if status not in STATUSES:
            raise ValueError("status: " + ", ".join(STATUSES))
        evidence = _evidence(entry.get("evidence"))
        if status == "verified" and not evidence:
            raise ValueError("Uma aprendizagem verificada exige evidência")
        clean = {field: redact(entry.get(field)) for field in TEXT_FIELDS}
        clean.update({
            "project": redact(entry["project"]), "domain": redact(entry["domain"]),
            "environment": redact(entry.get("environment") or "local"), "versions": _versions(entry.get("versions")),
            "scope": "generic" if entry.get("scope") == "generic" else "project",
            "outcome": entry["outcome"], "status": status, "evidence": evidence,
            "cause_status": "confirmed" if entry.get("cause_status") == "confirmed" else "hypothesis",
        })
        signature = self.signature(clean["domain"], clean["environment"], clean["versions"], scrub(entry["action"]))
        identity = hashlib.sha256("\x00".join(
            [clean["project"], signature, clean["outcome"], _normal(clean["situation"])]).encode("utf-8")).hexdigest()[:16]
        now = _now()
        with self._open() as db:
            db.execute("BEGIN IMMEDIATE")
            row = db.execute("SELECT record FROM learnings WHERE id = ?", (identity,)).fetchone()
            if row:
                old = json.loads(row[0])
                merged = list(dict.fromkeys(old.get("evidence", []) + evidence))[-20:]
                # Repetir uma observação não reabilita o que foi contradito ou ficou obsoleto.
                if old["status"] in ("contradicted", "obsolete"):
                    clean["status"] = old["status"]
                elif old["status"] == "verified" and clean["status"] != "verified":
                    # Sem nova verificação, o texto que foi provado não se substitui.
                    clean.update({field: old.get(field, "") for field in TEXT_FIELDS})
                    clean.update({"status": "verified", "cause_status": old["cause_status"], "scope": old["scope"]})
                    merged = old["evidence"]
                history = old.get("history", [])
                proved = TEXT_FIELDS + ("cause_status",)
                if clean["scope"] != old["scope"] or any(clean.get(f, "") != old.get(f, "") for f in proved):
                    # A prova do anterior não prova o novo, nem a privada passa a genérica: fica no histórico.
                    merged = evidence
                    history = history[-19:] + [{"evidence": old.get("evidence", []), "at": now,
                                                "content": {field: old.get(field, "") for field in proved}}]
                clean.update({"evidence": merged, "created_at": old["created_at"], "seen": old.get("seen", 1) + 1,
                              "history": history})
            else:
                clean.update({"created_at": now, "seen": 1, "history": []})
            clean["id"] = identity
            clean["last_seen"] = now  # mudar o estado não é uma nova ocorrência
            db.execute("INSERT OR REPLACE INTO learnings VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                       (identity, clean["project"], clean["domain"], clean["scope"], clean["status"], clean["outcome"],
                        signature, json.dumps(clean, ensure_ascii=False, sort_keys=True), now))
        return clean

    def _rows(self, where, values):
        with self._open() as db:
            return [json.loads(row[0]) for row in
                    db.execute("SELECT record FROM learnings WHERE " + where + " ORDER BY updated_at DESC", values)]

    def get(self, identity):
        found = self._rows("id = ?", (identity,))
        return found[0] if found else None

    def recall(self, project, query, domain=None, environment="local", versions=None, limit=5):
        """As aprendizagens deste projeto (e as genéricas) que partilham palavras com o pedido.

        `fact` só é verdadeiro para o que foi verificado no mesmo ambiente e versões; o contradito vem à parte,
        para não voltar a ser usado, e o obsoleto não vem.
        """
        words = {word for word in re.findall(r"[^\W_]{3,}", str(query or "").lower())}
        rows = self._rows("(project = ? OR scope = 'generic') AND status != 'obsolete'", (redact(project),))
        ranked = []
        for row in rows:
            if domain and _normal(row["domain"]) != _normal(redact(domain)):
                continue
            text = " ".join([row["domain"]] + [row.get(field, "") for field in TEXT_FIELDS]).lower()
            score = len(words & set(re.findall(r"[^\W_]{3,}", text)))
            if not score:
                continue
            same = (same_context(row, environment, versions) and _intact(row["domain"])
                    and (not domain or same_domain(row, domain)))
            item = dict(row, score=score, same_context=same, fact=row["status"] == "verified" and same)
            if row["project"] != redact(project):
                item.pop("history", None)  # o que foi privado do outro projeto não viaja com o genérico
            ranked.append(item)
        ranked.sort(key=lambda item: (item["fact"], item["score"], item["seen"]), reverse=True)
        return {
            "use": [item for item in ranked if item["status"] != "contradicted"][:limit],
            "rejected": [item for item in ranked if item["status"] == "contradicted"][:limit],
        }

    def known_failure(self, project, domain, action, environment="local", versions=None):
        """A mesma ação já falhou neste contexto e nada a contradisse nem resolveu depois."""
        signature = self.signature(redact(domain), redact(environment), versions, scrub(action))
        with self._open() as db:
            rows = [json.loads(row[0]) for row in db.execute(
                "SELECT record FROM learnings WHERE project = ? AND signature = ? ORDER BY rowid DESC",
                (redact(project), signature))]
        rows.sort(key=lambda row: row.get("last_seen") or row.get("created_at") or "", reverse=True)
        live = [row for row in rows if row["status"] not in ("contradicted", "obsolete")]
        return live[0] if live and live[0]["outcome"] == "failure" else None

    def set_status(self, identity, status, reason):
        if status not in STATUSES:
            raise ValueError("status: " + ", ".join(STATUSES))
        if not str(reason or "").strip():
            raise ValueError("Indica o motivo")
        with self._open() as db:
            db.execute("BEGIN IMMEDIATE")  # ler e escrever na mesma transação: um record concorrente não se perde
            found = db.execute("SELECT record FROM learnings WHERE id = ?", (identity,)).fetchone()
            if found is None:
                raise ValueError("Aprendizagem desconhecida: " + identity)
            row = json.loads(found[0])
            if status == "verified" and not any(str(item or "").strip() for item in row["evidence"]):
                raise ValueError("Uma aprendizagem verificada exige evidência")
            row["history"] = (row.get("history") or [])[-19:] + [{"from": row["status"], "to": status,
                                                                  "reason": redact(reason), "at": _now()}]
            row["status"] = status
            db.execute("UPDATE learnings SET status = ?, record = ?, updated_at = ? WHERE id = ?",
                       (status, json.dumps(row, ensure_ascii=False, sort_keys=True), _now(), identity))
        return row

    def forget(self, identity, reason):
        """Apaga o conteúdo de vez, a pedido: fica só a linha de registo de que existiu e porquê."""
        if not str(reason or "").strip():
            raise ValueError("Indica o motivo")
        with self._open() as db:
            db.execute("PRAGMA secure_delete = ON")
            if not db.execute("DELETE FROM learnings WHERE id = ?", (identity,)).rowcount:
                raise ValueError("Aprendizagem desconhecida: " + identity)
            db.execute("CREATE TABLE IF NOT EXISTS forgotten (id TEXT, reason TEXT, at TEXT)")
            db.execute("INSERT INTO forgotten VALUES (?, ?, ?)", (identity, redact(reason), _now()))


class _Closing:
    """sqlite3.Connection como contexto confirma, mas não fecha; no Windows o ficheiro ficava preso."""

    def __init__(self, db):
        self.db = db

    def __enter__(self):
        return self.db

    def __exit__(self, kind, value, traceback):
        try:
            if kind is None:
                self.db.commit()
            else:
                self.db.rollback()
        finally:
            self.db.close()
