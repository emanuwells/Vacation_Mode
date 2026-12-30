"""Memória operacional do Chuck: sucessos e erros, com proveniência, validade e pesquisa determinística.

Só a biblioteca padrão (Python 3.8+), para continuar a funcionar sem o LangGraph. Os dados ficam numa pasta privada
do utilizador (`~/.chuck/memory`), fora dos repositórios, e não se publicam nem se distribuem. Cada aprendizagem
pertence ao repositório que a produziu (as worktrees e os clones partilham-na); só o marcado como genérico, e sem
dados do projeto, passa para outros.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import sqlite3
import subprocess
from datetime import datetime, timezone
from pathlib import Path

from coordinator import occurrence, unmet_criterion
from inputs import ROUTE_VALUES, environment_name, redact_secrets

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
    # `git@host:dono/repo` e `ssh://git@host` são remotos, não são o email de ninguém.
    (re.compile(r"\b(?!git@[\w.-]+:[\w./~-])(?!(?<=ssh://)git@)[\w.+-]+@[\w-]+\.[\w.-]+\b"), "[email]"),
)


# O que identifica um projeto ou uma máquina e impede uma aprendizagem de ser genérica. A deteção é por padrões:
# na dúvida recusa, e quem regista continua responsável pelo que marca como genérico.
_PROJECT_DATA = re.compile(
    r"(?i)[/\\@]"                                        # caminhos, endereços e contas
    r"|[\w-]\.(?=[\w-]*[a-z_])"                           # nomes com ponto: hosts, ficheiros e módulos
    r"|\b(?:\d{1,3}\.){3}\d{1,3}\b"                       # IPv4
    r"|[0-9a-f]*:(?::|[0-9a-f]+:)"                          # IPv6
    r"|\b(?=[\w.-]*[a-z])[\w.-]+:\d{1,5}\b"                 # host e porta
    r"|\bcollab:|\b[0-9a-f]{12,}\b|\[(?:email|omitido|chave privada)\]")   # referências e identificadores internos
# IDs de pedidos, intervenções e tickets; as normas conhecidas (UTF-8, SHA-256) não são IDs.
_PRIVATE_ID = re.compile(r"\b[A-Z][A-Z0-9]*(?:-[A-Z0-9]+){2,}\b"
                         r"|(?i:\b(?!(?:utf|sha|iso|rfc|tls|aes|rsa|http|x|win)-)[a-z][a-z0-9]*-\d+\b)")
# Palavras com letras e dígitos passam por nomes de máquina (`db01`, `ws0001`, `1db`), salvo termos técnicos e medidas.
_MACHINE = re.compile(r"(?i)\b(?!(?:utf8(?:mb[34])?|ipv[46]|sha(?:1|256|512)|md5|base64|python[23]|php[78]|es[0-9]+|h[1-6]|http[23]"
                      r"|oauth2|s3|mysql[58]|log4j|win(?:32|64)|x(?:86|64)|u?int(?:8|16|32|64)|float(?:32|64)|tls1[23]|aes256"
                      r"|rsa(?:2048|4096)|ed25519|web3|i18n|a11y|c14n|k8s|e2e|2fa|3d|v[0-9]+|p9[0-9]"
                      r"|[0-9]+(?:ms|s|min|h|d|[kmgt]b|k|m|x|px|rem|em|st|nd|rd|th))\b)"
                      r"(?=[a-z0-9]*[a-z])(?=[a-z0-9]*[0-9])[a-z0-9]+\b")
# Um nome composto que o próprio texto apresenta como máquina ou pedido (`host srv-financeiro`, `ticket abc-def`).
_NAMED = re.compile(r"(?i)\b(?:host|servidor|server|máquina|maquina|ticket|pedido|intervenção)\s+"
                    r"(?:(?:no|do|de|o|a|the)\s+)?[a-z0-9]+(?:-[a-z0-9]+)+\b")
_STOPWORDS = frozenset("que para com não nao uma uns das dos por num numa pelo pela aos nos nas seu sua mais sem foi "
                       "são sao ser está esta como the and for with this that from".split())


# O que outro repositório pode ver de uma aprendizagem genérica. A origem (projeto, ambiente, versões,
# evidências, histórico e datas) fica sempre em casa.
SHARED_FIELDS = ("id", "domain", "scope", "status", "outcome", "cause_status", "seen") + TEXT_FIELDS


def compatible(item, domain, environment, versions):
    """Pode seguir para um agente neste pedido: mesmo ambiente, domínio geral ou o declarado, e nenhuma versão
    declarada em conflito. Um pedido sem domínio só recebe o que é geral.

    A revisão Git muda a cada commit e não conta: senão nenhum erro anterior voltava a ser lembrado."""
    declared = _versions(versions)
    return (environment_name(item["environment"]) == environment_name(environment)
            and _intact(item["domain"]) and _normal(item["domain"]) in (_normal(domain or "geral"), "geral")
            and all(declared[key] == value for key, value in item["versions"].items()
                    if key != "head" and key in declared))


def portable(entry, project):
    """O texto que viaja não leva caminhos, endereços, hosts, marcas de redação nem o nome do projeto."""
    text = " ".join(str(entry.get(field) or "") for field in ("domain",) + TEXT_FIELDS)
    name = str(project or "").split("#")[0]
    return not any(rule.search(text) for rule in (_PROJECT_DATA, _PRIVATE_ID, _MACHINE, _NAMED)) and not (len(name) > 2 and re.search(
        r"(?i)(?<![^\W_])" + re.escape(name) + r"(?![^\W_])", text))


def _git(root, *args):
    try:
        result = subprocess.run(["git", "-C", str(root), *args], capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=15)
    except (OSError, subprocess.SubprocessError):
        return ""
    return result.stdout.strip() if result.returncode == 0 else ""


def _remote_key(root, url):
    """A chave de um remoto. O protocolo, as credenciais e o host não contam as maiúsculas; o caminho sim."""
    text = re.sub(r"(?i)^file://", "", url.strip())
    scheme = re.match(r"(?i)^[a-z][a-z0-9+.-]+://", text)
    scp = None if scheme else re.match(r"^(?:[^/\\@:]+@)?([\w.-]{2,}):(.*)$", text)
    if scheme:
        host, _, path = text[scheme.end():].partition("/")
        key = host.rsplit("@", 1)[-1].lower() + "/" + path.strip("/")
    elif scp:
        key = scp.group(1).lower() + "/" + scp.group(2).strip("/")
    else:
        # Um remoto local relativo resolve-se a partir do repositório principal, igual em todas as worktrees.
        common = _git(root, "rev-parse", "--git-common-dir")
        base = (root / common).resolve().parent if common else root
        key = os.path.normcase(os.path.realpath(os.path.join(str(base), os.path.expanduser(text))))
    return re.sub(r"(\.git)?[\\/]*$", "", key)


def project_identity(root):
    """O mesmo repositório em qualquer worktree ou clone; sem remoto, o repositório Git ou a pasta."""
    root = Path(root).resolve()
    url = _git(root, "config", "--get", "remote.origin.url")
    if url:
        key = _remote_key(root, url)
        name = re.split(r"[\\/]", key)[-1]
    else:
        common = _git(root, "rev-parse", "--git-common-dir")
        common = (root / common).resolve() if common else root
        name = common.parent.name if common.name == ".git" else common.name
        key = os.path.normcase(str(common))
    name = re.sub(r"[^\w.-]+", "-", name.lower())[:60] or "projeto"
    return "%s#%s" % (name, hashlib.sha256(key.encode("utf-8")).hexdigest()[:12])


def shared_directory():
    return Path(os.environ.get("CHUCK_MEMORY_DIR") or Path.home() / ".chuck" / "memory")


def open_memory(root, runtime=".chuck"):
    """A memória partilhada e a identidade do projeto; traz as bases antigas de cada worktree, sem as alterar."""
    memory = Memory(shared_directory() / "learnings.sqlite3")
    project = project_identity(root)
    trees = [line[9:] for line in _git(root, "worktree", "list", "--porcelain").splitlines()
             if line.startswith("worktree ")]
    for tree in dict.fromkeys(trees + [str(Path(root).resolve())]):
        memory.absorb(Path(tree) / runtime / "state" / "graph" / "learnings.sqlite3", project)
    return memory, project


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

    @staticmethod
    def validate(entry):
        """A aprendizagem limpa, ou ValueError. Não abre nem grava a memória."""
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
        if clean["scope"] == "generic" and not portable(clean, clean["project"]):
            raise ValueError("Uma aprendizagem genérica não leva caminhos, endereços, hosts nem o nome do projeto")
        return clean

    def record(self, entry, occurrence=None):
        """Acrescenta ou reforça uma aprendizagem. O mesmo conteúdo não duplica; um estado anterior não se apaga.

        Uma `occurrence` (uma ronda, um teste, uma revisão) regista-se uma única vez: repetida, devolve None."""
        clean = self.validate(entry)
        evidence = clean["evidence"]
        signature = self.signature(clean["domain"], clean["environment"], clean["versions"], scrub(entry["action"]))
        identity = self.identity(clean["project"], signature, clean["outcome"], clean["situation"])
        now = _now()
        with self._open() as db:
            db.execute("BEGIN IMMEDIATE")
            if occurrence is not None:
                db.execute("CREATE TABLE IF NOT EXISTS occurrences (project TEXT, reference TEXT,"
                           " PRIMARY KEY (project, reference))")
                if not db.execute("INSERT OR IGNORE INTO occurrences VALUES (?, ?)",
                                  (clean["project"], redact(occurrence))).rowcount:
                    return None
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

    @staticmethod
    def identity(project, signature, outcome, situation):
        return hashlib.sha256("\x00".join(
            [project, signature, outcome, _normal(situation)]).encode("utf-8")).hexdigest()[:16]

    def absorb(self, source, project):
        """Importa uma base antiga de um checkout. Repetir não duplica, o original fica intacto e o que foi
        apagado com `forget` não regressa."""
        source = Path(source)
        if not source.is_file() or source.resolve() == self.path.resolve():
            return 0
        try:
            old = sqlite3.connect(source.resolve().as_uri() + "?mode=ro", uri=True, timeout=15)
            try:
                rows = old.execute("SELECT signature, record, updated_at FROM learnings").fetchall()
            finally:
                old.close()
        except sqlite3.Error:
            return 0
        added = 0
        with self._open() as db:
            db.execute("BEGIN IMMEDIATE")
            db.execute("CREATE TABLE IF NOT EXISTS forgotten (id TEXT, reason TEXT, at TEXT)")
            for signature, encoded, updated_at in rows:
                try:
                    row = json.loads(encoded)
                    row["id"] = self.identity(project, signature, row["outcome"], row["situation"])
                    row["project"] = project
                    if row["scope"] == "generic" and not portable(row, project):
                        row["scope"] = "project"
                    values = (row["id"], project, row["domain"], row["scope"], row["status"], row["outcome"],
                              signature, json.dumps(row, ensure_ascii=False, sort_keys=True), updated_at)
                except (ValueError, KeyError, TypeError):
                    continue
                found = db.execute("SELECT updated_at FROM learnings WHERE id = ?", (row["id"],)).fetchone()
                if (found and found[0] >= updated_at) or db.execute(
                        "SELECT 1 FROM forgotten WHERE id = ?", (row["id"],)).fetchone():
                    continue
                db.execute("INSERT OR REPLACE INTO learnings VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)", values)
                added += 1
        return added

    def _rows(self, where, values):
        with self._open() as db:
            return [json.loads(row[0]) for row in
                    db.execute("SELECT record FROM learnings WHERE " + where + " ORDER BY updated_at DESC", values)]

    def export(self, since=""):
        """As aprendizagens genéricas que podem sair desta máquina num checkpoint. As do projeto, a origem, as
        evidências e o histórico ficam; nunca se copia a base de dados."""
        found = []
        for row in self._rows("scope = 'generic'", ()):
            if since and str(row.get("last_seen") or row.get("created_at") or "") < since:
                continue
            # O texto genérico só viaja se continuar sem nada que identifique o projeto de origem.
            if not portable(row, row["project"]):
                continue
            item = {name: redact(row.get(name)) for name in ("domain", "scope", "status", "outcome")
                    + TEXT_FIELDS if row.get(name)}
            # Só os nomes de ambiente conhecidos viajam: um nome livre pode identificar uma máquina ou um cliente.
            environment = environment_name(row.get("environment"))
            item["environment"] = environment if environment in ROUTE_VALUES["environment"] else "desconhecido"
            found.append(item)
        return found[:50]

    def get(self, identity):
        found = self._rows("id = ?", (identity,))
        return found[0] if found else None

    def recall(self, project, query, domain=None, environment="local", versions=None, limit=5):
        """As aprendizagens deste projeto (e as genéricas) que partilham palavras com o pedido.

        `fact` só é verdadeiro para o que foi verificado no mesmo ambiente e versões; o contradito vem à parte,
        para não voltar a ser usado, e o obsoleto não vem.
        """
        words = set(re.findall(r"[^\W_]{3,}", str(query or "").lower())) - _STOPWORDS
        domain = None if _normal(domain) == "geral" else domain
        rows = self._rows("(project = ? OR scope = 'generic') AND status != 'obsolete'", (redact(project),))
        ranked = []
        for row in rows:
            # O domínio ordena mas não exclui: de outro domínio bastam duas palavras em comum.
            related = domain and _normal(row["domain"]) in (_normal(redact(domain)), "geral")
            text = " ".join([row["domain"]] + [row.get(field, "") for field in TEXT_FIELDS]).lower()
            score = len(words & set(re.findall(r"[^\W_]{3,}", text)))
            if score < (2 if domain and not related else 1):
                continue
            score += 2 if related and same_domain(row, domain) else 0
            # Um facto de um domínio só o é num pedido desse domínio.
            same = (same_context(row, environment, versions) and _intact(row["domain"])
                    and (_normal(row["domain"]) == "geral" or bool(domain) and same_domain(row, domain)))
            near = compatible(row, domain, environment, versions)
            if row["project"] == redact(project):
                item = dict(row, score=score, same_context=same, compatible=near,
                            fact=row["status"] == "verified" and same)
            else:
                if not portable(row, row["project"]):
                    continue
                item = {name: row.get(name) for name in SHARED_FIELDS}
                item.update(score=score, same_context=False, compatible=near, fact=False)
            ranked.append(item)
        # O que serve este pedido vem primeiro: o limite não o pode deixar de fora.
        ranked.sort(key=lambda item: (item["fact"], item["compatible"], item["score"], item["seen"]), reverse=True)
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

    def set_status(self, identity, status, reason, project):
        if status not in STATUSES:
            raise ValueError("status: " + ", ".join(STATUSES))
        if not str(reason or "").strip():
            raise ValueError("Indica o motivo")
        with self._open() as db:
            db.execute("BEGIN IMMEDIATE")  # ler e escrever na mesma transação: um record concorrente não se perde
            found = db.execute("SELECT record FROM learnings WHERE id = ? AND project = ?",
                               (identity, redact(project))).fetchone()
            if found is None:
                raise ValueError("Aprendizagem desconhecida neste projeto: " + identity)
            row = json.loads(found[0])
            if status == "verified" and not any(str(item or "").strip() for item in row["evidence"]):
                raise ValueError("Uma aprendizagem verificada exige evidência")
            row["history"] = (row.get("history") or [])[-19:] + [{"from": row["status"], "to": status,
                                                                  "reason": redact(reason), "at": _now()}]
            row["status"] = status
            db.execute("UPDATE learnings SET status = ?, record = ?, updated_at = ? WHERE id = ?",
                       (status, json.dumps(row, ensure_ascii=False, sort_keys=True), _now(), identity))
        return row

    def forget(self, identity, reason, project):
        """Apaga o conteúdo de vez, a pedido: fica só a linha de registo de que existiu e porquê."""
        if not str(reason or "").strip():
            raise ValueError("Indica o motivo")
        with self._open() as db:
            db.execute("PRAGMA secure_delete = ON")
            if not db.execute("DELETE FROM learnings WHERE id = ? AND project = ?",
                              (identity, redact(project))).rowcount:
                raise ValueError("Aprendizagem desconhecida neste projeto: " + identity)
            db.execute("CREATE TABLE IF NOT EXISTS forgotten (id TEXT, reason TEXT, at TEXT)")
            db.execute("INSERT INTO forgotten VALUES (?, ?, ?)", (identity, redact(reason), _now()))


def learn_packet(memory, project, request_id, coordinator, outcome=True, closing=False):
    """O que um pacote `collab` ensinou: findings bloqueantes, testes falhados e, com `outcome`, o desfecho.

    É o único registo, comum ao grafo e ao `collab`: cada ocorrência tem a sua referência e entra uma vez.
    O sucesso de um pacote `critical` do grafo só se regista no fecho do grafo (`closing`), já autorizado."""
    packet = json.loads(coordinator.packet_file(request_id).read_text(encoding="utf-8"))
    base = {"project": project, "domain": packet.get("domain") or "geral",
            "environment": packet.get("environment") or "local"}
    learned = []
    request = occurrence(request_id, packet)
    awaits_graph = packet.get("profile") == "critical" and packet.get("caller") == "graph" and not closing

    def keep(reference, commit, **fields):
        entry = dict(base, versions={"head": commit or coordinator.head() or ""}, evidence=[reference], **fields)
        saved = memory.record(entry, occurrence=reference)
        if saved:
            learned.append(saved["id"])

    for round_ in packet.get("rounds") or []:
        for item in [item for item in round_.get("findings") or [] if item.get("blocking")]:
            if unmet_criterion(item):
                continue
            keep("collab:%s ronda %s finding %s" % (request, round_.get("n"), item.get("fp")), round_.get("head"),
                 situation=item["message"], action="corrigir " + str(item.get("file") or "."), outcome="failure",
                 cause=item["message"], fix=item.get("recommendation"), prevention=item.get("recommendation"))
    for test in packet.get("tests") or []:
        if test.get("result") == "fail":
            keep("collab:%s teste %s %s" % (request, test.get("suite"), test.get("at")), test.get("head"),
                 situation="Teste falhado: %s" % test.get("suite"), action="teste %s" % test.get("suite"),
                 outcome="failure", cause=str(test.get("output") or "")[-300:])
    if outcome and packet.get("state") in ("done", "escalated"):
        current = coordinator.status(request_id)
        objective = str(packet.get("objective") or "").strip()  # inteiro: é o que identifica o pedido
        notes = [item.get("note") for item in packet.get("implemented") or [] if item.get("note")]
        if current["state"] == "done" and not awaits_graph:
            keep("collab:%s revisão no digest %s pacote %s" % (
                     request, str(current.get("digest"))[:12], str(current.get("identity") or "")[:12]), None,
                 situation=objective, action=objective, outcome="success", status="verified",
                 fix=notes[-1] if notes else "")
        elif current["state"] == "escalated":
            rounds = packet.get("rounds") or []
            left = [item for item in (rounds[-1].get("findings") or [] if rounds else []) if item.get("blocking")]
            errors = [item.get("message") for item in left if not unmet_criterion(item)]
            # Só critérios por cumprir: não há erro a lembrar.
            if errors or not left:
                keep("collab:%s escalado" % request, None, situation=objective, action=objective, outcome="failure",
                     cause="; ".join(errors[:5]) or "; ".join(current.get("blocking") or []) or packet.get("reason"))
    return learned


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
