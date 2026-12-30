"""Adaptador do `collab`, só com a biblioteca padrão: serve o grafo e a consulta da memória sem LangGraph."""
from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import tempfile
from pathlib import Path

from inputs import check_objective, refuse_secrets

SUITE_NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]{0,63}")
RANK = {"direct": 0, "collaborative": 1, "critical": 2}


# O que o `trim` do JavaScript remove: difere do `strip` do Python no U+0085, U+001C a U+001F e U+FEFF.
JS_SPACE = ("\t\n\v\f\r \u00a0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a"
            "\u2028\u2029\u202f\u205f\u3000\ufeff")


def _suite(declaration):
    """(nome, comando, argv) como o `parseSuites` do collab os lê, ou None se ele recusar a declaração."""
    name, separator, command = str(declaration).partition("=")
    name, command = name.strip(JS_SPACE), command.strip(JS_SPACE)
    if not separator or not SUITE_NAME.fullmatch(name) or not command:
        return None
    argv = None
    if command.startswith("["):
        try:
            argv = json.loads(command)
        except ValueError:
            return None
        if not (isinstance(argv, list) and argv
                and all(isinstance(item, str) and "\0" not in item for item in argv)):
            return None
    return name, command, argv


def _enough(coordinator, request_id, current):
    """A revisão citada tem de continuar a bastar para o que o pedido original hoje exige."""
    sufficient = getattr(coordinator, "sufficient", None)
    if sufficient is None:
        return True
    try:
        return sufficient(current.get("profile"), coordinator.route_of(request_id))
    except (RuntimeError, OSError, ValueError, KeyError):
        return False


UNMET_CRITERION = "Cumprir o critério e verificar novamente."  # a recomendação que o `collab` põe num critério


def unmet_criterion(finding):
    """Um critério por cumprir é o estado do pedido, não um erro que se evite noutro."""
    return finding.get("file") == "." and finding.get("recommendation") == UNMET_CRITERION


def occurrence(request_id, packet):
    """A referência de um pacote concreto: o mesmo identificador pode servir outro noutra worktree."""
    born = packet.get("uid") or "%s|%s" % (packet.get("createdAt"), packet.get("base"))
    return "%s#%s" % (request_id, hashlib.sha256(born.encode("utf-8")).hexdigest()[:8])


def _same_occurrence(owner, request_id, cited):
    """As provas antigas não levam sufixo; as outras só valem para o pacote que as produziu."""
    packet_file = getattr(owner, "packet_file", None)
    if not cited or packet_file is None:
        return True
    try:
        stored = json.loads(packet_file(request_id).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    return occurrence(request_id, stored) == "%s#%s" % (request_id, cited)


def still_valid(coordinator, item):
    """Um sucesso aprendido pelo grafo só é facto se alguma das revisões citadas for a da árvore atual."""
    found = [match for match in (re.match(r"collab:([^\s#]+)(?:#(\w+))? revisão no digest (\w+)(?: pacote ?(\w*))?", reference)
                                 for reference in item.get("evidence") or []) if match]
    for match in found:
        # Pode haver pacotes homónimos noutras worktrees: conta o que tiver a identidade citada.
        for owner in _owners(coordinator, match.group(1)):
            try:
                current = owner.status(match.group(1))
            except (RuntimeError, OSError, ValueError):
                continue
            if (current["state"] == "done" and str(current.get("digest") or "").startswith(match.group(3))
                    and str(current.get("identity") or "")[:12] == (match.group(4) or "")
                    and _same_occurrence(owner, match.group(1), match.group(2))
                    and _enough(owner, match.group(1), current)):
                return True
    return not found


def _owners(coordinator, request_id):
    """Os checkouts que guardam um pacote com este id. Outra worktree só serve se ambas estiverem limpas no
    mesmo commit."""
    packet_file = getattr(coordinator, "packet_file", None)
    if packet_file is None or packet_file(request_id).is_file():
        yield coordinator
    if packet_file is None:
        return
    here = coordinator.clean_head()
    for tree in coordinator.worktrees() if here else []:
        other = Coordinator(tree, coordinator.runtime)
        if (other.root.resolve() != coordinator.root.resolve() and other.packet_file(request_id).is_file()
                and other.clean_head() == here):
            yield other


class Coordinator:
    """Adaptador do `collab`: só lê o estado e pede o passo seguinte; nunca escreve no pacote."""

    def __init__(self, root, runtime=".chuck"):
        self.root, self.runtime = Path(root), runtime

    def _call(self, *args):
        result = subprocess.run(["node", self.runtime + "/tools/chuck-toolkit.mjs", "collab", *args, "--project", "."],
                                cwd=str(self.root), capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=960,
                                # O grafo já consulta e regista a memória: o collab não repete.
                                env=dict(os.environ, CHUCK_MEMORY_CALLER="graph"))
        start = result.stdout.find("{")
        if result.returncode not in (0, 3) or start < 0:
            lines = (result.stderr or result.stdout).strip().splitlines()
            raise RuntimeError(lines[-1][:300] if lines else "O coordenador não respondeu")
        return json.loads(result.stdout[start:])

    def packet_file(self, request_id):
        return self.root / self.runtime / "state" / "collab" / (request_id + ".json")

    def wanted(self, route):
        """O perfil que o pedido exige com as regras atuais."""
        args = []
        for name in ("intent", "complexity", "risk", "environment"):
            if route.get(name):
                args += ["--" + name, route[name]]
        default = self._call("profile")["default"]
        wanted = self._call("route", *args)["profile"]
        return default if wanted != "critical" and not args and default != "auto" else wanted

    def sufficient(self, profile, route):
        """Um pedido guardado antes de as regras passarem a exigir mais não se retoma com o perfil antigo."""
        return RANK.get(profile, 0) >= RANK.get(self.wanted(route), 2)

    def check_reuse(self, stored, route):
        """Um pacote já existente só serve se for pelo menos tão exigente como o pedido e tiver as mesmas suites."""
        wanted = self.wanted(route)
        suites = stored.get("suites") or []
        if not all(isinstance(item, dict) and isinstance(item.get("name"), str) for item in suites):
            return False
        declared = route.get("test") or []
        asked = [_suite(item) for item in declared]
        kept = [(item.get("name"), item.get("command"), item.get("argv")) for item in suites]
        # O que corre é o `argv` e o resultado identifica-se pelo nome: tudo tem de vir do que foi declarado.
        # Uma suite a mais no pacote correria sem o pedido atual a ter declarado.
        expected = {suite[0]: suite[1:] for suite in asked if suite}
        return (RANK.get(stored.get("profile"), 0) >= RANK.get(wanted, 2)
                and len(expected) == len(asked) == len(kept)
                and {name: (command, argv) for name, command, argv in kept} == expected)

    def head(self):
        result = subprocess.run(["git", "rev-parse", "HEAD"], cwd=str(self.root), capture_output=True, text=True)
        return result.stdout.strip()[:12] if result.returncode == 0 else None

    def _lines(self, *args):
        result = subprocess.run(["git", *args], cwd=str(self.root), capture_output=True, text=True, encoding="utf-8",
                                errors="replace")
        return result.stdout.splitlines() if result.returncode == 0 else None

    def clean_head(self):
        """O commit atual, só quando não há nada por guardar."""
        return self.head() if self._lines("status", "--porcelain") == [] else None

    def worktrees(self):
        return [line[9:] for line in self._lines("worktree", "list", "--porcelain") or []
                if line.startswith("worktree ")]

    def _origin(self, request_id):
        return self.root / self.runtime / "state" / "graph" / "requests" / (request_id + ".json")

    def route_of(self, request_id):
        """A rota do pedido original: a do grafo ou, num pacote aberto diretamente, a que o `collab start` guardou.

        Sem nenhuma não se sabe o que foi pedido: falha, em vez de assumir um pedido vazio."""
        origin = self._origin(request_id)
        if origin.is_file():
            return json.loads(origin.read_text(encoding="utf-8")).get("route") or {}
        packet = json.loads(self.packet_file(request_id).read_text(encoding="utf-8"))
        route = packet.get("route")
        if packet.get("caller") == "graph" or not isinstance(route, dict):
            raise ValueError("Falta o registo da origem do pedido")
        return route

    def _same_request(self, request_id, stored, base, route, domain):
        """O objetivo original fica guardado à parte: o texto enviado pode levar referências acrescentadas."""
        text = str(stored.get("objective") or "")
        origin = self._origin(request_id)
        if not origin.is_file():
            # Um pacote aberto fora do grafo não diz para que ambiente foi revisto.
            return text == base and not route.get("environment")
        saved = json.loads(origin.read_text(encoding="utf-8"))
        # `sent`: pacotes abertos antes de as referências irem à parte.
        return (saved["objective"] == base and text in (base, saved.get("sent"))
                and saved.get("route") == route and saved.get("domain") == domain)

    def start(self, request_id, objective, route, domain="geral", reference=""):
        # Antes de qualquer ficheiro: o que for recusado não chega ao disco.
        check_objective(objective)
        refuse_secrets("O pedido", route)
        if self.packet_file(request_id).is_file():
            # Só se retoma o pacote do mesmo pedido: outro herdaria uma revisão que não é sua.
            stored = json.loads(self.packet_file(request_id).read_text(encoding="utf-8"))
            if (not self._same_request(request_id, stored, objective, route, domain) or not self.check_reuse(stored, route)
                    or any((stored.get(name) or None) != (route.get(name) or None) for name in ("contract", "risk"))):
                raise ValueError("Já existe um pacote %s de outro pedido; usa outro --id" % request_id)
        else:
            args = ["start", "--id", request_id] + ([] if domain == "geral" else ["--domain", domain])
            for name, value in sorted(route.items()):
                for item in value if isinstance(value, list) else [value]:
                    args += ["--" + name, item]
            origin = self._origin(request_id)
            origin.parent.mkdir(parents=True, exist_ok=True)
            origin.write_text(json.dumps({"objective": objective, "route": route, "domain": domain}), encoding="utf-8")
            with tempfile.TemporaryDirectory(prefix="chuck-objective-") as folder:
                # Por ficheiro: a linha de comandos do Windows limita o tamanho dos argumentos.
                sent = Path(folder) / "objective.txt"
                sent.write_text(objective, encoding="utf-8", newline="")
                if reference:
                    extra = Path(folder) / "reference.txt"
                    extra.write_text(reference, encoding="utf-8", newline="")
                    args += ["--reference-file", str(extra)]
                answer = self._call(*args, "--objective-file", str(sent))
            if answer.get("packet") is False:
                return {"profile": answer["profile"], "state": "direct", "next": None}
        return self.status(request_id)

    def status(self, request_id):
        if not self.packet_file(request_id).is_file():
            raise RuntimeError("O pacote collab %s desapareceu; a revisão exigida não se dispensa" % request_id)
        answer = self._call("status", "--id", request_id)
        stored = json.loads(self.packet_file(request_id).read_text(encoding="utf-8"))
        rounds = stored.get("rounds") or []
        fixed = [stored.get(name) for name in ("createdAt", "objective", "profile", "contract", "risk", "base", "suites")]
        answer.update({
            "identity": hashlib.sha256(json.dumps(fixed, sort_keys=True).encode("utf-8")).hexdigest(),
            "failures": ["%s|%s|%s" % (item.get("suite"), item.get("digest"), item.get("environment"))
                         for item in stored.get("tests") or [] if item.get("result") == "fail"],
            "suites": len(stored.get("suites") or []),
            "digest": (rounds[-1]["digest"] if answer["state"] == "done" and rounds else stored.get("digest")),
            "interrupted": bool(stored.get("pendingAttempt")),
            "testFailure": (stored.get("testFailure") or {}).get("suite"),
            "blocking": [item["message"] for item in (rounds[-1]["findings"] if rounds else []) if item.get("blocking")][:5],
            "errors": [item["message"] for item in (rounds[-1]["findings"] if rounds else [])
                       if item.get("blocking") and not unmet_criterion(item)][:5],
        })
        return answer

    def run(self, request_id):
        return self._call("run", "--id", request_id, "--execute")
