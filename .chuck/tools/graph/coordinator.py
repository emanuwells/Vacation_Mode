"""Adaptador do `collab`, só com a biblioteca padrão: serve o grafo e a consulta da memória sem LangGraph."""
from __future__ import annotations

import hashlib
import json
import re
import subprocess
from pathlib import Path

SUITE_NAME = re.compile(r"[A-Za-z0-9][A-Za-z0-9._-]{0,63}")
RANK = {"direct": 0, "collaborative": 1, "critical": 2}


def _argv_matches(suite):
    """O que corre é o `argv`: tem de ser o que o comando declarado produz."""
    command = str(suite.get("command") or "")
    try:
        expected = json.loads(command) if command.startswith("[") else None
    except ValueError:
        return False
    return suite.get("argv") == expected


def still_valid(coordinator, item):
    """Um sucesso aprendido pelo grafo só é facto se alguma das revisões citadas for a da árvore atual."""
    found = [match for match in (re.match(r"collab:(\S+) revisão no digest (\w+)(?: pacote ?(\w*))?", reference)
                                 for reference in item.get("evidence") or []) if match]
    for match in found:
        try:
            current = coordinator.status(match.group(1))
        except (RuntimeError, OSError, ValueError):
            continue
        if (current["state"] == "done" and str(current.get("digest") or "").startswith(match.group(2))
                and str(current.get("identity") or "")[:12] == (match.group(3) or "")):
            return True
    return not found


class Coordinator:
    """Adaptador do `collab`: só lê o estado e pede o passo seguinte; nunca escreve no pacote."""

    def __init__(self, root, runtime=".chuck"):
        self.root, self.runtime = Path(root), runtime

    def _call(self, *args):
        result = subprocess.run(["node", self.runtime + "/tools/chuck-toolkit.mjs", "collab", *args, "--project", "."],
                                cwd=str(self.root), capture_output=True, text=True, encoding="utf-8",
                                errors="replace", timeout=960)
        start = result.stdout.find("{")
        if result.returncode not in (0, 3) or start < 0:
            lines = (result.stderr or result.stdout).strip().splitlines()
            raise RuntimeError(lines[-1][:300] if lines else "O coordenador não respondeu")
        return json.loads(result.stdout[start:])

    def packet_file(self, request_id):
        return self.root / self.runtime / "state" / "collab" / (request_id + ".json")

    def check_reuse(self, stored, route):
        """Um pacote já existente só serve se for pelo menos tão exigente como o pedido e tiver as mesmas suites."""
        args = []
        for name in ("intent", "complexity", "risk", "environment"):
            if route.get(name):
                args += ["--" + name, route[name]]
        default = self._call("profile")["default"]
        wanted = self._call("route", *args)["profile"]
        if wanted != "critical" and not args and default != "auto":
            wanted = default
        declared = route.get("test") or []
        # Pares como o `parseSuites` do collab os lê: nome até ao primeiro `=`, comando depois.
        asked = [tuple(part.strip() for part in str(item).partition("=")[::2]) for item in declared]
        kept = [(str(item.get("name") or ""), str(item.get("command") or "")) for item in stored.get("suites") or []]
        names = [name for name, _ in kept]
        # Uma suite a mais no pacote correria sem o pedido atual a ter declarado.
        return (RANK.get(stored.get("profile"), 0) >= RANK.get(wanted, 2)
                and sorted(asked) == sorted(kept)
                and len(set(names)) == len(names)  # o coordenador identifica os resultados pelo nome
                and all(SUITE_NAME.fullmatch(name) for name in names)
                and all(_argv_matches(item) for item in stored.get("suites") or []))

    def head(self):
        result = subprocess.run(["git", "rev-parse", "HEAD"], cwd=str(self.root), capture_output=True, text=True)
        return result.stdout.strip()[:12] if result.returncode == 0 else None

    def _origin(self, request_id):
        return self.root / self.runtime / "state" / "graph" / "requests" / (request_id + ".json")

    def _same_request(self, request_id, stored, base, route, domain):
        """O objetivo original fica guardado à parte: o texto enviado pode levar referências acrescentadas."""
        text = str(stored.get("objective") or "")
        origin = self._origin(request_id)
        if not origin.is_file():
            # Um pacote aberto fora do grafo não diz para que ambiente foi revisto.
            return text == base.strip()[:600] and not route.get("environment")
        saved = json.loads(origin.read_text(encoding="utf-8"))
        return (saved["objective"] == base and text == saved["sent"].strip()[:600]
                and saved.get("route") == route and saved.get("domain") == domain)

    def start(self, request_id, objective, route, base=None, domain="geral"):
        base = base or objective
        if self.packet_file(request_id).is_file():
            # Só se retoma o pacote do mesmo pedido: outro herdaria uma revisão que não é sua.
            stored = json.loads(self.packet_file(request_id).read_text(encoding="utf-8"))
            if (not self._same_request(request_id, stored, base, route, domain) or not self.check_reuse(stored, route)
                    or any((stored.get(name) or None) != (route.get(name) or None) for name in ("contract", "risk"))):
                raise ValueError("Já existe um pacote %s de outro pedido; usa outro --id" % request_id)
        else:
            args = ["start", "--id", request_id, "--objective", objective]
            for name, value in sorted(route.items()):
                for item in value if isinstance(value, list) else [value]:
                    args += ["--" + name, item]
            origin = self._origin(request_id)
            origin.parent.mkdir(parents=True, exist_ok=True)
            origin.write_text(json.dumps({"objective": base, "sent": objective, "route": route, "domain": domain}), encoding="utf-8")
            answer = self._call(*args)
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
        })
        return answer

    def run(self, request_id):
        return self._call("run", "--id", request_id, "--execute")
