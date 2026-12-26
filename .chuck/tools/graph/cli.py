"""Linha de comandos da memória e do grafo. Ver `docs/TOOLKIT.md`."""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

from coordinator import Coordinator, still_valid  # noqa: E402
from inputs import check_objective, normalize_route  # noqa: E402
from memory import STATUSES, Memory  # noqa: E402
from routing import select  # noqa: E402

DEGRADED = ("LangGraph indisponível: modo degradado. A memória funciona; o grafo não corre nem retoma. "
            "Instala com `graph setup` ou segue com `collab`.")


def venv_path():
    """Fora do projeto: um ambiente virtual na árvore faz falhar o scanner de publicação."""
    return Path(os.environ.get("CHUCK_GRAPH_VENV") or Path.home() / ".chuck" / "graph-venv")


def paths(project):
    root = Path(project).resolve()
    state = root / ".chuck" / "state" / "graph"
    return root, state


def head(root):
    result = subprocess.run(["git", "rev-parse", "HEAD"], cwd=str(root), capture_output=True, text=True)
    return result.stdout.strip()[:12] if result.returncode == 0 else ""


def langgraph_version():
    try:
        from importlib.metadata import version

        import flow  # noqa: F401

        return version("langgraph")
    except Exception:
        return None


def setup():
    """Cria o ambiente próprio do runtime. Descarrega do PyPI só as versões fixadas em requirements.txt."""
    venv = venv_path()
    venv.parent.mkdir(parents=True, exist_ok=True)
    subprocess.run([sys.executable, "-m", "venv", str(venv)], check=True)
    python = venv / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")
    subprocess.run([str(python), "-m", "pip", "install", "--quiet", "--disable-pip-version-check", "--no-deps",
                    "-r", str(HERE / "requirements.txt")], check=True)
    subprocess.run([str(python), "-m", "pip", "check"], check=True)
    return str(python)


def parser():
    top = argparse.ArgumentParser(prog="chuck graph")
    top.add_argument("--project", default=".")
    commands = top.add_subparsers(dest="command", required=True)
    commands.add_parser("doctor")
    commands.add_parser("setup")
    for name in ("run", "resume", "status"):
        command = commands.add_parser(name)
        command.add_argument("--id", required=True)
        if name == "run":
            command.add_argument("--objective", required=True)
            for option in ("intent", "complexity", "risk", "contract"):
                command.add_argument("--" + option)
            command.add_argument("--target-environment")
            command.add_argument("--domain", default="geral")
            command.add_argument("--test", action="append", help="Suite nome=comando, como em collab start")
            command.add_argument("--retry-reason", help="Repetir apesar de já ter falhado neste contexto")
        if name != "status":
            command.add_argument("--execute", action="store_true", help="Autoriza chamadas aos agentes externos")
        if name == "resume":
            command.add_argument("--approve-digest")
            command.add_argument("--reference")
    skills = commands.add_parser("skills")
    skills.add_argument("objective")
    skills.add_argument("--domain")
    skills.add_argument("--intent")
    record = commands.add_parser("record")
    record.add_argument("--file", type=Path, required=True)
    recall = commands.add_parser("recall")
    recall.add_argument("query")
    recall.add_argument("--domain")
    recall.add_argument("--target-environment", default="local")
    mark = commands.add_parser("mark")
    mark.add_argument("id")
    mark.add_argument("status", choices=STATUSES)
    mark.add_argument("--reason", required=True)
    forget = commands.add_parser("forget")
    forget.add_argument("id")
    forget.add_argument("--reason", required=True)
    return top


def run(argv):
    args = parser().parse_args(argv)
    root, state = paths(args.project)
    if args.command == "setup":
        return {"python": setup()}
    if args.command == "doctor":
        found = langgraph_version()
        return {"python": sys.version.split()[0], "langgraph": found, "mode": "graph" if found else "degraded",
                **({} if found else {"note": DEGRADED})}
    if args.command == "skills":
        return select(root, args.objective, domain=args.domain, intent=args.intent)
    memory = Memory(state / "learnings.sqlite3")
    if args.command == "record":
        entry = json.loads(args.file.read_text(encoding="utf-8"))
        entry.setdefault("project", root.name)
        entry.setdefault("versions", {"head": head(root)})
        return memory.record(entry)
    if args.command == "recall":
        found = memory.recall(root.name, args.query, domain=args.domain, environment=args.target_environment,
                              versions={"head": head(root)})
        coordinator = Coordinator(root)
        for item in found["use"] + found["rejected"]:
            item["fact"] = item["fact"] and still_valid(coordinator, item)
        return found
    if args.command == "mark":
        return memory.set_status(args.id, args.status, args.reason)
    if args.command == "forget":
        memory.forget(args.id, args.reason)
        return {"forgotten": args.id}
    if not langgraph_version():
        return {"outcome": "degraded", "reason": DEGRADED}
    import flow

    coordinator = Coordinator(root)
    if args.command == "status":
        return flow.inspect(state, coordinator, memory, args.id)
    initial = None
    answer = None
    if args.command == "run":
        route = {name: getattr(args, name) for name in ("intent", "complexity", "risk", "contract")
                 if getattr(args, name) is not None}
        # Sem indicação, o coordenador aplica o perfil configurado no projeto.
        if args.target_environment is not None:
            route["environment"] = args.target_environment
        route = normalize_route(route)
        objective = check_objective(args.objective)
        if args.test:
            route["test"] = args.test
        initial = {"project": root.name, "objective": objective, "route": route,
                   "environment": route.get("environment") or "local", "execute": args.execute, "domain": args.domain,
                   "versions": {"head": head(root)}, "retry_reason": args.retry_reason or ""}
    elif args.approve_digest:
        answer = {"digest": args.approve_digest, "reference": args.reference}
    return flow.advance(state, coordinator, memory, args.id, initial=initial, answer=answer, execute=args.execute)


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    try:
        result = run(sys.argv[1:] if argv is None else argv)
    except (ValueError, RuntimeError, OSError, subprocess.CalledProcessError) as error:
        print("chuck graph: %s" % error, file=sys.stderr)
        return 1
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 3 if isinstance(result, dict) and result.get("outcome") in ("blocked", "degraded", "repeated_failure", "stale") else 0


if __name__ == "__main__":
    sys.exit(main())
