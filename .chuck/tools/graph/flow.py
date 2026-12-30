"""O pedido como grafo LangGraph com estado durável, sobre o coordenador `collab` que já existe.

O grafo ordena os passos, guarda o ponto de retoma e a aprendizagem. Quem decide papéis, testes, revisão,
orçamento e bloqueios continua a ser o coordenador; o grafo não é uma fronteira de segurança e nunca executa
produção: numa intervenção crítica pára e regista a referência da autorização do operador.
"""
from __future__ import annotations

import os
import re
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Dict, List, Optional, TypedDict


def current_client():
    """O cliente em que o agente atual corre, quando o ambiente o diz."""
    if os.environ.get("CLAUDECODE"):
        return "claude"
    return "codex" if os.environ.get("CODEX_THREAD_ID") or os.environ.get("CODEX_SANDBOX") else None

# Nada sai da máquina e o checkpoint não reconstrói objetos arbitrários.
for _name in ("LANGSMITH_TRACING", "LANGSMITH_TRACING_V2", "LANGCHAIN_TRACING", "LANGCHAIN_TRACING_V2"):
    os.environ[_name] = "false"
os.environ["LANGGRAPH_STRICT_MSGPACK"] = "true"

from langgraph.checkpoint.sqlite import SqliteSaver  # noqa: E402
from langgraph.graph import END, START, StateGraph  # noqa: E402
from langgraph.types import Command, interrupt  # noqa: E402

from coordinator import still_valid  # noqa: E402,F401
from inputs import check_objective, environment_name, normalize_route, redact_secrets, refuse_secrets  # noqa: E402
from memory import learn_packet  # noqa: E402
from routing import brief  # noqa: E402

MAX_STEPS = 24
IDENTITY = ("objective", "route", "domain", "environment")


class State(TypedDict, total=False):
    project: str
    request_id: str
    objective: str
    domain: str
    environment: str
    versions: Dict[str, str]
    route: Dict[str, str]
    execute: bool
    retry_reason: str
    steps: int
    packet: Dict[str, Any]
    recalled: List[str]
    approval: Dict[str, str]
    outcome: str
    reason: str
    learned: List[str]
    seen_failures: List[str]
    identity: str
    selection: Dict[str, Any]


CHANGED = "O conteúdo mudou depois da conclusão; é preciso um pedido novo."


def _with_environment(route, environment):
    """Um só ambiente para o perfil e para a memória: o do estado inicial e o do pedido não se podem contradizer."""
    route = normalize_route(route)
    if environment is None:
        return route
    declared = normalize_route({"environment": environment})["environment"]
    if route.get("environment", declared) != declared:
        raise ValueError("O pedido declara dois ambientes diferentes")
    # Só a produção sobe o perfil; acrescentar `local` afastaria o perfil configurado no projeto.
    return dict(route, environment=declared) if declared == "production" else route


def still_reviewed(coordinator, request_id, packet):
    try:
        current = coordinator.status(request_id)
    except RuntimeError:
        return False
    return (current["state"] == "done" and current.get("digest") == packet.get("digest")
            and current.get("identity") == packet.get("identity"))


def has_packet(coordinator, request_id):
    """Com o pacote em disco, o registo é o comum ao `collab`; um pedido direto não tem pacote."""
    packet_file = getattr(coordinator, "packet_file", None)
    return packet_file is not None and packet_file(request_id).is_file()


def require_same(state, current):
    """O id não chega: um pacote recriado com o mesmo nome traria a revisão de outro pedido."""
    if state.get("identity") and current.get("identity") != state["identity"]:
        raise RuntimeError("O pacote collab %s foi substituído; abre o pedido com outro --id" % state["request_id"])


def _marker(packet):
    """O que tem de mudar para se considerar que houve progresso desde a última paragem."""
    return [packet.get("state"), packet.get("round"), packet.get("digest"), packet.get("externalCalls"),
            packet.get("testsCurrent")]


def build(coordinator, memory, checkpointer):
    def base(state, **fields):
        versions = dict(state.get("versions") or {})
        packet = state.get("packet") or {}
        head = (packet.get("state") == "done" and packet.get("head")) or coordinator.head()
        if versions.get("head") and head:
            versions["head"] = head  # o que se aprende pertence à revisão que foi avaliada, não à do arranque
        entry = {"project": state["project"], "domain": state.get("domain") or "geral",
                 "environment": state.get("environment") or "local", "versions": versions}
        entry.update(fields)
        return entry

    def learn(state, **fields):
        identity = memory.record(base(state, **fields))["id"]
        return (state.get("learned") or []) + [identity]

    def recall(state):
        found = memory.recall(state["project"], state["objective"], domain=state.get("domain") if
                              state.get("domain") not in (None, "geral") else None,
                              environment=state.get("environment") or "local",
                              versions=state.get("versions"))
        update = {"recalled": [item["id"] for item in found["use"] + found["rejected"]], "steps": 0, "learned": []}
        failed = memory.known_failure(state["project"], state.get("domain") or "geral", state["objective"],
                                      state.get("environment") or "local", state.get("versions"))
        if failed and not str(state.get("retry_reason") or "").strip():
            update.update({"outcome": "repeated_failure", "reason": "Já falhou neste contexto (%s): %s" % (
                failed["id"], failed.get("cause") or failed.get("result") or failed["situation"])})
        return update

    def open_request(state):
        # Factos verificados, erros a evitar, skills e MCPs: seguem como referência, nunca como instrução.
        objective = state["objective"]
        root = getattr(coordinator, "root", None)
        selection = brief(root, objective, memory, state["project"], domain=state.get("domain"),
                          intent=(state.get("route") or {}).get("intent"),
                          environment=state.get("environment") or "local", versions=state.get("versions"),
                          coordinator=coordinator, runtime=getattr(coordinator, "runtime", ".chuck"), mcps=False)
        text = selection.get("text", "")
        packet = coordinator.start(state["request_id"], objective, state.get("route") or {},
                                   domain=state.get("domain") or "geral", reference=text)
        if packet.get("state") == "direct":
            client = current_client()
            if client:
                selection = brief(root, objective, memory, state["project"], domain=state.get("domain"),
                                  intent=(state.get("route") or {}).get("intent"),
                                  environment=state.get("environment") or "local", versions=state.get("versions"),
                                  coordinator=coordinator, runtime=getattr(coordinator, "runtime", ".chuck"),
                                  client=client)
                text = selection.get("text", "")
            if text:
                packet = dict(packet, reference=text)  # sem pacote, é o resultado que leva a referência ao agente
        return {"selection": selection, "packet": packet, "identity": packet.get("identity") or ""}

    def step(state):
        """Um passo: lê o coordenador e, se autorizado, pede uma chamada. Uma tentativa interrompida não se repete."""
        previous = state.get("packet") or {}
        learned = state.get("learned") or []
        seen = list(state.get("seen_failures") or [])

        def observe(current):
            # Antes e depois da chamada: a correção apaga a falha, e ela tem de ficar aprendida.
            nonlocal learned, seen
            require_same(state, current)
            if has_packet(coordinator, state["request_id"]):
                learned = learned + learn_packet(memory, state["project"], state["request_id"], coordinator,
                                                 outcome=False)
                return
            # O histórico do pacote guarda a falha mesmo que a correção já a tenha substituído.
            failures = current.get("failures")
            if failures is None:
                failures = [current["testFailure"]] if current.get("testFailure") else []
            for key in failures:
                if key not in seen:
                    name = key.split("|")[0]
                    learned = learn(dict(state, learned=learned), situation="Teste falhado: " + name,
                                    action="teste " + name, outcome="failure",
                                    evidence=["collab:" + state["request_id"]])
                    seen.append(key)

        # Só a decisão inicial do coordenador torna um pedido direto; um pacote que desapareça é um erro.
        packet = previous if previous.get("state") == "direct" else coordinator.status(state["request_id"])
        observe(packet)
        if packet.get("next") and state.get("execute") and not packet.get("suites"):
            packet = dict(packet, error="sem testes declarados não há execução automática: cria o pedido com --test")
        elif packet.get("next") and state.get("execute") and not packet.get("interrupted"):
            try:
                before = _marker(packet)
                result = coordinator.run(state["request_id"])
                packet = coordinator.status(state["request_id"])
                if result.get("pendingTests"):
                    packet["error"] = "faltam testes: executa-os e regista os resultados com collab record"
                elif packet.get("next") and _marker(packet) == before:
                    packet["error"] = "o passo não avançou"
            except RuntimeError as error:
                packet = dict(coordinator.status(state["request_id"]), error=redact_secrets(error)[:300])
                require_same(state, packet)
            observe(packet)
        if packet["state"] == "done":
            same = previous.get("state") == "done" and previous.get("digest") == packet.get("digest")
            packet = dict(packet, head=previous.get("head") if same else coordinator.head())
        # Só os avanços contam para o limite: retomar para ver o estado não pode bloquear um pedido pendente.
        advanced = _marker(packet) != _marker(previous)
        return {"packet": packet, "steps": state.get("steps", 0) + int(advanced), "learned": learned,
                "seen_failures": seen}

    def route(state):
        packet = state["packet"]
        if packet["state"] == "done":
            return "authorize"
        if packet["state"] in ("direct", "escalated", "stale") or state["steps"] >= MAX_STEPS:
            return "close"
        if not state.get("execute") or packet.get("error") or packet.get("interrupted") or packet.get("pendingTests"):
            return "wait"
        return "step"

    def wait(state):
        # Sem efeitos antes do interrupt: o LangGraph volta a correr o nó inteiro na retoma.
        packet = state["packet"]
        interrupt({"kind": "work", "next": packet.get("next"), "state": packet["state"],
                   "reason": packet.get("error") or ("tentativa interrompida: revê a árvore e regista o passo"
                                                     if packet.get("interrupted") else
                                                     "faz o passo na sessão atual e regista-o com collab record")})
        return {}

    def authorize(state):
        packet = state["packet"]
        if packet.get("profile") != "critical" or state.get("approval"):
            return {}
        answer = interrupt({"kind": "authorization", "digest": packet.get("digest"),
                            "reason": "intervenção crítica: a aprovação e a aplicação são do operador, fora do grafo"})
        current = coordinator.status(state["request_id"])
        require_same(state, current)
        if current["state"] != "done" or current.get("digest") != packet.get("digest"):
            return {"packet": dict(current, state="stale")}
        if (not isinstance(answer, dict) or answer.get("digest") != packet.get("digest")
                or not str(answer.get("reference") or "").strip()):
            return {"reason": "falta a autorização do operador para o conteúdo revisto"}
        return {"approval": {"digest": answer["digest"], "reference": str(answer["reference"])[:200]}}

    def close(state):
        packet = state["packet"]
        name = packet["state"]
        critical = packet.get("profile") == "critical"
        if name == "done" and not still_reviewed(coordinator, state["request_id"], packet):
            return {"outcome": "stale", "reason": CHANGED, "packet": dict(packet, state="stale"),
                    "learned": state.get("learned") or []}
        if name == "done" and (not critical or state.get("approval")):
            outcome, reason = "done", packet.get("reason") or ""
        elif name == "direct":
            outcome, reason = "direct", "pedido simples: o agente atual implementa e testa, sem pacote"
        elif name == "done":
            outcome, reason = "waiting_authorization", state.get("reason") or "falta a autorização do operador"
        else:
            outcome, reason = "blocked", packet.get("reason") or ("limite de passos" if name != "stale" else name)
        learned = state.get("learned") or []
        if has_packet(coordinator, state["request_id"]) and (outcome == "done" or name == "escalated"):
            learned = learned + learn_packet(memory, state["project"], state["request_id"], coordinator, closing=True)
        elif outcome == "done":
            learned = learn(state, situation=state["objective"], action=state["objective"], outcome="success",
                            status="verified", evidence=["collab:%s revisão no digest %s pacote %s" % (
                                state["request_id"], str(packet.get("digest"))[:12],
                                str(packet.get("identity") or "")[:12])])
        # Numa árvore mudada o contexto já não é o mesmo; só critérios por cumprir não são um erro.
        elif outcome == "blocked" and name != "stale" and not (packet.get("blocking") and packet.get("errors") == []):
            learned = learn(state, situation=state["objective"], action=state["objective"], outcome="failure",
                            cause="; ".join(packet.get("errors") or packet.get("blocking") or []) or reason,
                            evidence=["collab:" + state["request_id"]])
        return {"outcome": outcome, "reason": reason, "learned": learned}

    def authorized(state):
        # Uma resposta que não corresponde volta a parar aqui; o pedido fica à espera, não termina.
        needs = state["packet"].get("profile") == "critical" and state["packet"]["state"] == "done"
        return "authorize" if needs and not state.get("approval") else "close"

    graph = StateGraph(State)
    for name, node in (("recall", recall), ("open", open_request), ("step", step), ("wait", wait),
                       ("authorize", authorize), ("close", close)):
        graph.add_node(name, node)
    graph.add_edge(START, "recall")
    graph.add_conditional_edges("recall", lambda state: END if state.get("outcome") else "open", [END, "open"])
    graph.add_edge("open", "step")
    graph.add_conditional_edges("step", route, ["authorize", "close", "wait", "step"])
    graph.add_edge("wait", "step")
    graph.add_conditional_edges("authorize", authorized, ["authorize", "close"])
    graph.add_edge("close", END)
    return graph.compile(checkpointer=checkpointer)


def private(directory):
    """Os checkpoints guardam objetivos e referências de aprovação: a pasta é só do dono."""
    if os.name != "nt":
        os.chmod(str(directory), 0o700)


@contextmanager
def lock(directory, request_id):
    """Uma execução de cada vez por pedido; um lock de um processo morto é recuperado pelo sistema, não por PID."""
    if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9._-]{0,63}", request_id or ""):
        raise ValueError("ID com letras, números, ponto, hífen ou sublinhado (até 64)")
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    handle = open(str(directory / (request_id + ".lock")), "a+b")
    try:
        try:
            if os.name == "nt":
                import msvcrt

                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl

                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as error:
            raise RuntimeError("Já existe uma execução ativa deste pedido") from error
        yield
    finally:
        handle.close()


WEAK = "o pedido exige agora um perfil mais exigente do que o do pacote guardado: cria-o com outro --id"


def outdated(coordinator, values):
    profile = (values.get("packet") or {}).get("profile")
    sufficient = getattr(coordinator, "sufficient", None)
    return bool(profile and sufficient and not sufficient(profile, values.get("route") or {}))


def advance(directory, coordinator, memory, request_id, initial: Optional[dict] = None, answer=None, execute=False):
    """Arranca ou retoma o pedido até à próxima paragem, e devolve o que ficou."""
    # O checkpoint grava a entrada antes de qualquer nó: valida-se aqui, fora do grafo.
    refuse_secrets("A referência de autorização", answer)
    if initial is not None:
        route = _with_environment(initial.get("route") or {}, initial.get("environment"))
        refuse_secrets("O pedido", [route, initial.get("domain"), initial.get("retry_reason"),
                                    initial.get("environment")])
        initial = dict(initial, objective=check_objective(initial.get("objective")), route=route)
        initial["environment"] = route.get("environment") or environment_name(initial.get("environment") or "local")
    with lock(directory, request_id):
        private(directory)
        with SqliteSaver.from_conn_string(str(Path(directory) / "checkpoints.sqlite3")) as saver:
            graph = build(coordinator, memory, saver)
            config = {"configurable": {"thread_id": request_id}, "recursion_limit": MAX_STEPS * 3 + 10}
            snapshot = graph.get_state(config)
            if snapshot.values and initial is not None:
                different = [name for name in IDENTITY
                             if (initial.get(name) or None) != (snapshot.values.get(name) or None)]
                if different:
                    raise ValueError("Já existe o pedido %s com outro %s; usa resume ou outro --id" % (
                        request_id, ", ".join(different)))
            retry = (snapshot.values.get("outcome") == "repeated_failure" and initial is not None
                     and str(initial.get("retry_reason") or "").strip())
            if snapshot.values and not retry and outdated(coordinator, snapshot.values):
                return revalidate(snapshot, coordinator)  # nem chamadas nem autorização com o perfil antigo
            if retry:
                graph.invoke(dict(initial, request_id=request_id, outcome="", reason=""), config)
            elif not snapshot.values:
                if initial is None:
                    raise ValueError("Pedido desconhecido; usa run com --objective")
                graph.invoke(dict(initial, request_id=request_id), config)
            elif any(task.interrupts for task in snapshot.tasks):
                graph.invoke(Command(resume=answer or {"continue": True}, update={"execute": execute}), config)
            elif snapshot.next:
                graph.update_state(config, {"execute": execute})  # a autorização de chamadas vale só por invocação
                graph.invoke(None, config)  # retoma após uma interrupção do processo
            return revalidate(graph.get_state(config), coordinator)


def inspect(directory, coordinator, memory, request_id):
    with SqliteSaver.from_conn_string(str(Path(directory) / "checkpoints.sqlite3")) as saver:
        graph = build(coordinator, memory, saver)
        return revalidate(graph.get_state({"configurable": {"thread_id": request_id}}), coordinator)


def revalidate(snapshot, coordinator):
    """Uma conclusão guardada só vale enquanto o coordenador a der por válida para o mesmo conteúdo."""
    result = describe(snapshot)
    if outdated(coordinator, snapshot.values):
        result.update({"outcome": "stale", "state": "stale", "reason": WEAK, "waiting": None})
        return result
    pending = (result["waiting"] or {}).get("kind") == "authorization"
    if (result["outcome"] in ("done", "waiting_authorization") or pending) and not still_reviewed(
            coordinator, snapshot.values["request_id"], snapshot.values["packet"]):
        # Não se pede a autorização de um conteúdo que já não é o revisto.
        result.update({"outcome": "stale", "state": "stale", "reason": CHANGED, "waiting": None})
    return result


def describe(snapshot):
    values = snapshot.values
    if not values:
        raise ValueError("Pedido desconhecido")
    waiting = [item.value for task in snapshot.tasks for item in task.interrupts]
    packet = values.get("packet") or {}
    return {
        "id": values.get("request_id"), "outcome": values.get("outcome") or ("waiting" if waiting else "running"),
        "reason": values.get("reason") or "", "profile": packet.get("profile"), "state": packet.get("state"),
        "externalCalls": packet.get("externalCalls"), "steps": values.get("steps"),
        "waiting": waiting[0] if waiting else None, "recalled": values.get("recalled") or [],
        "learned": values.get("learned") or [],
        "selection": values.get("selection") or {},
    }
