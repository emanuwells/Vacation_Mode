#!/usr/bin/env python3
"""Defesa complementar para Claude Code; não substitui permissões do SO."""
import json
import os
from pathlib import Path
import re
import shlex
import subprocess
import sys
from urllib.parse import unquote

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


# ---- Claude Code Cloud ------------------------------------------------------------------------
# Só corre com CLAUDE_CODE_REMOTE=true e vem antes de `decide`: localmente nada disto é avaliado. A VM não tem as
# permissões do operador nem os denies do checkout, por isso é mais estrito. Continua a ser heurística.
CLOUD_PUSH = re.compile(r"git push -u origin (claude/[A-Za-z0-9][A-Za-z0-9._/-]{0,100})")
CLOUD_SEPARATORS = {";", "&&", "||", "|", "&", "(", ")", ";;", "|&", "{", "}"}
CLOUD_PROTECTED = re.compile(
    r"(?:^|/)(?:\.claude|\.git)(?:/|$)|(?:^|/)\.chuck(?!/state(?:/|$))(?:/|$)|(?:^|/)(?:claude|agents)\.md$", re.I)
CLOUD_SHELLS = {"bash", "sh", "zsh", "dash", "eval", "pwsh", "powershell", "su", "xargs"}
CLOUD_GIT_VALUE_OPTIONS = {"-C", "-c", "--git-dir", "--work-tree", "--namespace", "--exec-path", "--config-env"}
CLOUD_GH_WRITES = {"create", "merge", "delete", "edit", "close", "reopen", "comment", "review", "run", "set", "add",
                   "upload", "sync", "fork", "rename", "archive", "enable", "disable", "cancel", "rerun", "remove"}
# Uma ferramenta MCP só passa se o nome começar num verbo de leitura sem juntar outra ação, ou se for conhecida.
CLOUD_MCP_VERBS = {"get", "list", "search", "read", "fetch", "view", "find", "describe"}
CLOUD_MCP_MIXED = {"or", "and", "then", "create", "update", "delete", "write", "push", "merge", "send", "remove", "edit",
                   "insert", "upsert", "apply", "replace", "execute", "mark", "set", "add"}
CLOUD_MCP_NAMES = {"resolve-library-id", "query-docs", "get-library-docs", "pull_request_read", "issue_read",
                   "actions_get", "actions_list"}
# Configuração dada só a uma invocação do Git que muda remotos, aliases ou o que corre.
CLOUD_GIT_CONFIG = re.compile(r"(?i)^(?:alias|remote|url|push|credential|include|includeif)\.|^core\.hookspath")
CLOUD_OUTPUT = re.compile(r"--(?:output|output-dir|output-document|output-file|outfile|out-file|out-dir|outdir|log-file|"
                          r"output-directory|directory-prefix|dump-header|cookie-jar|trace|trace-ascii|stderr|etag-save)(?:=(.*))?")
# Servidores e leitura de segredos pela shell: a Cloud é desenvolvimento isolado.
CLOUD_REMOTE_PROGRAMS = {"ssh", "scp", "sftp"}
CLOUD_READERS = {"cat", "head", "tail", "less", "more", "cp", "source", ".", "base64", "xxd", "od", "strings",
                 "get-content", "type"}
# Por programa, as opções curtas que levam valor; o valor não é um destino.
CLOUD_SHORT_VALUES = {"curl": "AbcCdDeEFHKmoPQrtTuUwxXyYz", "wget": "aABDeiIloOPQRtTUwX"}
CLOUD_LONG_VALUES = {
    "curl": {"--request", "--header", "--data", "--data-raw", "--data-binary", "--data-urlencode", "--data-ascii",
             "--json", "--form", "--form-string", "--upload-file", "--output", "--output-dir", "--user-agent",
             "--referer", "--cookie", "--cookie-jar", "--write-out", "--max-time", "--connect-timeout", "--retry",
             "--user", "--config", "--connect-to", "--resolve", "--proxy"},
    "wget": {"--method", "--header", "--post-data", "--post-file", "--body-data", "--body-file", "--output-document",
             "--directory-prefix", "--user-agent", "--referer", "--connect-timeout", "--user", "--config", "--execute"},
}
CLOUD_GITHUB = re.compile(r"(?i)github(?:usercontent)?\.com")


def cloud_tokens(command):
    text = command.replace("\\\n", " ").replace("\n", " ; ").replace("`", " ; ")
    lexer = shlex.shlex(text, posix=True, punctuation_chars=True)
    lexer.whitespace_split = True
    lexer.commenters = ""
    return list(lexer)


def cloud_program(token):
    name = token.replace("\\", "/").rsplit("/", 1)[-1].lower()
    return name[:-4] if name.endswith(".exe") else name


def cloud_path(token, cwd, root):
    """True se o destino cai no runtime ou nos controlos; None se não se consegue determinar."""
    value = token.replace("\\", "/")
    value = re.sub(r"^\$(?:CLAUDE_PROJECT_DIR\b|\{CLAUDE_PROJECT_DIR\})", lambda _: root.as_posix(), value)
    if "$" in value or re.search(r"(?:^|/)\.[^/]*[*?\[{]", value):
        return None
    path = Path(value).expanduser()
    if not path.is_absolute():
        if cwd is None:
            return None
        path = cwd / path
    path = Path(os.path.realpath(path))
    try:
        relative = path.relative_to(root).as_posix()
    except ValueError:
        relative = path.as_posix()
    return bool(CLOUD_PROTECTED.search(relative))


def cloud_alias(name, cwd, root):
    """Existe um alias com este nome? Só lê a configuração; o alias nunca é executado."""
    for directory in (cwd or root, root):
        try:
            found = subprocess.run(["git", "config", "--get", "alias." + name], cwd=str(directory),
                                   capture_output=True, timeout=5)
        except (OSError, subprocess.SubprocessError):
            continue
        return found.returncode == 0
    return True


def cloud_git_options(args, cwd):
    """Salta as opções globais do Git: (índice do subcomando, pasta efetiva, motivo de recusa)."""
    index = 0
    while index < len(args) and args[index].startswith("-"):
        value = args[index + 1] if index + 1 < len(args) else ""
        given = value if args[index] in ("-c", "--config-env") else \
            args[index][13:] if args[index].startswith("--config-env=") else ""
        if CLOUD_GIT_CONFIG.search(given):
            return index, cwd, "alias Git ou configuração de remotos por invocação não permitidos na Cloud"
        if args[index] == "-C":
            cwd = None if cwd is None or "$" in value else cwd / value
        index += 2 if args[index] in CLOUD_GIT_VALUE_OPTIONS else 1
    return index, cwd, ""


def cloud_git(args, cwd, root):
    index, cwd, reason = cloud_git_options(args, cwd)
    if reason:
        return reason
    if index >= len(args):
        return ""
    command, rest = args[index].lower(), args[index + 1:]
    if "$" in command:
        return "comando Git indeterminado"
    if command in ("push", "send-pack", "http-push") or (command in ("lfs", "subtree") and "push" in rest):
        return "na Cloud só `git push -u origin claude/<nome>`, sozinho e com aprovação"
    if re.fullmatch(r"[a-z0-9][a-z0-9-]*", command) and cloud_alias(command, cwd, root):
        return "alias Git não permitido na Cloud"
    if command == "config" and not any(item in ("--get", "--get-all", "--list", "-l", "get", "list") for item in rest):
        if any(re.match(r"(?i)(?:alias|remote|url|push|credential|include)\.|core\.hookspath", item) for item in rest):
            return "configuração Git de remotos, aliases ou hooks reservada ao operador"
    if command == "remote" and rest[:1] and rest[0] in ("add", "set-url", "rename", "remove", "rm", "set-head",
                                                       "set-branches"):
        return "alteração de remotos reservada ao operador"
    if command == "apply" and not {"--check", "--stat", "--numstat", "--summary"} & set(rest):
        return "git apply escreve em destinos que o guard não vê: usa a ferramenta de edição"
    if command in ("checkout", "restore", "rm", "mv", "clean"):
        literal = command != "checkout"
        for item in rest:
            if item == "--":
                literal = True
            elif not item.startswith("-"):
                found = cloud_path(item, cwd, root)
                if found or (found is None and literal):
                    return "escrita no runtime ou nos controlos, ou em destino indeterminado"
    return ""


def cloud_gh(args):
    words = [item for item in args if not item.startswith("-")]
    if words[:1] == ["api"]:
        for index, item in enumerate(args):
            method = None
            if item in ("-X", "--method"):
                method = args[index + 1] if index + 1 < len(args) else ""
            elif item.startswith("--method=") or (item.startswith("-X") and len(item) > 2):
                method = item.split("=", 1)[-1] if "=" in item else item[2:]
            if method is not None and method.upper() not in ("GET", "HEAD"):
                return "escrita na API do GitHub reservada ao operador"
            if re.match(r"(?:-f|-F|--field|--raw-field|--input)", item):
                return "escrita na API do GitHub reservada ao operador"
        return ""
    if CLOUD_GH_WRITES & set(words) or (words[:1] == ["auth"] and words[1:2] != ["status"]):
        return "alteração no GitHub reservada ao operador"
    return ""


def cloud_arguments(name, args):
    """As opções com o seu valor e as restantes palavras, que são os destinos."""
    short = CLOUD_SHORT_VALUES.get(name, "")
    options, targets, index = [], [], 0
    while index < len(args):
        item = args[index]
        index += 1
        if item.startswith("--"):
            option, equals, value = item.partition("=")
            if not equals and option in CLOUD_LONG_VALUES.get(name, ()) and index < len(args):
                value = args[index]
                index += 1
            if equals and option == "--url":
                targets.append(value)
            options.append((option, value))
        elif item.startswith("-") and len(item) > 1:
            for at in range(1, len(item)):
                letter = item[at]
                if letter in short:
                    value = item[at + 1:]
                    if not value and index < len(args):
                        value = args[index]
                        index += 1
                    options.append(("-" + letter, value))
                    break
                options.append(("-" + letter, ""))
        else:
            targets.append(item)
    return options, targets


def cloud_http(name, args):
    """Escritas HTTP: todos os destinos têm de ser conhecidos e nenhum pode ser o GitHub."""
    options, targets = cloud_arguments(name, args)
    names = {option for option, _ in options}
    if name == "curl" and any(item in ("-K", "--config") or item.startswith("--expand") for item in names):
        return "configuração do curl por ficheiro ou expansão: o destino fica indeterminado"
    # No wgetrc o nome da diretiva ignora maiúsculas, `-` e `_`; o valor não conta.
    if name == "wget" and any(option == "--config" or (option in ("-e", "--execute") and
                                                       re.match(r"post|body|method|input",
                                                                re.sub(r"[-_\s]", "", value.split("=", 1)[0]).lower()))
                              for option, value in options):
        return "configuração do wget que muda o pedido: o destino ou o método ficam indeterminados"
    httpie = name in ("http", "https")
    if httpie:
        # `http POST url`, `nome=valor`, `nome:=json` ou `nome@ficheiro` escrevem; `nome==valor` é só consulta.
        writes = bool(targets and re.fullmatch(r"[A-Z]+", targets[0]) and targets[0] not in ("GET", "HEAD")) or \
            bool(names & {"-f", "--form", "--json", "--multipart", "--raw"}) or \
            any("://" not in item and re.search(r":=|(?<![=])=(?!=)|@", item) for item in targets)
    else:
        method = [value for option, value in options
                  if option in ("--request", "--method") or (name == "curl" and option == "-X")]
        writes = any(item.upper() not in ("GET", "HEAD") for item in method) or any(
            re.match(r"--(?:data|form|upload-file|json|post-data|post-file|body-data|body-file)", item) or
            (name == "curl" and item in ("-d", "-F", "-T")) for item in names)
    if not writes:
        return ""
    destinations = targets + [value for option, value in options
                              if option in ("-x", "--proxy", "--connect-to", "--resolve")]
    if any(CLOUD_GITHUB.search(item) for item in destinations):
        return "escrita no GitHub reservada ao operador"
    # Um endereço IPv6 literal usa parênteses retos sem ser um padrão do curl.
    plain = [re.sub(r"\[[0-9A-Fa-f.]*:[0-9A-Fa-f:.]*\]", "", item) for item in destinations]
    if httpie:
        # O endereço é a primeira palavra depois do método, com ou sem protocolo. Um campo tem o `=` ou o `@`
        # antes de qualquer `/` ou `?`.
        rest = targets[1:] if targets and re.fullmatch(r"[A-Z]+", targets[0]) else targets
        named = bool(rest) and not re.match(r"[^/?=@]*[=@]", rest[0])
    else:
        named = any(re.match(r"(?i)https?://", item) for item in targets)
    if any(re.search(r"[$\[{]", item) for item in plain) or not named:
        return "escrita HTTP com destino indeterminado: usa o endereço literal"
    return ""


def cloud_downloads(name, args):
    """Os ficheiros que `curl -O` e `wget` nomeiam a partir do endereço; None quando não se podem prever."""
    if name not in ("curl", "wget"):
        return []
    options, targets = cloud_arguments(name, args)
    values = dict(options)
    if name == "curl":
        if not set(values) & {"-O", "--remote-name", "--remote-name-all"}:
            return []
        unknown = set(values) & {"-J", "--remote-header-name", "-K", "--config"}
        folder = values.get("--output-dir", "")
    else:
        if set(values) & {"-O", "--output-document", "--spider"}:
            return []
        unknown = set(values) & {"-r", "--recursive", "-m", "--mirror", "-i", "--input-file",
                                 "--content-disposition", "--trust-server-names"}
        folder = values.get("-P") or values.get("--directory-prefix") or ""
    if unknown or any(re.search(r"[$\[{]", target) for target in targets):
        return None
    found = []
    for target in targets:
        address = re.split(r"[?#]", re.sub(r"(?i)^[a-z][a-z0-9+.-]*://", "", target))[0]
        leaf = address.rsplit("/", 1)[1] if "/" in address else ""
        for item in {leaf or "index.html", unquote(leaf) or "index.html"}:
            found.append(folder.rstrip("/") + "/" + item if folder else item)
    return found


def cloud_outputs(name, args):
    """Ficheiros indicados por opções de saída."""
    short = {"curl": "oDc", "wget": "OoP", "sort": "o"}.get(name, "")
    if name == "git" and {"format-patch", "archive"} & set(args):
        short = "o"
    found = []
    for index, item in enumerate(args):
        value = args[index + 1] if index + 1 < len(args) else ""
        match = CLOUD_OUTPUT.fullmatch(item)
        if match:
            found.append(value if match.group(1) is None else match.group(1))
        elif short and not item.startswith("--"):
            match = re.match(r"-[A-Za-z]*?[%s](.*)$" % short, item)
            if match:
                found.append(match.group(1) or value)
    return [item for item in found if item and item != "-"]


def cloud_toolkit(args):
    script = next((cloud_program(item) for item in args
                   if re.search(r"chuck-(?:toolkit|finalize|layout)\.mjs$", item)), "")
    if not script:
        return ""
    words = [item for item in args if not item.startswith("-")]
    if "canary" in words and "cloud" in words:
        return "canário: o guard está ativo, podes continuar"
    if "cloud" in words and "bootstrap" in words:
        return ""
    if "--apply" in args or {"apply", "sync", "migrate"} & set(words[1:]) or \
            ("collab" in words and "activate" in words) or ("cloud" in words and "session" in words):
        return "alteração do runtime reservada ao checkout de manutenção local"
    return ""


def cloud_start(words):
    """Índice do programa, depois das atribuições e dos prefixos como `env` ou `timeout`."""
    start = 0
    while start < len(words) and (re.match(r"[A-Za-z_][A-Za-z0-9_]*=", words[start]) or
                                  cloud_program(words[start]) in ("env", "command", "builtin", "exec", "nohup", "time",
                                                                  "nice", "timeout", "stdbuf") or
                                  words[start].startswith("-") or words[start].isdigit()):
        start += 1
    return start


def cloud_written(tokens, cwd, root, destructive=False):
    for token in tokens:
        found = cloud_path(token, cwd, root)
        if found is None:
            return "destino de escrita indeterminado: usa um caminho literal"
        if found:
            return "escrita no runtime ou nos controlos"
        if destructive and cwd is not None and "$" not in token.replace("$CLAUDE_PROJECT_DIR", ""):
            value = token.replace("$CLAUDE_PROJECT_DIR", root.as_posix())
            path = Path(os.path.realpath(cwd / Path(value).expanduser()))
            if path == root or path in root.parents:
                return "apagaria o projeto inteiro, incluindo o runtime"
        elif destructive and token in ("$CLAUDE_PROJECT_DIR", "${CLAUDE_PROJECT_DIR}"):
            return "apagaria o projeto inteiro, incluindo o runtime"
    return ""


def cloud_segment(words, targets, cwd, root):
    """Um comando simples: `words` sem redireções e `targets` os destinos de escrita."""
    reason = cloud_written(targets, cwd, root)
    if reason:
        return reason
    if any(re.match(r"GIT_(?:CONFIG|EXEC_PATH)", item) for item in words):
        return "configuração Git por variáveis de ambiente não permitida"
    names = [cloud_program(item) for item in words]
    for index, name in enumerate(names):
        rest = words[index + 1:]
        if name == "git":
            reason = cloud_git(rest, cwd, root)
        elif name == "gh":
            reason = cloud_gh(rest)
        elif name in ("curl", "wget", "http", "https"):
            reason = cloud_http(name, rest)
        if reason:
            return reason
    reason = cloud_toolkit(words)
    if reason:
        return reason
    start = cloud_start(words)
    if start >= len(words):
        return ""
    name, args = names[start], words[start + 1:]
    plain = [item for item in args if not item.startswith("-")]
    # `git -C pasta` escreve os seus destinos relativos a essa pasta.
    folder = cloud_git_options(args, cwd)[1] if name == "git" else cwd
    outputs = cloud_outputs(name, args)
    if name == "git" and "format-patch" in args and not outputs and "--stdout" not in args:
        outputs = ["."]
    downloads = cloud_downloads(name, args)
    if downloads is None:
        return "nome do ficheiro descarregado indeterminado: indica a saída com um caminho literal"
    reason = cloud_written(outputs + downloads, folder, root)
    if reason:
        return reason
    if name in CLOUD_REMOTE_PROGRAMS:
        return "acesso a servidores: na Cloud não se contacta produção"
    if name in CLOUD_READERS and any(SENSITIVE.search(item) for item in plain):
        return "leitura de segredos"
    if name == "patch":
        return "patch escreve em destinos que o guard não vê: usa a ferramenta de edição"
    touched = [item[3:] if item.startswith("of=") else item for item in plain]
    writes = (
        name in ("rm", "mv", "tee", "truncate", "ln", "dd", "install", "rmdir", "shred", "touch", "mkdir",
                 "tar", "unzip", "set-content", "add-content", "out-file", "remove-item", "move-item")
        or (name in ("sed", "perl", "ruby") and any(re.match(r"-[a-z]*i|--in-place", item) for item in args))
        or (name == "find" and ({"-delete", "-exec", "-execdir"} & set(args)))
    )
    if writes:
        if name in ("sed", "perl", "ruby"):
            # O primeiro argumento é o programa, não um ficheiro.
            touched = touched[1:]
        return cloud_written(touched, cwd, root, destructive=name in ("rm", "mv", "rmdir", "remove-item", "move-item"))
    if name in ("cp", "rsync", "copy-item") and plain:
        return cloud_written(plain[-1:], cwd, root)
    if re.fullmatch(r"(?:python[0-9.]*|py|node|ruby|perl|php)", name):
        for index, item in enumerate(args[:-1]):
            if item in ("-c", "-e", "-r", "--eval") and re.search(r"\.chuck(?!/state)|\.claude|\.git/|CLAUDE\.md",
                                                                 args[index + 1]):
                return "código em linha sobre o runtime ou os controlos"
    return ""


def cloud_operators(token):
    """O `shlex` junta pontuação seguida (`)&&`); separa-a em operadores."""
    if token and set(token) <= set("();<>|&"):
        return re.findall(r";;|&&|\|\||\|&|>>|<<|>&|&>|<&|>\||[();<>|&]", token)
    return [token]


def cloud_bash(command, cwd, root, depth=0):
    try:
        tokens = [part for token in cloud_tokens(command) for part in cloud_operators(token)]
    except ValueError:
        if re.search(r"\b(?:git|gh|curl|wget)\b|\.chuck|\.claude|\.git/", command):
            return "comando que o guard não consegue analisar"
        return ""
    segments, words, targets, redirect = [], [], [], ""
    for token in tokens:
        if token in CLOUD_SEPARATORS:
            segments.append((words, targets, token))
            words, targets, redirect = [], [], ""
        elif token and set(token) <= set("<>&|") and ("<" in token or ">" in token):
            redirect = token
        elif redirect:
            if ">" in redirect:
                targets.append(token)
            redirect = ""
        else:
            words.append(token)
    segments.append((words, targets, ""))
    outer = []
    for words, targets, separator in segments:
        reason = cloud_segment(words, targets, cwd, root)
        if reason:
            return reason
        if depth < 3 and CLOUD_SHELLS & {cloud_program(item) for item in words}:
            for item in words:
                if " " in item:
                    reason = cloud_bash(item, cwd, root, depth + 1)
                    if reason:
                        return reason
        start = cloud_start(words)
        if start < len(words) and cloud_program(words[start]) in ("cd", "pushd", "popd", "set-location"):
            # Os destinos relativos seguintes resolvem-se a partir daqui; sem certeza, ficam indeterminados.
            goal = [item for item in words[start + 1:] if not item.startswith("-")]
            value = goal[0] if goal else ""
            if cwd is None or not value or "$" in value or cloud_program(words[start]) == "popd":
                cwd = None
            else:
                cwd = Path(os.path.realpath(cwd / Path(value).expanduser()))
        if separator == "(":
            outer.append(cwd)
        elif separator == ")" and outer:
            cwd = outer.pop()
    return ""


def cloud_branch(name, root):
    """O próprio Git diz se o nome é uma branch válida."""
    try:
        return subprocess.run(["git", "check-ref-format", "--branch", name], cwd=str(root), capture_output=True,
                              timeout=5).returncode == 0
    except (OSError, subprocess.SubprocessError):
        return False


def cloud_decision(event, root):
    """('ask'|'deny', motivo) quando a Cloud acrescenta uma regra; None deixa a decisão a `decide`."""
    tool = str(event.get("tool_name") or "")
    entry = event.get("tool_input", {})
    if tool.startswith("mcp__"):
        name = tool.split("__")[-1]
        words = [word.lower() for word in re.findall(r"[A-Z]+(?![a-z])|[A-Z]?[a-z]+|\d+", name)]
        reads = words and words[0] in CLOUD_MCP_VERBS and not CLOUD_MCP_MIXED & set(words)
        if not (reads or name in CLOUD_MCP_NAMES):
            return "deny", "na Cloud as ferramentas MCP ficam só de leitura"
        return None
    if not isinstance(entry, dict):
        return None
    if tool in ("Bash", "PowerShell"):
        command = entry.get("command")
        if not isinstance(command, str):
            return None
        allowed = CLOUD_PUSH.fullmatch(command.strip())
        if allowed and cloud_branch(allowed.group(1), root):
            return "ask", "Publicar a branch %s no GitHub? Só esta branch; main, tags e force ficam bloqueados." % allowed.group(1)
        cwd = Path(os.path.realpath(event.get("cwd") or root))
        reason = cloud_bash(command, cwd, Path(os.path.realpath(root)))
        return ("deny", reason) if reason else None
    if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
        target = entry.get("file_path") or entry.get("notebook_path") or entry.get("path")
        if isinstance(target, str) and Path(target).name.lower() == "claude.md":
            return "deny", "o ponteiro CLAUDE.md é um controlo"
    return None


def main():
    try:
        raw = sys.stdin.read(MAX_EVENT + 1)
        if len(raw) > MAX_EVENT:
            raise ValueError("evento excessivo")
        event = json.loads(raw)
        if not isinstance(event, dict):
            raise ValueError("evento inválido")
        root = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2]).resolve()
        if os.environ.get("CLAUDE_CODE_REMOTE") == "true":
            verdict = cloud_decision(event, root)
            if verdict and verdict[0] == "ask":
                print(json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "ask",
                                                         "permissionDecisionReason": "Chuck: " + verdict[1]}}))
                return 0
            if verdict:
                print("Chuck bloqueou: " + verdict[1], file=sys.stderr)
                return 2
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
