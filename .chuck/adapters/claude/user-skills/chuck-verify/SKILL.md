---
name: chuck-verify
description: Executa as validações Chuck adequadas ao risco da alteração.
disable-model-invocation: true
argument-hint: "[âmbito ou comando]"
---

Lê `.chuck/AGENTS.md` como contrato canónico e a skill `.chuck/skills/quality-gate-runner/SKILL.md`.
Valida $ARGUMENTS usando apenas os comandos reais do projeto. Nunca declares um
resultado que não tenha sido executado e observado.
