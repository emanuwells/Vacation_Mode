---
name: chuck-code-review
description: Executa revisão Chuck ou delega no plugin oficial Anthropic quando disponível.
disable-model-invocation: true
---

# chuck-code-review

Lê `.chuck/AGENTS.md` como contrato canónico, ativa `code-review` e `.chuck/workflows/40-quality-review.md`. Revê o diff indicado, reporta apenas problemas acionáveis com confiança >=80 e valida com evidência.

Quando o utilizador pedir «usa Codex», aplica `<runtime>/ops/REVIEW_PROTOCOL.md` e chama `review run --project . --execute --required`; não substituas por uma segunda leitura Claude.
