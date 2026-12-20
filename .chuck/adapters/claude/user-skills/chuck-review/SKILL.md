---
name: chuck-review
description: Revê alterações através do workflow Chuck de qualidade.
disable-model-invocation: true
argument-hint: "[âmbito ou ficheiros]"
---

Lê `.chuck/AGENTS.md` como contrato canónico, `.chuck/workflows/40-quality-review.md` e apenas as
skills selecionadas pelo router. Revê $ARGUMENTS com foco em bugs, regressões,
segurança, contratos, testes e documentação. Usa `review plan --project .` para alterações não triviais. Se o pedido mencionar Codex, a autorização explícita já está presente: executa `review run --project . --execute --required` e apresenta findings por prioridade, sem deixar a revisão como simulação. Sem autorização ou integração disponível, faz revisão local e assinala a limitação. Não alteres código sem pedido explícito.
