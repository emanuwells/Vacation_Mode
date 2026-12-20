# WELLS 2.0.0 — Release do núcleo estável

Data: 2026-10-12. Owner: Emanuel Ferreira (@emanuwells).

## Critérios de aceitação

- `npm test`: 64 testes (inclui integrações locais com CLI simulada).
- `audit` Toolkit e Template, validação de projeto, plugin e memória.
- Testes após ZIP de distribuição em diretórios limpos.
- Código e projeto permanecem privados por defeito; `--execute` só após consentimento.
- Memória e ficheiros pessoais do projeto preservados durante `sync` e `refresh-template`.
- Sem instalações remotas ou MCP obrigatórios.

## Limites de estabilidade

O núcleo local é estável e não depende de Codex. O backend de revisão externa é
**opcional / não certificado E2E** porque não foi possível executá-lo com Codex e
Claude autenticados. `doctor` e testes com simulador não comprovam conectividade.
Os pinned refs de integrações de agosto de 2026 continuam históricos: rever
fontes e versões antes de instalar. A poupança de tokens não foi medida em trabalho
real; foi reduzido um ponto de injeção redundante por hook.

## Uso seguro

```bash
npm test
node .agents/tools/wells-toolkit.mjs audit --project .
node .agents/tools/wells-toolkit.mjs review doctor --project .
node .agents/tools/wells-toolkit.mjs review plan --project .
# Só com consentimento humano expresso para transmitir o código:
node .agents/tools/wells-toolkit.mjs review run --project . --execute --required
```

Consultar `.agents/ops/REVIEW_PROTOCOL.md` e o HANDOFF de distribuição antes de
ativar revisão remota.
